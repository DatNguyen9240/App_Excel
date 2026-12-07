"""FastAPI backend for PDF to Excel Studio (Hybrid: Local Windows + Vercel Serverless)."""

from __future__ import annotations

import argparse
import io
import os
import sys
import tempfile
import threading
import time
import uuid
import webbrowser
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote

from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from core.clipboard_win import (
    IS_WINDOWS,
    SUPPORTED_EXTENSIONS,
    expand_pdf_paths,
    parse_paths_from_text,
    read_pdf_files_from_clipboard,
)
from core.docx_extractor import extract_docx, inspect_docx
from core.excel_writer import write_batch_to_excel
from core.pdf_extractor import ExtractionOptions, extract_pdf, inspect_pdf

load_dotenv()

IS_VERCEL = bool(os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"))
SUPPORTS_LOCAL_CLIPBOARD = IS_WINDOWS and not IS_VERCEL
SUPPORTS_LOCAL_OUTPUT = not IS_VERCEL

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

if IS_VERCEL:
    _TMP_ROOT = Path(tempfile.gettempdir()) / "pdf_excel_studio"
    UPLOAD_DIR = _TMP_ROOT / "uploads"
    OUTPUT_DIR = _TMP_ROOT / "output"
else:
    UPLOAD_DIR = BASE_DIR / "temp_uploads"
    OUTPUT_DIR = BASE_DIR / "output"

UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="PDF to Excel Studio", version="1.1.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory registries (used in Local Windows mode)
FILE_REGISTRY: dict[str, dict[str, Any]] = {}
JOBS_REGISTRY: dict[str, dict[str, Any]] = {}
_LOCK = threading.Lock()


class AddPathsRequest(BaseModel):
    text: str


class ConvertRequest(BaseModel):
    file_ids: list[str]
    mode: str = "exact_layout"  # exact_layout | auto | lines | text | layout_text | gemini_ocr
    output_mode: str = "separate"  # separate | multi_sheet | single_sheet
    merge_multipage: bool = True
    dedupe_headers: bool = True
    smart_numbers: bool = True
    number_locale: str = "auto"  # auto | vi | en
    page_range: str = ""
    gemini_api_key: str = ""
    gemini_model: str = "gemini-2.5-flash"


class ExportStatelessRequest(BaseModel):
    results: list[dict[str, Any]]
    output_mode: str = "separate"  # separate | multi_sheet | single_sheet
    bundle_name: str = "PDF_to_Excel"


class OpenOutputRequest(BaseModel):
    job_id: str | None = None


def _content_disposition_header(filename: str) -> str:
    ascii_fallback = "".join(ch if 32 <= ord(ch) < 127 and ch not in '"\\' else "_" for ch in filename)
    encoded = quote(filename, safe="")
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}'


def _is_word_file(path_or_name: str) -> bool:
    return path_or_name.lower().endswith((".docx", ".doc"))


def _inspect_document(file_path: str) -> dict[str, Any]:
    if _is_word_file(file_path):
        return inspect_docx(file_path)
    return inspect_pdf(file_path)


def _extract_document(file_path: str, opts: ExtractionOptions) -> dict[str, Any]:
    if _is_word_file(file_path):
        return extract_docx(file_path, opts)
    return extract_pdf(file_path, opts)


def _register_pdf(file_path: str, source: str, display_name: str | None = None) -> dict[str, Any]:
    abs_path = os.path.abspath(file_path)
    norm = os.path.normcase(abs_path)

    with _LOCK:
        for existing in FILE_REGISTRY.values():
            if os.path.normcase(existing["path"]) == norm:
                return existing

    info = _inspect_document(abs_path)
    file_id = uuid.uuid4().hex[:12]
    entry = {
        "id": file_id,
        "filename": display_name or info["filename"],
        "path": abs_path,
        "file_size": info["file_size"],
        "page_count": info["page_count"],
        "is_scanned": info["is_scanned"],
        "has_scanned_pages": info["has_scanned_pages"],
        "pdf_type": info["pdf_type"],
        "source": source,
    }
    with _LOCK:
        FILE_REGISTRY[file_id] = entry
    return entry


@app.get("/api/health")
def health() -> dict[str, Any]:
    return {
        "status": "ok",
        "runtime": "vercel" if IS_VERCEL else "local",
        "supports_local_clipboard": SUPPORTS_LOCAL_CLIPBOARD,
        "supports_local_output": SUPPORTS_LOCAL_OUTPUT,
        "max_upload_mb": 4.2 if IS_VERCEL else 100.0,
        "has_env_gemini_key": bool(os.environ.get("GEMINI_API_KEY", "").strip()),
        "output_dir": str(OUTPUT_DIR) if SUPPORTS_LOCAL_OUTPUT else "",
    }


# ---------------------------------------------------------------------------
# Stateless Cloud Endpoints (Vercel-ready & works locally too)
# ---------------------------------------------------------------------------


@app.post("/api/extract-stateless")
async def extract_stateless(
    file: UploadFile = File(...),
    mode: str = Form("exact_layout"),
    merge_multipage: bool = Form(True),
    dedupe_headers: bool = Form(True),
    smart_numbers: bool = Form(True),
    number_locale: str = Form("auto"),
    page_range: str = Form(""),
    gemini_api_key: str = Form(""),
    gemini_model: str = Form("gemini-2.5-flash"),
) -> dict[str, Any]:
    """Extract tables from a single uploaded PDF in a fully stateless request."""
    orig_name = os.path.basename(file.filename or "document.pdf")
    if not orig_name.lower().endswith(SUPPORTED_EXTENSIONS):
        await file.close()
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file .PDF, .DOCX hoặc .DOC.")

    content = await file.read()
    await file.close()

    if not content:
        raise HTTPException(status_code=400, detail=f"File {orig_name} bị rỗng.")

    opts = ExtractionOptions(
        mode=mode,
        merge_multipage=merge_multipage,
        dedupe_headers=dedupe_headers,
        smart_numbers=smart_numbers,
        number_locale=number_locale,
        page_range=page_range,
        gemini_api_key=gemini_api_key,
        gemini_model=gemini_model,
    )

    ext = os.path.splitext(orig_name)[1].lower() or ".pdf"
    with tempfile.TemporaryDirectory(prefix="pdf_extract_") as tmp_dir:
        tmp_doc = os.path.join(tmp_dir, f"input{ext}")
        with open(tmp_doc, "wb") as f:
            f.write(content)
        try:
            res = _extract_document(tmp_doc, opts)
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Lỗi đọc {orig_name}: {exc}") from exc

    res["filename"] = orig_name
    res.pop("path", None)
    return res


@app.post("/api/export-stateless")
def export_stateless(req: ExportStatelessRequest) -> StreamingResponse:
    """Build .xlsx or .zip from extracted table payloads and stream directly back (stateless)."""
    if not req.results:
        raise HTTPException(status_code=400, detail="Không có dữ liệu để xuất Excel.")

    with tempfile.TemporaryDirectory(prefix="pdf_export_") as tmp_dir:
        bundle = write_batch_to_excel(
            req.results,
            output_dir=tmp_dir,
            output_mode=req.output_mode,
            bundle_name=req.bundle_name or "PDF_to_Excel",
        )
        primary_path = bundle["primary_download"]
        primary_filename = bundle["primary_filename"]
        data_bytes = Path(primary_path).read_bytes()

    media_type = (
        "application/zip"
        if primary_filename.lower().endswith(".zip")
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    return StreamingResponse(
        io.BytesIO(data_bytes),
        media_type=media_type,
        headers={
            "Content-Disposition": _content_disposition_header(primary_filename),
            "X-Output-Filename": quote(primary_filename, safe=""),
            "Access-Control-Expose-Headers": "Content-Disposition, X-Output-Filename",
        },
    )


# ---------------------------------------------------------------------------
# Local Windows Endpoints (Native CF_HDROP Clipboard & Local Output Folder)
# ---------------------------------------------------------------------------


@app.post("/api/clipboard-files")
def paste_from_windows_clipboard() -> dict[str, Any]:
    """Read multiple PDF files (or folders containing PDFs) directly from Windows Clipboard."""
    if not SUPPORTS_LOCAL_CLIPBOARD:
        raise HTTPException(
            status_code=501,
            detail="Đọc Windows Clipboard trực tiếp chỉ hoạt động khi chạy Local trên Windows.",
        )

    try:
        cb_result = read_pdf_files_from_clipboard()
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    added: list[dict[str, Any]] = []
    errors: list[str] = []

    for pdf_path in cb_result["pdf_paths"]:
        try:
            entry = _register_pdf(pdf_path, source="clipboard")
            added.append(entry)
        except Exception as exc:
            errors.append(f"{os.path.basename(pdf_path)}: {exc}")

    return {
        "source": cb_result["source"],
        "raw_count": cb_result["raw_count"],
        "folders_scanned": cb_result["folders_scanned"],
        "skipped_non_pdf": cb_result["skipped_non_pdf"],
        "truncated": cb_result["truncated"],
        "files": added,
        "errors": errors,
    }


@app.post("/api/add-paths")
def add_paths_from_text(req: AddPathsRequest) -> dict[str, Any]:
    """Add local PDF file/folder paths pasted as plain text."""
    if IS_VERCEL:
        raise HTTPException(status_code=501, detail="Chỉ hỗ trợ khi chạy Local.")

    raw_paths = parse_paths_from_text(req.text)
    expanded = expand_pdf_paths(raw_paths)

    added: list[dict[str, Any]] = []
    errors: list[str] = []
    for pdf_path in expanded["pdf_paths"]:
        try:
            added.append(_register_pdf(pdf_path, source="path"))
        except Exception as exc:
            errors.append(f"{os.path.basename(pdf_path)}: {exc}")

    return {
        "files": added,
        "skipped_non_pdf": expanded["skipped_non_pdf"],
        "folders_scanned": expanded["folders_scanned"],
        "errors": errors,
    }


@app.post("/api/upload")
async def upload_pdfs(files: list[UploadFile] = File(...)) -> dict[str, Any]:
    """Upload one or multiple PDF files (Local mode queue)."""
    batch_dir = UPLOAD_DIR / uuid.uuid4().hex[:10]
    batch_dir.mkdir(parents=True, exist_ok=True)

    added: list[dict[str, Any]] = []
    skipped_non_pdf = 0
    errors: list[str] = []

    for up in files:
        orig_name = os.path.basename(up.filename or "document.pdf")
        if not orig_name.lower().endswith(SUPPORTED_EXTENSIONS):
            skipped_non_pdf += 1
            await up.close()
            continue

        target_path = batch_dir / orig_name
        counter = 2
        while target_path.exists():
            stem = Path(orig_name).stem
            ext = Path(orig_name).suffix
            target_path = batch_dir / f"{stem}_{counter}{ext}"
            counter += 1

        try:
            content = await up.read()
            target_path.write_bytes(content)
            entry = _register_pdf(str(target_path), source="upload", display_name=orig_name)
            added.append(entry)
        except Exception as exc:
            errors.append(f"{orig_name}: {exc}")
        finally:
            await up.close()

    return {
        "files": added,
        "skipped_non_pdf": skipped_non_pdf,
        "errors": errors,
    }


@app.delete("/api/queue/{file_id}")
def remove_from_queue(file_id: str) -> dict[str, Any]:
    with _LOCK:
        entry = FILE_REGISTRY.pop(file_id, None)
    if not entry:
        raise HTTPException(status_code=404, detail="Không tìm thấy file trong hàng đợi.")
    return {"removed": file_id}


@app.post("/api/queue/clear")
def clear_queue() -> dict[str, Any]:
    with _LOCK:
        FILE_REGISTRY.clear()
    return {"status": "cleared"}


@app.post("/api/convert")
def convert_batch(req: ConvertRequest) -> dict[str, Any]:
    """Convert selected queued PDF files to Excel (.xlsx / .zip) in Local mode."""
    if not req.file_ids:
        raise HTTPException(status_code=400, detail="Chưa có file PDF nào để chuyển đổi.")

    selected_entries: list[dict[str, Any]] = []
    with _LOCK:
        for fid in req.file_ids:
            entry = FILE_REGISTRY.get(fid)
            if entry and os.path.isfile(entry["path"]):
                selected_entries.append(entry)

    if not selected_entries:
        raise HTTPException(status_code=400, detail="Không tìm thấy file PDF hợp lệ.")

    opts = ExtractionOptions(
        mode=req.mode,
        merge_multipage=req.merge_multipage,
        dedupe_headers=req.dedupe_headers,
        smart_numbers=req.smart_numbers,
        number_locale=req.number_locale,
        page_range=req.page_range,
        gemini_api_key=req.gemini_api_key,
        gemini_model=req.gemini_model,
    )

    started = time.perf_counter()
    extraction_results: list[dict[str, Any]] = []
    file_errors: list[dict[str, str]] = []

    for entry in selected_entries:
        try:
            res = _extract_document(entry["path"], opts)
            res["file_id"] = entry["id"]
            res["filename"] = entry["filename"]
            extraction_results.append(res)
        except Exception as exc:
            file_errors.append({"filename": entry["filename"], "error": str(exc)})

    if not extraction_results:
        raise HTTPException(
            status_code=500,
            detail=f"Không thể chuyển đổi file nào. Chi tiết: {file_errors}",
        )

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    short_id = uuid.uuid4().hex[:4]
    job_id = f"job_{timestamp}_{short_id}"
    job_out_dir = OUTPUT_DIR / f"Batch_{timestamp}_{short_id}"
    bundle_name = (
        Path(extraction_results[0]["filename"]).stem
        if len(extraction_results) == 1
        else f"PDF_to_Excel_{timestamp}"
    )

    excel_bundle = write_batch_to_excel(
        extraction_results,
        output_dir=str(job_out_dir),
        output_mode=req.output_mode,
        bundle_name=bundle_name,
    )

    elapsed_ms = int((time.perf_counter() - started) * 1000)

    preview_items: list[dict[str, Any]] = []
    for res in extraction_results:
        preview_tables = []
        for tbl in res["tables"]:
            rows = tbl["rows"]
            preview_tables.append(
                {
                    "title": tbl["title"],
                    "page_start": tbl["page_start"],
                    "page_end": tbl["page_end"],
                    "total_rows": len(rows),
                    "total_cols": max((len(r) for r in rows), default=0),
                    "rows": rows[:80],
                    "truncated": len(rows) > 80,
                }
            )
        layout_preview = None
        if res.get("layout"):
            ly = res["layout"]
            max_prev_rows = 100
            layout_preview = {
                "num_rows": min(ly["num_rows"], max_prev_rows),
                "total_rows": ly["num_rows"],
                "num_cols": ly["num_cols"],
                "truncated": ly["num_rows"] > max_prev_rows,
                "cells": [c for c in ly["cells"] if c["row_start"] <= max_prev_rows],
                "images": [img for img in ly.get("images", []) if img["row_start"] <= max_prev_rows],
            }

        preview_items.append(
            {
                "file_id": res["file_id"],
                "filename": res["filename"],
                "page_count": res["page_count"],
                "pages_processed": res["pages_processed"],
                "pdf_type": res["pdf_type"],
                "methods_used": res["methods_used"],
                "warnings": res["warnings"],
                "total_tables": res["total_tables"],
                "total_rows": res["total_rows"],
                "tables": preview_tables,
                "layout": layout_preview,
            }
        )

    download_files = [
        {
            "index": idx,
            "filename": f["filename"],
            "size": f["size"],
            "source_pdf": f["source_pdf"],
            "download_url": f"/api/download/{job_id}/file/{idx}",
        }
        for idx, f in enumerate(excel_bundle["files"])
    ]

    job_record = {
        "job_id": job_id,
        "output_dir": str(job_out_dir),
        "output_mode": req.output_mode,
        "primary_download": excel_bundle["primary_download"],
        "primary_filename": excel_bundle["primary_filename"],
        "files": excel_bundle["files"],
        "created_at": timestamp,
    }
    with _LOCK:
        JOBS_REGISTRY[job_id] = job_record

    return {
        "job_id": job_id,
        "elapsed_ms": elapsed_ms,
        "output_dir": str(job_out_dir),
        "output_mode": req.output_mode,
        "primary_filename": excel_bundle["primary_filename"],
        "primary_download_url": f"/api/download/{job_id}",
        "download_files": download_files,
        "results": preview_items,
        "errors": file_errors,
    }


@app.get("/api/download/{job_id}")
def download_primary(job_id: str) -> FileResponse:
    job = JOBS_REGISTRY.get(job_id)
    if not job or not os.path.isfile(job["primary_download"]):
        raise HTTPException(status_code=404, detail="Không tìm thấy file kết quả.")
    return FileResponse(
        path=job["primary_download"],
        filename=job["primary_filename"],
        media_type="application/octet-stream",
    )


@app.get("/api/download/{job_id}/file/{index}")
def download_individual(job_id: str, index: int) -> FileResponse:
    job = JOBS_REGISTRY.get(job_id)
    if not job or index < 0 or index >= len(job["files"]):
        raise HTTPException(status_code=404, detail="Không tìm thấy file.")
    item = job["files"][index]
    if not os.path.isfile(item["path"]):
        raise HTTPException(status_code=404, detail="File đã bị xóa hoặc di chuyển.")
    return FileResponse(
        path=item["path"],
        filename=item["filename"],
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/api/open-output")
def open_output_folder(req: OpenOutputRequest) -> dict[str, Any]:
    if not SUPPORTS_LOCAL_OUTPUT:
        raise HTTPException(status_code=501, detail="Chỉ hỗ trợ mở thư mục khi chạy Local.")

    target = str(OUTPUT_DIR)
    if req.job_id and req.job_id in JOBS_REGISTRY:
        candidate = JOBS_REGISTRY[req.job_id]["output_dir"]
        if os.path.isdir(candidate):
            target = candidate
    try:
        if IS_WINDOWS:
            os.startfile(target)  # type: ignore[attr-defined]
        else:
            raise RuntimeError("Chỉ hỗ trợ mở Explorer trên Windows.")
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Không thể mở thư mục: {exc}") from exc
    return {"opened": target}


# Mount static frontend (only create directory locally; on Vercel it's already bundled)
if not IS_VERCEL:
    STATIC_DIR.mkdir(parents=True, exist_ok=True)
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/")
def serve_index() -> FileResponse:
    index_path = STATIC_DIR / "index.html"
    if not index_path.exists():
        return JSONResponse({"error": "Frontend chưa được tạo."}, status_code=404)  # type: ignore[return-value]
    return FileResponse(str(index_path))


def _open_browser_later(url: str) -> None:
    time.sleep(1.0)
    try:
        webbrowser.open(url)
    except Exception:
        pass


if __name__ == "__main__":
    import uvicorn

    parser = argparse.ArgumentParser(description="PDF to Excel Studio Server")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--open", action="store_true", help="Tự động mở trình duyệt")
    args = parser.parse_args()

    if args.open:
        threading.Thread(
            target=_open_browser_later,
            args=(f"http://{args.host}:{args.port}",),
            daemon=True,
        ).start()

    uvicorn.run(app, host=args.host, port=args.port, log_level="info")
