"""End-to-end automated tests for PDF to Excel Studio."""

from __future__ import annotations

import io
import os
import sys
import tempfile
import zipfile
from pathlib import Path

import pymupdf
from fastapi.testclient import TestClient
from openpyxl import load_workbook

# Ensure workspace root is on sys.path
ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app import app
from core.clipboard_win import expand_pdf_paths, parse_paths_from_text, read_pdf_files_from_clipboard
from core.excel_writer import write_batch_to_excel
from core.pdf_extractor import ExtractionOptions, extract_pdf, inspect_pdf, parse_smart_number

ARIAL_FONT = r"C:\Windows\Fonts\arial.ttf"


def _draw_bordered_table(page: pymupdf.Page, rows: list[list[str]], x0: float = 40, y0: float = 50, col_widths: list[float] | None = None) -> None:
    col_widths = col_widths or [50, 80, 180, 70, 110]
    row_h = 26
    total_w = sum(col_widths)
    total_h = row_h * len(rows)

    shape = page.new_shape()
    # Horizontal lines
    for r in range(len(rows) + 1):
        y = y0 + r * row_h
        shape.draw_line((x0, y), (x0 + total_w, y))
    # Vertical lines
    cx = x0
    for w in col_widths:
        shape.draw_line((cx, y0), (cx, y0 + total_h))
        cx += w
    shape.draw_line((x0 + total_w, y0), (x0 + total_w, y0 + total_h))
    shape.finish(color=(0, 0, 0), width=0.8)
    shape.commit()

    # Cell text
    font_kwargs = {"fontname": "vi_arial", "fontfile": ARIAL_FONT} if os.path.exists(ARIAL_FONT) else {"fontname": "helv"}
    for r_idx, row in enumerate(rows):
        cx = x0
        for c_idx, text in enumerate(row):
            rect = pymupdf.Rect(cx + 4, y0 + r_idx * row_h + 6, cx + col_widths[c_idx] - 4, y0 + (r_idx + 1) * row_h - 2)
            page.insert_textbox(rect, text, fontsize=10, **font_kwargs)
            cx += col_widths[c_idx]


def _create_sample_pdfs(tmp_dir: Path) -> dict[str, Path]:
    paths: dict[str, Path] = {}

    # 1. Bordered Vietnamese invoice PDF
    p1 = tmp_dir / "hoa_don_01.pdf"
    doc1 = pymupdf.open()
    page1 = doc1.new_page()
    _draw_bordered_table(
        page1,
        [
            ["STT", "Mã hàng", "Tên sản phẩm", "Số lượng", "Thành tiền"],
            ["1", "00123", "Bàn phím cơ tiếng Việt", "2", "1.250.000"],
            ["2", "00456", "Chuột không dây", "5", "350.000"],
            ["3", "0987654321", "Giảm giá khuyến mãi", "1", "(150.000)"],
        ],
    )
    doc1.save(str(p1))
    doc1.close()
    paths["invoice"] = p1

    # 2. Multi-page table with repeated header
    p2 = tmp_dir / "sao_ke_nhieu_trang.pdf"
    doc2 = pymupdf.open()
    pg_a = doc2.new_page()
    _draw_bordered_table(
        pg_a,
        [
            ["STT", "Mã GD", "Nội dung chuyển khoản", "Loại", "Số tiền"],
            ["1", "0001", "Thanh toán hóa đơn điện", "Chi", "1,500,000"],
            ["2", "0002", "Thu tiền khách hàng A", "Thu", "4,200,000.50"],
        ],
    )
    pg_b = doc2.new_page()
    _draw_bordered_table(
        pg_b,
        [
            ["STT", "Mã GD", "Nội dung chuyển khoản", "Loại", "Số tiền"],
            ["3", "0003", "Phí dịch vụ ngân hàng", "Chi", "22,000"],
        ],
    )
    doc2.save(str(p2))
    doc2.close()
    paths["multipage"] = p2

    # 3. Borderless table PDF (no lines, spaced columns)
    p3 = tmp_dir / "bao_cao_khong_vien.pdf"
    doc3 = pymupdf.open()
    pg3 = doc3.new_page()
    font_kwargs = {"fontname": "vi_arial", "fontfile": ARIAL_FONT} if os.path.exists(ARIAL_FONT) else {"fontname": "helv"}
    cols_x = [40, 140, 320]
    borderless_rows = [
        ["Mã NV", "Họ và tên", "Lương cơ bản"],
        ["001", "Nguyễn Văn An", "12.500.000"],
        ["002", "Trần Thị Bình", "15.000.000"],
    ]
    for r_idx, row in enumerate(borderless_rows):
        y = 70 + r_idx * 24
        for c_idx, txt in enumerate(row):
            pg3.insert_text((cols_x[c_idx], y), txt, fontsize=11, **font_kwargs)
    doc3.save(str(p3))
    doc3.close()
    paths["borderless"] = p3

    return paths


def test_smart_number_parsing() -> None:
    assert parse_smart_number("1.250.000") == 1250000
    assert parse_smart_number("1,250,000") == 1250000
    assert parse_smart_number("4,200,000.50") == 4200000.5
    assert parse_smart_number("1.250.000,50") == 1250000.5
    assert parse_smart_number("(150.000)") == -150000
    # Leading zero identifiers must remain text!
    assert parse_smart_number("00123") == "00123"
    assert parse_smart_number("0987654321") == "0987654321"
    # Long 12+ digit IDs remain text
    assert parse_smart_number("123456789012") == "123456789012"
    print("[PASS] test_smart_number_parsing")


def test_clipboard_path_helpers(tmp_dir: Path, sample_pdfs: dict[str, Path]) -> None:
    non_pdf = tmp_dir / "note.txt"
    non_pdf.write_text("hello", encoding="utf-8")

    # Test text parsing with quotes & duplicates
    text_input = f'"{sample_pdfs["invoice"]}"\n{sample_pdfs["multipage"]}\n{non_pdf}\n"{sample_pdfs["invoice"]}"'
    parsed = parse_paths_from_text(text_input)
    assert len(parsed) == 4

    expanded = expand_pdf_paths(parsed)
    assert len(expanded["pdf_paths"]) == 2
    assert expanded["skipped_non_pdf"] == 1

    # Test folder expansion
    folder_expanded = expand_pdf_paths([str(tmp_dir)])
    assert folder_expanded["folders_scanned"] == 1
    assert len(folder_expanded["pdf_paths"]) == 3

    # Verify native Windows clipboard call executes cleanly (skip if headless/sandboxed session blocks OpenClipboard)
    try:
        cb = read_pdf_files_from_clipboard()
        assert "pdf_paths" in cb and "source" in cb
    except RuntimeError as exc:
        print(f"[INFO] Skipped live OpenClipboard check in restricted session: {exc}")
    print("[PASS] test_clipboard_path_helpers")


def test_extraction_and_excel_modes(tmp_dir: Path, sample_pdfs: dict[str, Path]) -> None:
    opts = ExtractionOptions(mode="auto", merge_multipage=True, dedupe_headers=True, smart_numbers=True)

    # 1. Invoice extraction
    inv = extract_pdf(str(sample_pdfs["invoice"]), opts)
    assert inv["pdf_type"] == "text"
    assert inv["total_tables"] == 1
    rows = inv["tables"][0]["rows"]
    assert len(rows) == 4
    assert rows[1][1] == "00123"  # leading zero preserved
    assert rows[1][2] == "Bàn phím cơ tiếng Việt"  # Vietnamese preserved
    assert rows[1][4] == 1250000  # parsed number
    assert rows[3][4] == -150000  # accounting negative

    # 2. Multipage table merge & header deduplication
    mp = extract_pdf(str(sample_pdfs["multipage"]), opts)
    assert mp["page_count"] == 2
    assert mp["total_tables"] == 1, f"Expected 1 merged table, got {mp['total_tables']}"
    mp_rows = mp["tables"][0]["rows"]
    assert len(mp_rows) == 4, f"Expected 4 rows (1 header + 3 data), got {len(mp_rows)}"
    assert mp_rows[2][4] == 4200000.5

    # 3. Borderless table extraction
    bl = extract_pdf(str(sample_pdfs["borderless"]), opts)
    assert bl["total_rows"] >= 3

    all_res = [inv, mp, bl]

    # Mode A: separate (+ zip)
    out_sep = tmp_dir / "out_sep"
    res_sep = write_batch_to_excel(all_res, str(out_sep), output_mode="separate", bundle_name="TestSep")
    assert len(res_sep["files"]) == 3
    assert res_sep["primary_filename"].endswith(".zip")
    with zipfile.ZipFile(res_sep["primary_download"], "r") as zf:
        assert len(zf.namelist()) == 3

    wb_inv = load_workbook(res_sep["files"][0]["path"])
    ws_inv = wb_inv.active
    assert ws_inv["B2"].value == "00123"
    assert ws_inv["E2"].value == 1250000
    assert ws_inv["C2"].value == "Bàn phím cơ tiếng Việt"

    # Mode B: multi_sheet
    out_ms = tmp_dir / "out_ms"
    res_ms = write_batch_to_excel(all_res, str(out_ms), output_mode="multi_sheet", bundle_name="TestMS")
    wb_ms = load_workbook(res_ms["primary_download"])
    assert len(wb_ms.sheetnames) == 3

    # Mode C: single_sheet
    out_ss = tmp_dir / "out_ss"
    res_ss = write_batch_to_excel(all_res, str(out_ss), output_mode="single_sheet", bundle_name="TestSS")
    wb_ss = load_workbook(res_ss["primary_download"])
    ws_ss = wb_ss["Tong_Hop"]
    assert ws_ss["A1"].value == "File nguồn"
    assert ws_ss["B1"].value == "Trang"
    assert ws_ss.max_row >= 8

    print("[PASS] test_extraction_and_excel_modes")


def test_fastapi_endpoints(tmp_dir: Path, sample_pdfs: dict[str, Path]) -> None:
    client = TestClient(app)

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.json()["status"] == "ok"

    # Serve frontend HTML
    r_index = client.get("/")
    assert r_index.status_code == 200
    assert "PDF → Excel Studio" in r_index.text

    # Clear queue
    assert client.post("/api/queue/clear").status_code == 200

    # Multi-file upload
    files_payload = [
        ("files", (sample_pdfs["invoice"].name, sample_pdfs["invoice"].read_bytes(), "application/pdf")),
        ("files", (sample_pdfs["multipage"].name, sample_pdfs["multipage"].read_bytes(), "application/pdf")),
    ]
    r_up = client.post("/api/upload", files=files_payload)
    assert r_up.status_code == 200
    uploaded = r_up.json()["files"]
    assert len(uploaded) == 2

    # Add folder via /api/add-paths
    r_add = client.post("/api/add-paths", json={"text": str(sample_pdfs["borderless"])})
    assert r_add.status_code == 200
    added = r_add.json()["files"]
    assert len(added) == 1

    all_ids = [f["id"] for f in uploaded] + [added[0]["id"]]

    # Convert batch (separate mode -> ZIP)
    r_conv = client.post(
        "/api/convert",
        json={
            "file_ids": all_ids,
            "mode": "auto",
            "output_mode": "separate",
            "merge_multipage": True,
            "dedupe_headers": True,
            "smart_numbers": True,
        },
    )
    assert r_conv.status_code == 200, r_conv.text
    job = r_conv.json()
    assert len(job["results"]) == 3
    assert job["primary_filename"].endswith(".zip")

    # Download ZIP & individual file
    r_dl = client.get(job["primary_download_url"])
    assert r_dl.status_code == 200
    assert len(r_dl.content) > 500

    r_dl0 = client.get(job["download_files"][0]["download_url"])
    assert r_dl0.status_code == 200
    assert len(r_dl0.content) > 500

    # Convert batch (multi_sheet mode -> single .xlsx)
    r_conv_ms = client.post(
        "/api/convert",
        json={
            "file_ids": all_ids,
            "mode": "auto",
            "output_mode": "multi_sheet",
        },
    )
    assert r_conv_ms.status_code == 200
    assert r_conv_ms.json()["primary_filename"].endswith(".xlsx")

    # Clean up test queue & generated test artifacts
    client.post("/api/queue/clear")
    import shutil
    for d in (job.get("output_dir"), r_conv_ms.json().get("output_dir")):
        if d and os.path.isdir(d):
            shutil.rmtree(d, ignore_errors=True)
    for up in uploaded:
        parent = Path(up["path"]).parent
        if parent.exists() and parent.parent.name == "temp_uploads":
            shutil.rmtree(parent, ignore_errors=True)
    print("[PASS] test_fastapi_endpoints")


def test_stateless_vercel_endpoints(sample_pdfs: dict[str, Path]) -> None:
    client = TestClient(app)

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    h = r_health.json()
    assert "runtime" in h and "supports_local_clipboard" in h and "max_upload_mb" in h

    # 1. Extract each PDF independently via /api/extract-stateless (bypasses Vercel 4.5MB batch limit)
    extracted_all = []
    for key in ("invoice", "multipage", "borderless"):
        pdf_path = sample_pdfs[key]
        r_ext = client.post(
            "/api/extract-stateless",
            files={"file": (pdf_path.name, pdf_path.read_bytes(), "application/pdf")},
            data={
                "mode": "auto",
                "merge_multipage": "true",
                "dedupe_headers": "true",
                "smart_numbers": "true",
            },
        )
        assert r_ext.status_code == 200, r_ext.text
        payload = r_ext.json()
        assert payload["filename"] == pdf_path.name
        assert "path" not in payload
        assert payload["total_rows"] >= 3
        extracted_all.append(payload)

    # 2. Export separate (ZIP stream)
    r_zip = client.post(
        "/api/export-stateless",
        json={"results": extracted_all, "output_mode": "separate", "bundle_name": "CloudBatch"},
    )
    assert r_zip.status_code == 200, r_zip.text
    assert r_zip.headers["content-type"] == "application/zip"
    with zipfile.ZipFile(io.BytesIO(r_zip.content), "r") as zf:
        assert len(zf.namelist()) == 3

    # 3. Export multi_sheet (XLSX stream)
    r_ms = client.post(
        "/api/export-stateless",
        json={"results": extracted_all, "output_mode": "multi_sheet", "bundle_name": "CloudMS"},
    )
    assert r_ms.status_code == 200
    wb_ms = load_workbook(io.BytesIO(r_ms.content))
    assert len(wb_ms.sheetnames) == 3

    # 4. Export single_sheet (XLSX stream)
    r_ss = client.post(
        "/api/export-stateless",
        json={"results": extracted_all, "output_mode": "single_sheet", "bundle_name": "CloudSS"},
    )
    assert r_ss.status_code == 200
    wb_ss = load_workbook(io.BytesIO(r_ss.content))
    assert "Tong_Hop" in wb_ss.sheetnames
    assert wb_ss["Tong_Hop"].max_row >= 8

    print("[PASS] test_stateless_vercel_endpoints")


def main() -> None:
    test_smart_number_parsing()
    with tempfile.TemporaryDirectory(prefix="pdf_excel_test_") as td:
        tmp_dir = Path(td)
        sample_pdfs = _create_sample_pdfs(tmp_dir)
        test_clipboard_path_helpers(tmp_dir, sample_pdfs)
        test_extraction_and_excel_modes(tmp_dir, sample_pdfs)
        test_fastapi_endpoints(tmp_dir, sample_pdfs)
        test_stateless_vercel_endpoints(sample_pdfs)
    print("\nALL TESTS PASSED SUCCESSFULLY!")


if __name__ == "__main__":
    main()
