"""Smart PDF inspection and table/text extraction engine (pdfplumber + PyMuPDF + optional Gemini OCR)."""

from __future__ import annotations

import json
import os
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any

import pdfplumber
import pymupdf

from core.layout_extractor import extract_pdf_exact_layout, smart_unwrap_text

# Illegal XML 1.0 control characters rejected by openpyxl
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_MULTI_SPACE_RE = re.compile(r"[ \t]+")


@dataclass
class ExtractionOptions:
    mode: str = "exact_layout"  # exact_layout | auto | lines | text | layout_text | gemini_ocr
    merge_multipage: bool = True
    dedupe_headers: bool = True
    smart_numbers: bool = True
    number_locale: str = "auto"  # auto | vi | en
    page_range: str = ""
    gemini_api_key: str = ""
    gemini_model: str = "gemini-2.5-flash"


def clean_cell_text(value: Any) -> str:
    """Normalize Vietnamese Unicode (NFC), fix Kangxi radicals, and repair mid-word PDF line wraps."""
    return smart_unwrap_text(value)


def parse_smart_number(text: str, locale: str = "auto") -> int | float | str:
    """Convert formatted numeric text to int/float while preserving leading-zero codes and dates."""
    if not isinstance(text, str):
        return text
    s = text.strip()
    if not s or "\n" in s:
        return text

    # Accounting negative format: (1,250,000) -> -1,250,000
    negative = False
    if s.startswith("(") and s.endswith(")") and len(s) > 2:
        inner = s[1:-1].strip()
        if inner and inner[0].isdigit():
            negative = True
            s = inner

    # Keep currency symbols? Only strip if purely numeric with optional sign
    if s.startswith("+"):
        s_num = s[1:].strip()
    elif s.startswith("-"):
        negative = not negative
        s_num = s[1:].strip()
    else:
        s_num = s

    if not s_num or not re.fullmatch(r"[\d.,]+", s_num):
        return text

    # Preserve leading-zero identifiers like "00123", "0912345678", "01.02"
    if len(s_num) > 1 and s_num[0] == "0" and s_num[1] not in (".", ","):
        return text

    # Reject malformed punctuation patterns
    if s_num.startswith((".", ",")) or s_num.endswith((".", ",")):
        return text
    if ".." in s_num or ",," in s_num or ".," in s_num or ",." in s_num:
        return text

    val: int | float | None = None

    has_dot = "." in s_num
    has_comma = "," in s_num

    if not has_dot and not has_comma:
        # Avoid converting long IDs (e.g., 12+ digit bank accounts/CCCD) into scientific notation floats
        if len(s_num) >= 12:
            return text
        val = int(s_num)
    elif has_dot and has_comma:
        # Whichever appears last is the decimal separator
        last_dot = s_num.rfind(".")
        last_comma = s_num.rfind(",")
        if last_comma > last_dot:
            # Vietnamese/European style: 1.250.000,50
            int_part, dec_part = s_num.rsplit(",", 1)
            if re.fullmatch(r"\d{1,3}(\.\d{3})+", int_part) and dec_part.isdigit():
                val = float(f"{int_part.replace('.', '')}.{dec_part}")
        else:
            # US/English style: 1,250,000.50
            int_part, dec_part = s_num.rsplit(".", 1)
            if re.fullmatch(r"\d{1,3}(,\d{3})+", int_part) and dec_part.isdigit():
                val = float(f"{int_part.replace(',', '')}.{dec_part}")
    elif has_comma:
        if re.fullmatch(r"\d{1,3}(,\d{3})+", s_num):
            # Thousand separators: 1,250,000 or 12,000
            val = int(s_num.replace(",", ""))
        elif s_num.count(",") == 1:
            left, right = s_num.split(",")
            if left.isdigit() and right.isdigit() and 1 <= len(right) <= 4:
                val = float(f"{left}.{right}")
    elif has_dot:
        if re.fullmatch(r"\d{1,3}(\.\d{3}){2,}", s_num):
            # Two or more dot groups: 1.250.000 -> always thousand separator
            val = int(s_num.replace(".", ""))
        elif s_num.count(".") == 1:
            left, right = s_num.split(".")
            if locale == "vi" and re.fullmatch(r"\d{1,3}\.\d{3}", s_num):
                val = int(s_num.replace(".", ""))
            elif left.isdigit() and right.isdigit():
                # In 'auto' mode, if pattern is like 150.000 (ending in 000 with 1-3 left digits), treat as Vietnamese integer
                if locale == "auto" and 1 <= len(left) <= 3 and right == "000" and left != "0":
                    val = int(s_num.replace(".", ""))
                else:
                    val = float(s_num)

    if val is None:
        return text

    if negative:
        val = -val

    # Return int if exact integer float
    if isinstance(val, float) and val.is_integer() and "." not in s_num and "," not in s_num:
        return int(val)
    return val


def parse_page_range(page_range: str, total_pages: int) -> list[int]:
    """Parse 1-based page range string like '1-3, 5' into sorted unique 1-based page numbers."""
    if not page_range or not page_range.strip():
        return list(range(1, total_pages + 1))

    pages: set[int] = set()
    for part in page_range.split(","):
        token = part.strip()
        if not token:
            continue
        if "-" in token:
            bounds = token.split("-", 1)
            try:
                start = max(1, int(bounds[0].strip()))
                end = min(total_pages, int(bounds[1].strip()))
                if start <= end:
                    pages.update(range(start, end + 1))
            except ValueError:
                continue
        else:
            try:
                p = int(token)
                if 1 <= p <= total_pages:
                    pages.add(p)
            except ValueError:
                continue

    return sorted(pages) if pages else list(range(1, total_pages + 1))


def inspect_pdf(file_path: str) -> dict[str, Any]:
    """Quickly inspect a PDF file for page count, file size, and whether it is scanned/image-only."""
    stat = os.stat(file_path)
    doc = pymupdf.open(file_path)
    try:
        page_count = len(doc)
        text_pages = 0
        image_only_pages = 0
        # Inspect up to first 20 pages for fast detection
        sample_count = min(page_count, 20)
        for idx in range(sample_count):
            page = doc[idx]
            txt = page.get_text("text").strip()
            if len(txt) >= 20:
                text_pages += 1
            else:
                if page.get_images(full=False) or len(txt) < 5:
                    image_only_pages += 1
                else:
                    text_pages += 1

        is_scanned = page_count > 0 and text_pages == 0 and image_only_pages > 0
        has_scanned_pages = image_only_pages > 0
        return {
            "filename": os.path.basename(file_path),
            "path": os.path.abspath(file_path),
            "file_size": stat.st_size,
            "page_count": page_count,
            "is_scanned": is_scanned,
            "has_scanned_pages": has_scanned_pages,
            "pdf_type": "scanned" if is_scanned else ("mixed" if has_scanned_pages else "text"),
        }
    finally:
        doc.close()


def _clean_table(raw_table: list[list[Any]], keep_empty_cols: bool = False) -> list[list[str]]:
    """Clean cell values and trim completely empty rows (optionally preserving empty grid columns)."""
    if not raw_table:
        return []

    max_cols = max((len(r) for r in raw_table if r), default=0)
    if max_cols == 0:
        return []

    rows: list[list[str]] = []
    for r in raw_table:
        if not r:
            continue
        cleaned = [clean_cell_text(c) for c in r]
        if len(cleaned) < max_cols:
            cleaned.extend([""] * (max_cols - len(cleaned)))
        if any(cell != "" for cell in cleaned):
            rows.append(cleaned)

    if not rows:
        return []

    if keep_empty_cols:
        return rows

    # Remove columns that are completely empty across all rows
    keep_cols = [
        col_idx
        for col_idx in range(max_cols)
        if any(row[col_idx] != "" for row in rows)
    ]
    if not keep_cols:
        return []

    return [[row[c] for c in keep_cols] for row in rows]


def _table_quality_score(rows: list[list[str]]) -> tuple[bool, float]:
    """Heuristic check whether an extracted table looks valid vs shattered prose."""
    if not rows:
        return False, 0.0
    num_rows = len(rows)
    num_cols = len(rows[0])
    total_cells = num_rows * num_cols
    non_empty = [cell for row in rows for cell in row if cell]
    if not non_empty:
        return False, 0.0

    fill_ratio = len(non_empty) / total_cells
    avg_len = sum(len(c) for c in non_empty) / len(non_empty)

    # Reject tables where text strategy shattered normal sentences into tiny 1-2 char fragments across many columns
    if num_cols >= 8 and avg_len < 2.2 and fill_ratio < 0.45:
        return False, 0.0

    if num_rows == 1 and num_cols == 1:
        return False, 0.1

    score = fill_ratio * 0.5 + min(num_cols, 12) * 0.05 + min(num_rows, 20) * 0.02
    return True, score


def _extract_layout_rows_from_page(page: pdfplumber.page.Page) -> list[list[str]]:
    """Fallback extractor: groups words into horizontal lines and splits into columns on wide gaps."""
    words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
    if not words:
        raw_text = page.extract_text() or ""
        lines = [clean_cell_text(ln) for ln in raw_text.splitlines() if clean_cell_text(ln)]
        return [[ln] for ln in lines]

    # Cluster words by vertical top position (within 3.5pt tolerance)
    words.sort(key=lambda w: (round(w["top"] / 3.5), w["x0"]))
    lines: list[list[dict[str, Any]]] = []
    for w in words:
        if not lines or abs(w["top"] - lines[-1][0]["top"]) > 4.0:
            lines.append([w])
        else:
            lines[-1].append(w)

    rows: list[list[str]] = []
    for ln_words in lines:
        ln_words.sort(key=lambda w: w["x0"])
        cells: list[str] = []
        current_tokens = [ln_words[0]["text"]]
        prev_x1 = ln_words[0]["x1"]
        for w in ln_words[1:]:
            gap = w["x0"] - prev_x1
            # Treat horizontal gap >= 14pt as a new column boundary
            if gap >= 14.0:
                cells.append(clean_cell_text(" ".join(current_tokens)))
                current_tokens = [w["text"]]
            else:
                current_tokens.append(w["text"])
            prev_x1 = max(prev_x1, w["x1"])
        cells.append(clean_cell_text(" ".join(current_tokens)))
        if any(cells):
            rows.append(cells)

    if not rows:
        return []
    max_cols = max(len(r) for r in rows)
    return [r + [""] * (max_cols - len(r)) for r in rows]


def _extract_page_tables_pdfplumber(
    page: pdfplumber.page.Page, mode: str
) -> tuple[list[list[list[str]]], str]:
    """Extract tables from a single pdfplumber page according to the chosen mode."""
    strategies: list[tuple[str, dict[str, Any]]] = []

    if mode == "lines":
        strategies = [
            (
                "lines",
                {
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "intersection_tolerance": 3,
                },
            )
        ]
    elif mode == "text":
        strategies = [
            (
                "text",
                {
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                    "snap_tolerance": 3,
                    "min_words_vertical": 2,
                    "min_words_horizontal": 1,
                },
            )
        ]
    elif mode == "layout_text":
        rows = _extract_layout_rows_from_page(page)
        return ([rows] if rows else []), "layout_text"
    else:  # auto
        strategies = [
            (
                "lines",
                {
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "intersection_tolerance": 3,
                },
            ),
            (
                "hybrid",
                {
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "text",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                },
            ),
            (
                "text",
                {
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                    "snap_tolerance": 3,
                    "min_words_vertical": 2,
                    "min_words_horizontal": 1,
                },
            ),
        ]

    for strat_name, settings in strategies:
        try:
            raw_tables = page.extract_tables(table_settings=settings) or []
        except Exception:
            raw_tables = []

        valid_tables: list[list[list[str]]] = []
        preserve_cols = strat_name in ("lines", "hybrid")
        for raw_tbl in raw_tables:
            cleaned = _clean_table(raw_tbl, keep_empty_cols=preserve_cols)
            is_ok, _ = _table_quality_score(cleaned)
            if is_ok:
                valid_tables.append(cleaned)

        if valid_tables:
            return valid_tables, strat_name

    # Final fallback: layout text extraction
    fallback_rows = _extract_layout_rows_from_page(page)
    return ([fallback_rows] if fallback_rows else []), "layout_text"


def _extract_page_gemini_ocr(
    doc: pymupdf.Document, page_idx: int, api_key: str, model_name: str
) -> list[list[list[str]]]:
    """Use Gemini Vision to extract structured tables from a scanned PDF page."""
    from google import genai
    from google.genai import types

    page = doc[page_idx]
    pix = page.get_pixmap(dpi=200)
    png_bytes = pix.tobytes("png")

    client = genai.Client(api_key=api_key)
    prompt = (
        "Extract ALL tables (or structured rows if there is no explicit grid) from this document page. "
        "Preserve Vietnamese diacritics accurately and preserve all numbers and leading zeros exactly as written. "
        "Return ONLY valid JSON with this exact schema:\n"
        '{"tables": [{"rows": [["col1", "col2"], ["val1", "val2"]]}]}\n'
        "Do not wrap in markdown or add any explanation."
    )

    response = client.models.generate_content(
        model=model_name,
        contents=[
            types.Part.from_bytes(data=png_bytes, mime_type="image/png"),
            prompt,
        ],
        config=types.GenerateContentConfig(
            temperature=0.0,
            response_mime_type="application/json",
        ),
    )

    raw_text = (response.text or "").strip()
    if raw_text.startswith("```"):
        raw_text = re.sub(r"^```(?:json)?\s*", "", raw_text)
        raw_text = re.sub(r"\s*```$", "", raw_text)

    data = json.loads(raw_text)
    tables_out: list[list[list[str]]] = []
    for tbl in data.get("tables", []):
        rows = tbl.get("rows", []) if isinstance(tbl, dict) else tbl
        cleaned = _clean_table(rows)
        if cleaned:
            tables_out.append(cleaned)
    return tables_out


def _normalize_row_signature(row: list[str]) -> tuple[str, ...]:
    return tuple(re.sub(r"\s+", " ", cell.strip().lower()) for cell in row)


def _merge_multipage_tables(
    tables: list[dict[str, Any]], dedupe_headers: bool = True
) -> list[dict[str, Any]]:
    """Merge consecutive tables across adjacent pages if column counts match."""
    if not tables:
        return []

    merged: list[dict[str, Any]] = [
        {
            "title": tables[0]["title"],
            "page_start": tables[0]["page_start"],
            "page_end": tables[0]["page_end"],
            "rows": [list(r) for r in tables[0]["rows"]],
        }
    ]

    for tbl in tables[1:]:
        prev = merged[-1]
        prev_cols = len(prev["rows"][0]) if prev["rows"] else 0
        curr_cols = len(tbl["rows"][0]) if tbl["rows"] else 0

        is_adjacent_page = tbl["page_start"] == prev["page_end"] + 1
        same_width = prev_cols > 0 and prev_cols == curr_cols

        if is_adjacent_page and same_width:
            rows_to_add = [list(r) for r in tbl["rows"]]
            if dedupe_headers and prev["rows"] and rows_to_add:
                if _normalize_row_signature(prev["rows"][0]) == _normalize_row_signature(
                    rows_to_add[0]
                ):
                    rows_to_add = rows_to_add[1:]
            prev["rows"].extend(rows_to_add)
            prev["page_end"] = tbl["page_end"]
            if prev["page_start"] == prev["page_end"]:
                prev["title"] = f"Trang {prev['page_start']}"
            else:
                prev["title"] = f"Trang {prev['page_start']}-{prev['page_end']}"
        else:
            merged.append(
                {
                    "title": tbl["title"],
                    "page_start": tbl["page_start"],
                    "page_end": tbl["page_end"],
                    "rows": [list(r) for r in tbl["rows"]],
                }
            )

    return merged


def extract_pdf(file_path: str, options: ExtractionOptions | None = None) -> dict[str, Any]:
    """Extract tables or 1:1 exact layout from a PDF file."""
    opts = options or ExtractionOptions()
    info = inspect_pdf(file_path)
    target_pages = parse_page_range(opts.page_range, info["page_count"])
    api_key = (opts.gemini_api_key or os.environ.get("GEMINI_API_KEY") or "").strip()

    # 1:1 Exact Layout Mode (default for forms, production cards, invoices, multi-page bordered tables)
    if opts.mode == "exact_layout" and not (info["is_scanned"] and api_key):
        layout = extract_pdf_exact_layout(
            file_path,
            target_pages=target_pages,
            dedupe_headers=opts.dedupe_headers,
        )
        if opts.smart_numbers:
            for c in layout["cells"]:
                c["value"] = parse_smart_number(c["text"], locale=opts.number_locale)
        else:
            for c in layout["cells"]:
                c["value"] = c["text"]

        preview_rows = layout.get("preview_rows") or []
        tables_summary = (
            [
                {
                    "title": "Bố cục gốc 1:1",
                    "page_start": target_pages[0],
                    "page_end": target_pages[-1],
                    "rows": preview_rows,
                }
            ]
            if preview_rows
            else []
        )
        return {
            "filename": info["filename"],
            "path": info["path"],
            "file_size": info["file_size"],
            "page_count": info["page_count"],
            "pages_processed": len(target_pages),
            "is_scanned": info["is_scanned"],
            "pdf_type": info["pdf_type"],
            "methods_used": ["exact_layout"],
            "warnings": layout.get("warnings", []),
            "tables": tables_summary,
            "layout": layout,
            "total_tables": 1 if layout.get("cells") else 0,
            "total_rows": layout.get("num_rows", 0),
        }

    raw_tables: list[dict[str, Any]] = []
    methods_used: set[str] = set()
    warnings: list[str] = []

    fitz_doc = pymupdf.open(file_path)
    try:
        with pdfplumber.open(file_path) as plumber_pdf:
            for page_num in target_pages:
                page_idx = page_num - 1
                fitz_page = fitz_doc[page_idx]
                page_text_len = len(fitz_page.get_text("text").strip())
                is_page_scanned = page_text_len < 15

                page_tables: list[list[list[str]]] = []
                used = opts.mode

                if opts.mode == "gemini_ocr" or (is_page_scanned and api_key):
                    if not api_key:
                        warnings.append(
                            f"Trang {page_num}: Chế độ AI OCR cần nhập GEMINI_API_KEY."
                        )
                    else:
                        try:
                            page_tables = _extract_page_gemini_ocr(
                                fitz_doc, page_idx, api_key, opts.gemini_model
                            )
                            used = "gemini_ocr"
                        except Exception as exc:
                            warnings.append(f"Trang {page_num} lỗi AI OCR: {exc}")
                            page_tables = []

                if not page_tables and opts.mode != "gemini_ocr":
                    if is_page_scanned and not api_key:
                        warnings.append(
                            f"Trang {page_num} có thể là ảnh scan (không có lớp text). "
                            "Bật chế độ AI OCR (Gemini) nếu cần đọc file scan."
                        )
                    else:
                        plumber_page = plumber_pdf.pages[page_idx]
                        page_tables, used = _extract_page_tables_pdfplumber(
                            plumber_page, opts.mode
                        )

                if page_tables:
                    methods_used.add(used)
                    for tbl_idx, tbl_rows in enumerate(page_tables, start=1):
                        title = (
                            f"Trang {page_num}"
                            if len(page_tables) == 1
                            else f"Trang {page_num} - Bảng {tbl_idx}"
                        )
                        raw_tables.append(
                            {
                                "title": title,
                                "page_start": page_num,
                                "page_end": page_num,
                                "rows": tbl_rows,
                            }
                        )
    finally:
        fitz_doc.close()

    tables = (
        _merge_multipage_tables(raw_tables, dedupe_headers=opts.dedupe_headers)
        if opts.merge_multipage
        else raw_tables
    )

    # Apply smart number parsing if enabled (skip first header row of each table)
    if opts.smart_numbers:
        for tbl in tables:
            converted_rows: list[list[Any]] = []
            for r_idx, row in enumerate(tbl["rows"]):
                if r_idx == 0:
                    converted_rows.append(list(row))
                else:
                    converted_rows.append(
                        [parse_smart_number(c, locale=opts.number_locale) for c in row]
                    )
            tbl["rows"] = converted_rows

    total_rows = sum(len(t["rows"]) for t in tables)

    return {
        "filename": info["filename"],
        "path": info["path"],
        "file_size": info["file_size"],
        "page_count": info["page_count"],
        "pages_processed": len(target_pages),
        "is_scanned": info["is_scanned"],
        "pdf_type": info["pdf_type"],
        "methods_used": sorted(methods_used),
        "warnings": warnings,
        "tables": tables,
        "total_tables": len(tables),
        "total_rows": total_rows,
    }
