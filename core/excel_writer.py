"""Excel (.xlsx) workbook writer supporting 1:1 Exact PDF Layout (merges, borders, styles, QR/images)
as well as clean tabular batch modes (separate, multi_sheet, single_sheet).
"""

from __future__ import annotations

import base64
import io
import os
import re
import zipfile
from typing import Any

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.worksheet.pagebreak import Break

_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
_INVALID_FILE_CHARS = re.compile(r'[<>:"/\\|?*]')

# Styling for tabular data-only modes
_HEADER_FILL = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
_HEADER_FONT = Font(name="Arial", size=10.5, bold=True, color="FFFFFF")

_ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
_DATA_FONT = Font(name="Arial", size=10, color="0F172A")

_THIN_GRAY = Side(border_style="thin", color="CBD5E1")
_DATA_BORDER = Border(left=_THIN_GRAY, right=_THIN_GRAY, top=_THIN_GRAY, bottom=_THIN_GRAY)

# Styling for 1:1 Exact Layout mode (crisp form borders like original PDF)
_THIN_BLACK = Side(border_style="thin", color="000000")
_EXACT_BORDER = Border(left=_THIN_BLACK, right=_THIN_BLACK, top=_THIN_BLACK, bottom=_THIN_BLACK)


def _safe_sheet_name(base_name: str, existing: set[str]) -> str:
    """Create a valid, unique Excel sheet title (max 31 chars)."""
    name = os.path.splitext(base_name)[0]
    name = _INVALID_SHEET_CHARS.sub("_", name).strip().strip("'")
    if not name:
        name = "Sheet"
    candidate = name[:31]
    counter = 2
    while candidate.lower() in existing:
        suffix = f" ({counter})"
        candidate = f"{name[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate.lower())
    return candidate


def _safe_filename(base_name: str, ext: str = ".xlsx") -> str:
    stem = os.path.splitext(base_name)[0]
    stem = _INVALID_FILE_CHARS.sub("_", stem).strip() or "converted"
    return f"{stem}{ext}"


def _write_cell_value(cell: Any, value: Any, is_header: bool = False) -> None:
    if value is None:
        cell.value = ""
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        cell.value = value
        cell.number_format = "#,##0" if isinstance(value, int) else "#,##0.##"
    else:
        text = str(value)
        cell.value = text
        if text.startswith(("=", "+", "-", "@")) and not is_header:
            cell.data_type = "s"
        elif len(text) > 1 and text.isdigit() and text.startswith("0"):
            cell.number_format = "@"

    if is_header:
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    else:
        cell.font = _DATA_FONT
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    cell.border = _DATA_BORDER


def _autofit_sheet(ws: Any) -> None:
    """Estimate column widths and set comfortable row heights for data-table sheets."""
    col_widths: dict[int, int] = {}
    for row in ws.iter_rows():
        max_lines = 1
        for cell in row:
            val = cell.value
            if val is None:
                continue
            text = str(val)
            lines = text.split("\n")
            max_lines = max(max_lines, len(lines))
            longest = max((len(ln) for ln in lines), default=0)
            col_widths[cell.column] = max(col_widths.get(cell.column, 0), longest)

        row_idx = row[0].row
        if ws.row_dimensions[row_idx].height is None:
            ws.row_dimensions[row_idx].height = max(20, min(max_lines * 16 + 6, 90))

    for col_idx, width in col_widths.items():
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].width = max(10, min(width + 4, 55))


def _write_exact_layout_to_sheet(ws: Any, layout: dict[str, Any]) -> None:
    """Render a 1:1 exact layout model (merges, borders, fonts, fills, widths, heights, images/QR) to Excel."""
    num_cols = int(layout.get("num_cols", 1))
    col_widths_pt = layout.get("col_widths_pt") or []
    row_heights_pt = layout.get("row_heights_pt") or []
    cells = layout.get("cells") or []
    images = layout.get("images") or []

    # 1. Set exact proportional column widths (avoid bloating narrow sub-columns so A5/A4 prints stay large & crisp)
    for col_idx in range(1, num_cols + 1):
        pt = float(col_widths_pt[col_idx - 1]) if col_idx - 1 < len(col_widths_pt) else 60.0
        excel_w = max(2.6, min(pt / 5.2 + 0.35, 58.0))
        ws.column_dimensions[get_column_letter(col_idx)].width = round(excel_w, 1)

    # 2. Set baseline row heights (cap excessive blank vertical padding in PDF table rows so 2-sided A5 fits cleanly)
    row_min_heights: dict[int, float] = {}
    is_long_multipage = len(row_heights_pt) > 45
    for r_idx, h_pt in enumerate(row_heights_pt, start=1):
        base_h = min(float(h_pt) * 1.02, 24.0) if is_long_multipage else min(float(h_pt) * 1.02, 180.0)
        row_min_heights[r_idx] = max(13.5, base_h)

    # 3. Write cells, styles, borders, and merged spans
    for c in cells:
        r0 = int(c["row_start"])
        r1 = int(c["row_end"])
        c0 = int(c["col_start"])
        c1 = int(c["col_end"])
        val = c.get("value", c.get("text", ""))
        font_size = float(c.get("font_size", 10.0))
        is_bold = bool(c.get("bold", False))
        text_color = c.get("text_color") or "000000"
        fill_color = c.get("fill_color")
        align = c.get("align") or "left"
        bordered = bool(c.get("bordered", False))

        top_cell = ws.cell(row=r0, column=c0)
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            top_cell.value = val
            top_cell.number_format = "#,##0" if isinstance(val, int) else "#,##0.##"
        else:
            s_val = str(val or "")
            top_cell.value = s_val
            if s_val.startswith(("=", "+", "-", "@")):
                top_cell.data_type = "s"
            elif len(s_val) > 1 and s_val.isdigit() and s_val.startswith("0"):
                top_cell.number_format = "@"

        cell_font = Font(name="Arial", size=font_size, bold=is_bold, color=text_color)
        cell_fill = (
            PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
            if fill_color
            else None
        )
        cell_align = Alignment(horizontal=align, vertical="center", wrap_text=True)

        # Apply borders & fills to EVERY cell in the region (required by Excel for merged cells!)
        for rr in range(r0, r1 + 1):
            for cc in range(c0, c1 + 1):
                target = ws.cell(row=rr, column=cc)
                target.font = cell_font
                target.alignment = cell_align
                if cell_fill is not None:
                    target.fill = cell_fill
                if bordered:
                    target.border = _EXACT_BORDER

        if r1 > r0 or c1 > c0:
            try:
                ws.merge_cells(start_row=r0, start_column=c0, end_row=r1, end_column=c1)
            except Exception:
                pass

        # Ensure row height is sufficient for multi-line text inside single-row cells
        if r0 == r1 and isinstance(val, str) and val:
            span_width_chars = sum(
                ws.column_dimensions[get_column_letter(cc)].width or 10.0
                for cc in range(c0, c1 + 1)
            )
            est_lines = 0
            for ln in val.split("\n"):
                # CJK characters are roughly 1.6x wider than Latin chars
                eff_len = sum(1.6 if ord(ch) > 0x2E80 else 1.0 for ch in ln)
                est_lines += max(1, int((eff_len / max(4.0, span_width_chars - 1.5)) + 0.92))
            needed_h = max(16.0, est_lines * (font_size * 1.42) + 6.0)
            row_min_heights[r0] = max(row_min_heights.get(r0, 16.0), min(needed_h, 180.0))

    # 4. Embed images / QR codes neatly centered/inset inside their cell borders
    for img_item in images:
        png_b64 = img_item.get("png_b64")
        if not png_b64:
            continue
        try:
            png_bytes = base64.b64decode(png_b64)
            xl_img = XLImage(io.BytesIO(png_bytes))
            # Scale image compactly (cap at 56px) so multi-row tables fit cleanly on 1 sheet (2-sided A5/A4)
            raw_w = int(float(img_item.get("width_pt", 36.0)) * 0.85)
            raw_h = int(float(img_item.get("height_pt", 36.0)) * 0.85)
            w_px = max(20, min(raw_w, 56))
            h_px = max(20, min(raw_h, 56))
            xl_img.width = w_px
            xl_img.height = h_px

            r0 = int(img_item["row_start"])
            r1 = int(img_item.get("row_end", r0))
            c0 = int(img_item["col_start"])
            c1 = int(img_item.get("col_end", c0))

            # Ensure spanned row(s) are tall enough so the image NEVER overflows into the next row
            needed_total_h_pt = h_px * 0.75 + 6.0  # 1px = 0.75pt + 6pt padding
            current_total_h_pt = sum(row_min_heights.get(rr, 14.0) for rr in range(r0, r1 + 1))
            if current_total_h_pt < needed_total_h_pt:
                extra_per_row = (needed_total_h_pt - current_total_h_pt) / max(1, (r1 - r0 + 1))
                for rr in range(r0, r1 + 1):
                    row_min_heights[rr] = row_min_heights.get(rr, 14.0) + extra_per_row

            # Ensure spanned column(s) are wide enough so the image NEVER touches the right border
            needed_col_chars = w_px / 6.8 + 1.8
            current_col_chars = sum(
                float(ws.column_dimensions[get_column_letter(cc)].width or 10.0)
                for cc in range(c0, c1 + 1)
            )
            if current_col_chars < needed_col_chars:
                extra_w = (needed_col_chars - current_col_chars) / max(1, (c1 - c0 + 1))
                for cc in range(c0, c1 + 1):
                    letter = get_column_letter(cc)
                    ws.column_dimensions[letter].width = round(
                        float(ws.column_dimensions[letter].width or 10.0) + extra_w, 1
                    )

            # Anchor with 4px inset from top-left cell border so black borders stay 100% visible
            pad_emu = pixels_to_EMU(4)
            marker = AnchorMarker(col=c0 - 1, colOff=pad_emu, row=r0 - 1, rowOff=pad_emu)
            size = XDRPositiveSize2D(cx=pixels_to_EMU(w_px), cy=pixels_to_EMU(h_px))
            xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
            ws.add_image(xl_img)
        except Exception:
            continue

    # 5. Apply computed row heights
    for r_idx, h_val in row_min_heights.items():
        ws.row_dimensions[r_idx].height = round(h_val, 1)

    # 6. Configure Print Setup (tight margins + centered + fit-to-1-page-wide + balanced 2-sided break)
    total_rows = len(row_heights_pt)
    if is_long_multipage and total_rows > 0:
        # Find a clean non-merged row boundary around ~56% of total height (so Page 1 fills nicely with no big white gap)
        merged_spans = [(m.min_row, m.max_row) for m in ws.merged_cells.ranges]
        cum_heights: list[float] = []
        running = 0.0
        for r_idx in range(1, total_rows + 1):
            running += float(ws.row_dimensions[r_idx].height or 15.0)
            cum_heights.append(running)
        target_h = min(running * 0.56, 915.0)
        best_break = None
        best_diff = float("inf")
        for r_idx in range(10, total_rows - 4):
            # Never break inside a merged vertical cell!
            if any(mr0 <= r_idx < mr1 for mr0, mr1 in merged_spans):
                continue
            diff = abs(cum_heights[r_idx - 1] - target_h)
            if diff < best_diff:
                best_diff = diff
                best_break = r_idx
        if best_break:
            ws.row_breaks.append(Break(id=best_break))
            # Stretch step rows on Page 1 & Page 2 so both sides fill A5 cleanly without leaving bottom white space
            total_w_chars = sum(
                float(ws.column_dimensions[get_column_letter(c)].width or 8.0)
                for c in range(1, num_cols + 1)
            )
            # In Excel, 1 char + cell padding across many columns ≈ 5.75pt; A5 printable H/W ≈ 1.415
            est_page_capacity_pt = (total_w_chars * 5.75) * 1.415 * 0.96

            def _stretch_range(r_start: int, r_end: int, cap_pt: float) -> None:
                cur_h = sum(float(ws.row_dimensions[r].height or 15.0) for r in range(r_start, r_end + 1))
                slack = cap_pt - cur_h
                if slack > 10.0:
                    targets = [
                        r for r in range(r_start, r_end + 1) if (ws.row_dimensions[r].height or 0) >= 20.0
                    ]
                    if targets:
                        add_each = min(14.0, slack / len(targets))
                        for r in targets:
                            ws.row_dimensions[r].height = round(float(ws.row_dimensions[r].height) + add_each, 1)

            _stretch_range(1, best_break, est_page_capacity_pt)
            _stretch_range(best_break + 1, total_rows, est_page_capacity_pt * 0.96)
    else:
        for br_row in layout.get("page_break_rows") or []:
            if 1 <= int(br_row) < total_rows:
                ws.row_breaks.append(Break(id=int(br_row)))

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A5
    ws.page_setup.fitToWidth = 1
    # Must keep fitToHeight = 0 when manual row_breaks are set, otherwise Excel ignores manual breaks and squishes onto 1 page!
    ws.page_setup.fitToHeight = 0 if len(ws.row_breaks.brk) > 0 else 1
    ws.page_margins.left = 0.12
    ws.page_margins.right = 0.12
    ws.page_margins.top = 0.18
    ws.page_margins.bottom = 0.18
    ws.page_margins.header = 0.08
    ws.page_margins.footer = 0.08
    ws.print_options.horizontalCentered = True
    ws.views.sheetView[0].showGridLines = True


def _looks_like_data_continuation(row: list[Any]) -> bool:
    """Detect if row 0 of a table is actually a numbered data row (e.g., '7 | 自制 | ...') rather than a header."""
    if not row:
        return False
    first = str(row[0] or "").strip()
    if first.isdigit() and int(first) > 1:
        return True
    return False


def _write_tables_to_sheet(ws: Any, tables: list[dict[str, Any]]) -> None:
    """Write one or more extracted data tables cleanly onto an openpyxl worksheet (no fake divider labels)."""
    if not tables:
        ws["A1"] = "Không tìm thấy bảng hoặc dữ liệu văn bản trong file PDF này."
        ws["A1"].font = _DATA_FONT
        ws.column_dimensions["A"].width = 60
        return

    current_row = 1
    multiple_tables = len(tables) > 1

    for tbl_idx, tbl in enumerate(tables):
        rows = tbl.get("rows") or []
        if not rows:
            continue

        num_cols = max(len(r) for r in rows)
        first_is_continuation = _looks_like_data_continuation(rows[0])

        for r_idx, row_data in enumerate(rows):
            is_header = r_idx == 0 and not first_is_continuation
            for c_idx in range(num_cols):
                val = row_data[c_idx] if c_idx < len(row_data) else ""
                cell = ws.cell(row=current_row, column=c_idx + 1)
                _write_cell_value(cell, val, is_header=is_header)
                if not is_header and r_idx % 2 == 0:
                    cell.fill = _ZEBRA_FILL

            if is_header:
                ws.row_dimensions[current_row].height = 26
            current_row += 1

        # Clean single blank spacer row between distinct tables (no fake "Trang X - Bảng Y" text!)
        if multiple_tables and tbl_idx < len(tables) - 1:
            current_row += 1

    if not multiple_tables and ws.max_row >= 2:
        ws.freeze_panes = "A2"

    _autofit_sheet(ws)


def _write_result_to_sheet(ws: Any, res: dict[str, Any]) -> None:
    """Write either an exact 1:1 layout or clean data tables depending on extraction result."""
    layout = res.get("layout")
    if layout and layout.get("cells"):
        _write_exact_layout_to_sheet(ws, layout)
    else:
        _write_tables_to_sheet(ws, res.get("tables", []))


def _normalize_header_sig(row: list[Any]) -> tuple[str, ...]:
    return tuple(re.sub(r"\s+", " ", str(c or "").strip().lower()) for c in row)


def write_batch_to_excel(
    results: list[dict[str, Any]],
    output_dir: str,
    output_mode: str = "separate",
    bundle_name: str = "PDF_to_Excel",
) -> dict[str, Any]:
    """Write extracted PDF results to Excel file(s) based on output_mode.

    output_mode:
      - 'separate': 1 .xlsx per PDF (+ .zip archive if > 1 file)
      - 'multi_sheet': 1 combined .xlsx with 1 sheet per PDF
      - 'single_sheet': 1 combined .xlsx merging all rows into 1 master sheet with source filename & page
    """
    os.makedirs(output_dir, exist_ok=True)
    generated_files: list[dict[str, Any]] = []

    if output_mode == "multi_sheet":
        wb = Workbook()
        wb.remove(wb.active)
        used_names: set[str] = set()
        for res in results:
            sheet_title = _safe_sheet_name(res["filename"], used_names)
            ws = wb.create_sheet(title=sheet_title)
            _write_result_to_sheet(ws, res)

        if not wb.sheetnames:
            wb.create_sheet(title="Empty")

        out_name = _safe_filename(f"{bundle_name}_MultiSheet", ".xlsx")
        out_path = os.path.join(output_dir, out_name)
        wb.save(out_path)
        generated_files.append(
            {
                "filename": out_name,
                "path": out_path,
                "size": os.path.getsize(out_path),
                "source_pdf": "Tất cả file (nhiều Sheet)",
            }
        )
        return {
            "output_mode": output_mode,
            "files": generated_files,
            "primary_download": out_path,
            "primary_filename": out_name,
        }

    if output_mode == "single_sheet":
        wb = Workbook()
        ws = wb.active
        ws.title = "Tong_Hop"

        master_rows: list[list[Any]] = []
        master_header_sig: tuple[str, ...] | None = None

        for res in results:
            fname = res["filename"]
            for tbl in res.get("tables", []):
                rows = tbl.get("rows") or []
                if not rows:
                    continue
                page_label = (
                    str(tbl["page_start"])
                    if tbl["page_start"] == tbl["page_end"]
                    else f"{tbl['page_start']}-{tbl['page_end']}"
                )
                for r_idx, row in enumerate(rows):
                    if r_idx == 0:
                        sig = _normalize_header_sig(row)
                        if master_header_sig is None:
                            master_header_sig = sig
                            master_rows.append(["File nguồn", "Trang", *row])
                            continue
                        elif sig == master_header_sig:
                            continue
                    master_rows.append([fname, page_label, *row])

        if not master_rows:
            ws["A1"] = "Không có dữ liệu nào được trích xuất."
            ws["A1"].font = _DATA_FONT
        else:
            total_cols = max(len(r) for r in master_rows)
            for r_idx, row_data in enumerate(master_rows):
                is_header = r_idx == 0
                for c_idx in range(total_cols):
                    val = row_data[c_idx] if c_idx < len(row_data) else ""
                    cell = ws.cell(row=r_idx + 1, column=c_idx + 1)
                    _write_cell_value(cell, val, is_header=is_header)
                    if not is_header and r_idx % 2 == 0:
                        cell.fill = _ZEBRA_FILL
                if is_header:
                    ws.row_dimensions[r_idx + 1].height = 26
            ws.freeze_panes = "A2"
            _autofit_sheet(ws)

        out_name = _safe_filename(f"{bundle_name}_Gop1Sheet", ".xlsx")
        out_path = os.path.join(output_dir, out_name)
        wb.save(out_path)
        generated_files.append(
            {
                "filename": out_name,
                "path": out_path,
                "size": os.path.getsize(out_path),
                "source_pdf": "Tất cả file (gộp 1 Sheet)",
            }
        )
        return {
            "output_mode": output_mode,
            "files": generated_files,
            "primary_download": out_path,
            "primary_filename": out_name,
        }

    # Default: 'separate' (1 .xlsx per PDF)
    used_filenames: set[str] = set()
    for res in results:
        wb = Workbook()
        ws = wb.active
        ws.title = _safe_sheet_name(res["filename"], set())
        _write_result_to_sheet(ws, res)

        base_out = _safe_filename(res["filename"], ".xlsx")
        stem, ext = os.path.splitext(base_out)
        candidate = base_out
        counter = 2
        while candidate.lower() in used_filenames:
            candidate = f"{stem}_{counter}{ext}"
            counter += 1
        used_filenames.add(candidate.lower())

        out_path = os.path.join(output_dir, candidate)
        wb.save(out_path)
        generated_files.append(
            {
                "filename": candidate,
                "path": out_path,
                "size": os.path.getsize(out_path),
                "source_pdf": res["filename"],
            }
        )

    if len(generated_files) == 1:
        primary_path = generated_files[0]["path"]
        primary_name = generated_files[0]["filename"]
    else:
        zip_name = _safe_filename(f"{bundle_name}_All", ".zip")
        zip_path = os.path.join(output_dir, zip_name)
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for f in generated_files:
                zf.write(f["path"], arcname=f["filename"])
        primary_path = zip_path
        primary_name = zip_name

    return {
        "output_mode": "separate",
        "files": generated_files,
        "primary_download": primary_path,
        "primary_filename": primary_name,
    }
