"""Styled Excel (.xlsx) workbook writer supporting separate, multi-sheet, and single-sheet batch modes."""

from __future__ import annotations

import os
import re
import zipfile
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
_INVALID_FILE_CHARS = re.compile(r'[<>:"/\\|?*]')

# Clean professional styling
_HEADER_FILL = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

_SECTION_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
_SECTION_FONT = Font(name="Calibri", size=10, bold=True, color="1E293B")

_ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
_DATA_FONT = Font(name="Calibri", size=10.5, color="0F172A")

_THIN_SIDE = Side(border_style="thin", color="CBD5E1")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)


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
        if isinstance(value, int):
            cell.number_format = "#,##0"
        else:
            cell.number_format = "#,##0.##"
    else:
        text = str(value)
        cell.value = text
        # Force explicit string type for leading-zero codes / formula-like text safety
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

    cell.border = _CELL_BORDER


def _autofit_sheet(ws: Any) -> None:
    """Estimate column widths and set comfortable row heights."""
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


def _write_tables_to_sheet(ws: Any, tables: list[dict[str, Any]]) -> None:
    """Write one or more extracted tables onto an openpyxl worksheet."""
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

        if multiple_tables:
            # Styled section divider header
            title_cell = ws.cell(row=current_row, column=1, value=tbl.get("title", f"Bảng {tbl_idx + 1}"))
            title_cell.font = _SECTION_FONT
            title_cell.fill = _SECTION_FILL
            title_cell.alignment = Alignment(horizontal="left", vertical="center")
            for c in range(2, num_cols + 1):
                ws.cell(row=current_row, column=c).fill = _SECTION_FILL
            ws.row_dimensions[current_row].height = 22
            current_row += 1

        for r_idx, row_data in enumerate(rows):
            is_header = r_idx == 0
            for c_idx in range(num_cols):
                val = row_data[c_idx] if c_idx < len(row_data) else ""
                cell = ws.cell(row=current_row, column=c_idx + 1)
                _write_cell_value(cell, val, is_header=is_header)
                if not is_header and r_idx % 2 == 0:
                    cell.fill = _ZEBRA_FILL

            if is_header:
                ws.row_dimensions[current_row].height = 26
            current_row += 1

        # Blank spacer row between tables
        if multiple_tables and tbl_idx < len(tables) - 1:
            current_row += 1

    if not multiple_tables and ws.max_row >= 2:
        ws.freeze_panes = "A2"

    _autofit_sheet(ws)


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
            _write_tables_to_sheet(ws, res.get("tables", []))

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
        max_data_cols = 0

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
                    max_data_cols = max(max_data_cols, len(row))
                    if r_idx == 0:
                        sig = _normalize_header_sig(row)
                        if master_header_sig is None:
                            master_header_sig = sig
                            master_rows.append(["File nguồn", "Trang", *row])
                            continue
                        elif sig == master_header_sig:
                            # Skip repeated identical header across files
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
        _write_tables_to_sheet(ws, res.get("tables", []))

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
