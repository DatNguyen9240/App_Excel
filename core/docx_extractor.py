"""Word (.docx / .doc) inspection and table/layout extraction engine."""

from __future__ import annotations

import base64
import io
import os
import shutil
import subprocess
import sys
import tempfile
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from core.layout_extractor import _sharpen_if_qr_or_barcode, smart_unwrap_text
from core.pdf_extractor import ExtractionOptions, parse_smart_number

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
_R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"


def _convert_legacy_doc_to_docx(doc_path: str, tmp_dir: str) -> str:
    """Convert legacy binary .doc to .docx using LibreOffice (if available) or MS Word COM on Windows."""
    out_docx = os.path.join(tmp_dir, os.path.splitext(os.path.basename(doc_path))[0] + ".docx")

    # 1. Try LibreOffice headless if installed
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "docx", "--outdir", tmp_dir, doc_path],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=60,
        )
        if os.path.isfile(out_docx):
            return out_docx

    # 2. On Windows, try MS Word COM automation via PowerShell (zero extra Python deps)
    if sys.platform == "win32":
        ps_script = (
            "$word = New-Object -ComObject Word.Application; "
            "$word.Visible = $false; "
            "$word.DisplayAlerts = 0; "
            f"$doc = $word.Documents.Open('{doc_path.replace(chr(39), chr(39)*2)}', $false, $true); "
            f"$doc.SaveAs([ref]'{out_docx.replace(chr(39), chr(39)*2)}', [ref]16); "
            "$doc.Close($false); "
            "$word.Quit()"
        )
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=60,
        )
        if proc.returncode == 0 and os.path.isfile(out_docx):
            return out_docx

    raise RuntimeError(
        "File .doc định dạng Word 97-2003 cũ chưa thể đọc trực tiếp trên môi trường này. "
        "Vui lòng mở bằng Word và Lưu thành .docx (Save As .docx) rồi thử lại."
    )


def inspect_docx(file_path: str) -> dict[str, Any]:
    """Quickly inspect a .docx or .doc file for table/paragraph count and file size."""
    stat = os.stat(file_path)
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".doc":
        return {
            "filename": os.path.basename(file_path),
            "path": os.path.abspath(file_path),
            "file_size": stat.st_size,
            "page_count": 1,
            "is_scanned": False,
            "has_scanned_pages": False,
            "pdf_type": "doc",
        }

    doc = Document(file_path)
    # Estimate logical sections/tables
    table_count = len(doc.tables)
    return {
        "filename": os.path.basename(file_path),
        "path": os.path.abspath(file_path),
        "file_size": stat.st_size,
        "page_count": max(1, table_count),
        "is_scanned": False,
        "has_scanned_pages": False,
        "pdf_type": "docx",
    }


def _extract_images_from_element(el: Any, part: Any) -> list[dict[str, Any]]:
    """Extract embedded images (including QR/logos) from a docx paragraph or cell XML element."""
    images: list[dict[str, Any]] = []
    seen_rids: set[str] = set()
    for blip in el.iter(_A_BLIP):
        rid = blip.get(_R_EMBED)
        if not rid or rid in seen_rids:
            continue
        seen_rids.add(rid)
        rel = part.rels.get(rid)
        if not rel or not hasattr(rel, "target_part"):
            continue
        try:
            from PIL import Image

            raw_bytes = rel.target_part.blob
            pil_img = _sharpen_if_qr_or_barcode(Image.open(io.BytesIO(raw_bytes)))
            w, h = pil_img.size
            # Cap reasonable display points for Excel
            aspect = h / max(1, w)
            disp_w = min(max(24.0, float(w) * 0.6), 72.0)
            disp_h = disp_w * aspect
            buf = io.BytesIO()
            pil_img.save(buf, format="PNG")
            images.append(
                {
                    "width_pt": disp_w,
                    "height_pt": disp_h,
                    "png_b64": base64.b64encode(buf.getvalue()).decode("ascii"),
                }
            )
        except Exception:
            continue
    return images


def _get_cell_bg_hex(tc_pr: Any) -> str | None:
    if tc_pr is None:
        return None
    shd = tc_pr.find(qn("w:shd"))
    if shd is not None:
        fill = shd.get(qn("w:fill"))
        if fill and fill.upper() not in ("AUTO", "FFFFFF", "NONE"):
            clean = fill.lstrip("#").upper()
            if len(clean) == 6:
                return clean
    return None


def _get_cell_text_and_style(cell: Any) -> dict[str, Any]:
    lines: list[str] = []
    bold_hits = 0
    total_runs = 0
    font_sizes: list[float] = []
    text_color: str | None = None
    align = "left"

    for p in cell.paragraphs:
        t = smart_unwrap_text(p.text)
        if t:
            lines.append(t)
        if p.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            align = "center"
        elif p.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
            align = "right"
        for run in p.runs:
            if not run.text.strip():
                continue
            total_runs += 1
            if run.bold:
                bold_hits += 1
            if run.font.size is not None:
                font_sizes.append(float(run.font.size.pt))
            if text_color is None and run.font.color and run.font.color.rgb:
                c_hex = str(run.font.color.rgb).upper()
                if c_hex != "000000":
                    text_color = c_hex

    return {
        "text": "\n".join(lines),
        "bold": total_runs > 0 and bold_hits >= max(1, total_runs / 2),
        "font_size": round(sum(font_sizes) / len(font_sizes), 1) if font_sizes else 10.0,
        "text_color": text_color,
        "fill_color": _get_cell_bg_hex(cell._tc.tcPr),
        "align": align,
    }


def _iter_block_items(doc: Document) -> list[tuple[str, Any]]:
    """Yield ('p', Paragraph) or ('tbl', Table) in exact document body order."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    items: list[tuple[str, Any]] = []
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == f"{_W_NS}p":
            items.append(("p", Paragraph(child, doc)))
        elif child.tag == f"{_W_NS}tbl":
            items.append(("tbl", Table(child, doc)))
    return items


def _extract_table_grid(table: Any, part: Any) -> dict[str, Any]:
    """Extract a python-docx Table preserving grid column counts, horizontal/vertical merges, styles & images."""
    tbl_grid = table._tbl.tblGrid
    grid_cols = tbl_grid.findall(qn("w:gridCol")) if tbl_grid is not None else []
    col_widths_pt = [
        max(18.0, float(gc.get(qn("w:w"), 1200)) / 20.0) for gc in grid_cols
    ]

    raw_rows = table.rows
    num_rows = len(raw_rows)
    if num_rows == 0:
        return {"num_rows": 0, "num_cols": 0, "col_widths_pt": [], "cells": [], "images": [], "rows_matrix": []}

    # Determine column count from gridCol or max row span sum
    num_cols = len(col_widths_pt)
    if num_cols == 0:
        num_cols = max(
            sum(
                int(tc.tcPr.find(qn("w:gridSpan")).get(qn("w:val"), 1))
                if (tc.tcPr is not None and tc.tcPr.find(qn("w:gridSpan")) is not None)
                else 1
                for tc in tr._tr.findall(qn("w:tc"))
            )
            for tr in raw_rows
        )
        col_widths_pt = [65.0] * max(1, num_cols)

    # Track vertical merges (vMerge='restart' starts a span; vMerge with no val / 'continue' extends downward)
    active_vmerge: dict[int, dict[str, Any]] = {}
    cells: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    rows_matrix: list[list[str]] = [[""] * num_cols for _ in range(num_rows)]

    from docx.table import _Cell

    for r_idx, row in enumerate(raw_rows):
        c_cursor = 0
        for tc in row._tr.findall(qn("w:tc")):
            tc_pr = tc.tcPr
            grid_span = 1
            vmerge_state: str | None = None

            if tc_pr is not None:
                gs_el = tc_pr.find(qn("w:gridSpan"))
                if gs_el is not None:
                    grid_span = max(1, int(gs_el.get(qn("w:val"), 1)))
                vm_el = tc_pr.find(qn("w:vMerge"))
                if vm_el is not None:
                    vmerge_state = vm_el.get(qn("w:val"), "continue")

            c0 = c_cursor
            c1 = min(num_cols - 1, c_cursor + grid_span - 1)
            c_cursor += grid_span

            if vmerge_state == "continue":
                # Extend active vertical merge starting above
                if c0 in active_vmerge:
                    active_vmerge[c0]["r1"] = r_idx
                continue

            # Close any previous vMerge at c0
            if c0 in active_vmerge:
                cells.append(active_vmerge.pop(c0))

            cell_obj = _Cell(tc, table)
            info = _get_cell_text_and_style(cell_obj)
            rows_matrix[r_idx][c0] = info["text"]

            cell_imgs = _extract_images_from_element(tc, part)
            for im in cell_imgs:
                images.append(
                    {
                        "r0": r_idx,
                        "r1": r_idx,
                        "c0": c0,
                        "c1": c1,
                        **im,
                    }
                )

            cell_entry = {
                "r0": r_idx,
                "r1": r_idx,
                "c0": c0,
                "c1": c1,
                "text": info["text"],
                "font_size": info["font_size"],
                "bold": info["bold"],
                "text_color": info["text_color"],
                "fill_color": info["fill_color"],
                "align": info["align"],
                "bordered": True,
            }
            if vmerge_state == "restart":
                active_vmerge[c0] = cell_entry
            else:
                cells.append(cell_entry)

    # Flush remaining open vertical merges
    for open_cell in active_vmerge.values():
        cells.append(open_cell)

    return {
        "num_rows": num_rows,
        "num_cols": num_cols,
        "col_widths_pt": col_widths_pt,
        "cells": cells,
        "images": images,
        "rows_matrix": rows_matrix,
    }


def extract_docx(file_path: str, options: ExtractionOptions | None = None) -> dict[str, Any]:
    """Extract tables, paragraphs, merged cells, and images from a .docx or .doc file."""
    opts = options or ExtractionOptions()
    orig_name = os.path.basename(file_path)
    ext = os.path.splitext(file_path)[1].lower()
    stat = os.stat(file_path)

    if ext == ".doc":
        with tempfile.TemporaryDirectory(prefix="doc_conv_") as tmp_dir:
            converted_docx = _convert_legacy_doc_to_docx(file_path, tmp_dir)
            res = extract_docx(converted_docx, opts)
            res["filename"] = orig_name
            res["path"] = os.path.abspath(file_path)
            res["file_size"] = stat.st_size
            res["pdf_type"] = "doc"
            return res

    doc = Document(file_path)
    blocks = _iter_block_items(doc)

    tables_out: list[dict[str, Any]] = []
    table_grids: list[tuple[str, Any]] = []
    para_items: list[dict[str, Any]] = []

    max_cols = 1
    ref_col_widths: list[float] = []

    for kind, obj in blocks:
        if kind == "tbl":
            grid = _extract_table_grid(obj, doc.part)
            if grid["num_rows"] > 0:
                table_grids.append(("tbl", grid))
                if grid["num_cols"] > max_cols:
                    max_cols = grid["num_cols"]
                    ref_col_widths = grid["col_widths_pt"]
                tables_out.append(
                    {
                        "title": f"Bảng {len(tables_out) + 1}",
                        "page_start": 1,
                        "page_end": 1,
                        "rows": grid["rows_matrix"],
                    }
                )
        else:
            txt = smart_unwrap_text(obj.text)
            imgs = _extract_images_from_element(obj._p, doc.part)
            if not txt and not imgs:
                continue
            align = "left"
            if obj.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                align = "center"
            elif obj.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                align = "right"
            is_bold = any(r.bold for r in obj.runs if r.text.strip())
            sizes = [float(r.font.size.pt) for r in obj.runs if r.font.size is not None and r.text.strip()]
            fsize = round(sum(sizes) / len(sizes), 1) if sizes else 10.5
            p_entry = {
                "text": txt,
                "align": align,
                "bold": is_bold,
                "font_size": max(8.5, min(fsize, 22.0)),
                "images": imgs,
            }
            table_grids.append(("p", p_entry))
            para_items.append(p_entry)

    # If document has ONLY paragraphs (no tables), emit a single clean table of lines
    if not tables_out and para_items:
        tables_out.append(
            {
                "title": "Nội dung văn bản",
                "page_start": 1,
                "page_end": 1,
                "rows": [[p["text"]] for p in para_items if p["text"]],
            }
        )

    # Apply smart number parsing for tabular modes
    if opts.smart_numbers:
        for tbl in tables_out:
            converted_rows: list[list[Any]] = []
            for r_idx, row in enumerate(tbl["rows"]):
                if r_idx == 0:
                    converted_rows.append(list(row))
                else:
                    converted_rows.append(
                        [parse_smart_number(c, locale=opts.number_locale) for c in row]
                    )
            tbl["rows"] = converted_rows

    # Build 1:1 exact_layout model when mode == 'exact_layout'
    layout_model = None
    if opts.mode == "exact_layout":
        if not ref_col_widths:
            ref_col_widths = [180.0] * max_cols
        elif len(ref_col_widths) < max_cols:
            ref_col_widths = ref_col_widths + [65.0] * (max_cols - len(ref_col_widths))

        excel_cells: list[dict[str, Any]] = []
        excel_images: list[dict[str, Any]] = []
        row_heights_pt: list[float] = []
        cur_row = 0

        for kind, item in table_grids:
            if kind == "p":
                cur_row += 1
                row_heights_pt.append(max(18.0, item["font_size"] * 1.5 + 4.0))
                val = parse_smart_number(item["text"], locale=opts.number_locale) if opts.smart_numbers else item["text"]
                excel_cells.append(
                    {
                        "row_start": cur_row,
                        "row_end": cur_row,
                        "col_start": 1,
                        "col_end": max_cols,
                        "text": item["text"],
                        "value": val,
                        "font_size": item["font_size"],
                        "bold": item["bold"],
                        "text_color": None,
                        "fill_color": None,
                        "align": item["align"],
                        "bordered": False,
                    }
                )
                for im in item["images"]:
                    excel_images.append(
                        {
                            "row_start": cur_row,
                            "row_end": cur_row,
                            "col_start": 1,
                            "col_end": 1,
                            "width_pt": im["width_pt"],
                            "height_pt": im["height_pt"],
                            "png_b64": im["png_b64"],
                        }
                    )
            else:
                g = item
                for _ in range(g["num_rows"]):
                    row_heights_pt.append(22.0)
                for c in g["cells"]:
                    val = parse_smart_number(c["text"], locale=opts.number_locale) if opts.smart_numbers else c["text"]
                    excel_cells.append(
                        {
                            "row_start": cur_row + c["r0"] + 1,
                            "row_end": cur_row + c["r1"] + 1,
                            "col_start": c["c0"] + 1,
                            "col_end": c["c1"] + 1,
                            "text": c["text"],
                            "value": val,
                            "font_size": c["font_size"],
                            "bold": c["bold"],
                            "text_color": c["text_color"],
                            "fill_color": c["fill_color"],
                            "align": c["align"],
                            "bordered": True,
                        }
                    )
                for im in g["images"]:
                    excel_images.append(
                        {
                            "row_start": cur_row + im["r0"] + 1,
                            "row_end": cur_row + im["r1"] + 1,
                            "col_start": im["c0"] + 1,
                            "col_end": im["c1"] + 1,
                            "width_pt": im["width_pt"],
                            "height_pt": im["height_pt"],
                            "png_b64": im["png_b64"],
                        }
                    )
                cur_row += g["num_rows"]

        layout_model = {
            "num_rows": cur_row,
            "num_cols": max_cols,
            "col_widths_pt": ref_col_widths,
            "row_heights_pt": row_heights_pt,
            "cells": excel_cells,
            "images": excel_images,
            "preview_rows": [],
            "page_break_rows": [],
            "warnings": [],
        }

    total_rows = layout_model["num_rows"] if layout_model else sum(len(t["rows"]) for t in tables_out)

    return {
        "filename": orig_name,
        "path": os.path.abspath(file_path),
        "file_size": stat.st_size,
        "page_count": max(1, len(tables_out)),
        "pages_processed": max(1, len(tables_out)),
        "is_scanned": False,
        "pdf_type": "docx",
        "methods_used": [opts.mode if opts.mode == "exact_layout" else "docx_table"],
        "warnings": [],
        "tables": tables_out,
        "layout": layout_model,
        "total_tables": len(tables_out),
        "total_rows": total_rows,
    }
