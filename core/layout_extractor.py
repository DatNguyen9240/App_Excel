"""Smart Vietnamese/CJK mid-word unwrap and 1:1 Exact PDF Layout Reconstruction Engine."""

from __future__ import annotations

import base64
import io
import re
import unicodedata
from typing import Any

import pdfplumber
import pymupdf

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_MULTI_SPACE_RE = re.compile(r"[ \t]+")

# Vietnamese vowels (with all tone & diacritic variants)
_VI_VOWELS = set(
    "aeiouyAEIOUY"
    "àáảãạăằắẳẵặâầấẩẫậ"
    "ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬ"
    "èéẻẽẹêềếểễệ"
    "ÈÉẺẼẸÊỀẾỂỄỆ"
    "ìíỉĩịÌÍỈĨỊ"
    "òóỏõọôồốổỗộơờớởỡợ"
    "ÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢ"
    "ùúủũụưừứửữự"
    "ÙÚỦŨỤƯỪỨỬỮỰ"
    "ỳýỷỹỵỲÝỶỸỴ"
)

# Valid Vietnamese syllable structure: optional onset + vowel nucleus (1-3 vowels) + optional coda
_VI_ONSET = r"(?:ngh|ng|nh|ch|tr|th|ph|kh|gh|gi|qu|[bcdfghklmnpqrstvwxzđ])?"
_VI_VOWEL_CLASS = (
    r"[aeiouyàáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ]"
)
_VI_CODA = r"(?:ch|ng|nh|[cmnpt])?"
_VI_SYLLABLE_RE = re.compile(
    rf"^{_VI_ONSET}{_VI_VOWEL_CLASS}{{1,3}}{_VI_CODA}$",
    re.IGNORECASE,
)


def _is_cjk(ch: str) -> bool:
    code = ord(ch)
    return (
        0x4E00 <= code <= 0x9FFF
        or 0x3400 <= code <= 0x4DBF
        or 0x2F00 <= code <= 0x2FDF
        or 0x3000 <= code <= 0x303F
        or 0xFF00 <= code <= 0xFFEF
    )


def _is_latin_letter(ch: str) -> bool:
    return ch.isalpha() and not _is_cjk(ch)


def _has_vowel(token: str) -> bool:
    return any(ch in _VI_VOWELS for ch in token)


def _normalize_kangxi_radicals(text: str) -> str:
    """Convert Kangxi compatibility radicals (e.g., ⼯ U+2F2F -> 工 U+5DE5) safely without breaking symbols."""
    out: list[str] = []
    for ch in text:
        code = ord(ch)
        if 0x2F00 <= code <= 0x2FDF or 0x2E80 <= code <= 0x2EFF:
            out.append(unicodedata.normalize("NFKC", ch))
        else:
            out.append(ch)
    return "".join(out)


def _line_script_kind(line: str) -> str:
    """Classify line dominant script: 'cjk', 'latin', or 'mixed'."""
    cjk = sum(1 for c in line if _is_cjk(c))
    lat = sum(1 for c in line if _is_latin_letter(c))
    if cjk > 0 and lat == 0:
        return "cjk"
    if lat > 0 and cjk == 0:
        return "latin"
    if cjk > 0 and lat > 0:
        return "mixed"
    return "other"


def _should_join_without_space(left_line: str, right_line: str) -> bool:
    """Detect whether a PDF hard-wrapped a single word/code/CJK phrase mid-token across a newline."""
    if not left_line or not right_line:
        return False

    last_ch = left_line[-1]
    first_ch = right_line[0]

    # 1. CJK -> CJK continuous phrase wrap (e.g., "渗碳热处理+高频\n热处理...")
    if _is_cjk(last_ch) and _is_cjk(first_ch):
        return True

    # 2. Code / date / identifier split across digits or hyphen (e.g., "2026-11-1\n4", "8018991CTIA05-0\n3")
    if (last_ch.isdigit() or last_ch == "-") and first_ch.isdigit():
        left_tok = left_line.split()[-1]
        right_tok = right_line.split()[0]
        # Avoid merging distinct standalone numbers like "1\n2"; require code/date pattern (hyphen or >= 3 chars)
        if "-" in left_tok or len(left_tok) >= 3 or len(right_tok) == 1:
            return True

    # 3. Alphanumeric code split (e.g., "CTIA05-\n03" or "ABC12\n34")
    if last_ch == "-" and first_ch.isalnum():
        left_tok = left_line.split()[-1]
        if len(left_tok) >= 3 and not left_line.endswith("--"):
            return True

    # 4. Latin / Vietnamese mid-word split (e.g., "trạ\nm", "THỦ\nY", "PHAY TẠ\nO", "c\nhuyển", "vi\nên")
    if _is_latin_letter(last_ch) and _is_latin_letter(first_ch):
        left_tok = re.split(r"[\s/+:,;()]+", left_line)[-1]
        right_tok = re.split(r"[\s/+:,;()]+", right_line)[0]
        # Strip trailing digits from right token for check (e.g., "Y" in "THỦ\nY LỰC1", "G" in "PEENIN\nG")
        right_alpha = re.sub(r"\d+$", "", right_tok)
        left_alpha = re.sub(r"^\d+", "", left_tok)

        if not left_alpha or not right_alpha:
            return False

        # Both fragments must be pure letters (e.g., reject "Ø8.5", "NG數")
        if not (left_alpha.isalpha() and right_alpha.isalpha()):
            return False

        # Case must be compatible: "số lượng" + "NG" (lower + UPPER) are two separate words
        case_ok = (
            (left_alpha.isupper() and right_alpha.isupper())
            or (left_alpha.islower() and right_alpha.islower())
            or (left_alpha[0].isupper() and left_alpha[1:].islower() and right_alpha.islower())
        )
        if not case_ok:
            return False

        # Case A: Either piece has NO vowel at all (e.g., "c"+"huyển", "đ"+"ổi", "trạ"+"m", "LÔ"+"NG", "M"+"ÀI", "SẠ"+"CH")
        if not _has_vowel(left_alpha) or not _has_vowel(right_alpha):
            return True

        # Case B: Both have vowels, check if combining them forms ONE valid Vietnamese syllable
        # e.g., "TẠ"+"O" -> "TẠO", "THỦ"+"Y" -> "THỦY", "MÁ"+"Y" -> "MÁY", "CA"+"O" -> "CAO", "vi"+"ên" -> "viên"
        combined = left_alpha + right_alpha
        # Only trigger when case matches (both lower, both upper, or Title+lower)
        same_case = (
            (left_alpha.isupper() and right_alpha.isupper())
            or (left_alpha.islower() and right_alpha.islower())
            or (left_alpha[0].isupper() and left_alpha[1:].islower() and right_alpha.islower())
        )
        if same_case and _VI_SYLLABLE_RE.match(combined):
            # Avoid accidentally merging two complete separate words like "tự" + "ý" when left already has a coda or distinct word;
            # specifically true when left ends with a vowel (no coda) or right is a 1-2 char vowel/diphthong+coda
            if left_alpha[-1] in _VI_VOWELS:
                return True

    return False


def _should_join_with_space(left_line: str, right_line: str) -> bool:
    """Detect whether two lines are wrapped prose of the same language (vs intentional bilingual line break)."""
    if not left_line or not right_line:
        return False

    # Keep explicit line breaks between CJK line and Latin/Vietnamese translation line!
    # e.g., "工程順序\nThứ tự kỹ thuật" or "Lỗ lục giác\n六角孔" or "長槽孔\nLỗ rãnh dài"
    left_kind = _line_script_kind(left_line)
    right_kind = _line_script_kind(right_line)
    if (left_kind == "cjk" and right_kind == "latin") or (
        left_kind == "latin" and right_kind == "cjk"
    ):
        return False

    # Keep line break if right line starts with a bullet or numbered list item or key-value
    if re.match(r"^(?:[-•*]|\d+[.)])\s+", right_line):
        return False

    # Same-language wrapped text (e.g., "Thứ tự kỹ\nthuật", "Ngày hoàn\nthành", "Lỗ\nrãnh\ndài", "KHỬ\nBAVIA")
    if left_kind == "latin" and right_kind == "latin":
        # Keep break if left ends with sentence/label terminator like ':'
        if left_line.endswith(":"):
            return False
        return True

    # Mixed line continuing with Latin wrapped text (e.g., "油压去披锋1 KHỬ\nBAVIA BẰNG THỦY LỰC1")
    if left_kind == "mixed" and right_kind == "latin":
        if _is_latin_letter(left_line[-1]) or left_line[-1] in "+-/":
            return True

    # Wrapped expression starting with '+' (e.g., "...CARBON\n+XỬ LÝ...")
    if right_line.startswith("+"):
        return True

    return False


def smart_unwrap_text(value: Any) -> str:
    """Clean cell text, normalize Unicode/Kangxi radicals, and repair ERP mid-word line wraps."""
    if value is None:
        return ""
    text = str(value)
    text = _ILLEGAL_XML_RE.sub("", text)
    text = text.replace("\u00a0", " ").replace("\u202f", " ").replace("\u2007", " ").replace("\u200b", "")
    text = _normalize_kangxi_radicals(text)
    text = unicodedata.normalize("NFC", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")

    raw_lines = [_MULTI_SPACE_RE.sub(" ", ln).strip() for ln in text.split("\n")]
    lines = [ln for ln in raw_lines if ln]
    if not lines:
        return ""
    if len(lines) == 1:
        return lines[0]

    merged: list[str] = [lines[0]]
    for nxt in lines[1:]:
        prev = merged[-1]
        if _should_join_without_space(prev, nxt):
            merged[-1] = prev + nxt
        elif _should_join_with_space(prev, nxt):
            sep = "" if nxt.startswith("+") and prev.endswith("+") else " "
            merged[-1] = prev + sep + nxt
        else:
            merged.append(nxt)

    return "\n".join(merged)


# ---------------------------------------------------------------------------
# 1:1 Exact PDF Layout Reconstruction
# ---------------------------------------------------------------------------


def _cluster_coords(coords: list[float], tolerance: float = 4.0) -> list[float]:
    """Cluster nearby 1D coordinates into sorted representative grid positions."""
    if not coords:
        return []
    sorted_vals = sorted(coords)
    clusters: list[list[float]] = [[sorted_vals[0]]]
    for v in sorted_vals[1:]:
        if v - clusters[-1][-1] <= tolerance:
            clusters[-1].append(v)
        else:
            clusters.append([v])
    return [sum(c) / len(c) for c in clusters]


def _nearest_grid_idx(val: float, grid: list[float]) -> int:
    best_idx = 0
    best_dist = abs(val - grid[0])
    for idx, g in enumerate(grid[1:], start=1):
        d = abs(val - g)
        if d < best_dist:
            best_dist = d
            best_idx = idx
    return best_idx


def _rgb_int_to_hex(color_int: int | None) -> str | None:
    if color_int is None:
        return None
    r = (color_int >> 16) & 0xFF
    g = (color_int >> 8) & 0xFF
    b = color_int & 0xFF
    return f"{r:02X}{g:02X}{b:02X}"


def _rgb_tuple_to_hex(color: Any) -> str | None:
    if not color:
        return None
    if isinstance(color, (tuple, list)):
        if len(color) == 3:
            r, g, b = (int(max(0, min(1, float(c))) * 255) for c in color)
            return f"{r:02X}{g:02X}{b:02X}"
        if len(color) == 1:
            v = int(max(0, min(1, float(color[0]))) * 255)
            return f"{v:02X}{v:02X}{v:02X}"
        if len(color) == 4:
            # CMYK -> RGB approximation
            c, m, y, k = (float(x) for x in color)
            r = int(255 * (1 - c) * (1 - k))
            g = int(255 * (1 - m) * (1 - k))
            b = int(255 * (1 - y) * (1 - k))
            return f"{r:02X}{g:02X}{b:02X}"
    return None


def _extract_cell_text_and_style(
    fitz_page: pymupdf.Page,
    bbox: tuple[float, float, float, float],
    fill_rects: list[dict[str, Any]],
) -> dict[str, Any]:
    """Extract cleaned text, font size, bold, color, fill, and alignment for an exact cell bbox."""
    x0, y0, x1, y1 = bbox
    # Slight inset to avoid picking up text from adjacent cells touching the border
    pad = 0.8
    clip = pymupdf.Rect(x0 + pad, y0 + pad, max(x0 + pad + 0.5, x1 - pad), max(y0 + pad + 0.5, y1 - pad))
    text_dict = fitz_page.get_text("dict", clip=clip)

    lines_with_y: list[tuple[float, float, float, str]] = []
    sizes: list[float] = []
    bold_chars = 0
    total_chars = 0
    text_color: str | None = None

    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for ln in block.get("lines", []):
            ln_spans = ln.get("spans", [])
            if not ln_spans:
                continue
            parts: list[str] = []
            ln_x0 = float("inf")
            ln_x1 = float("-inf")
            ln_y0 = ln["bbox"][1]
            for sp in ln_spans:
                t = sp.get("text", "")
                if not t:
                    continue
                parts.append(t)
                sb = sp["bbox"]
                ln_x0 = min(ln_x0, sb[0])
                ln_x1 = max(ln_x1, sb[2])
                non_ws = len(t.strip())
                if non_ws > 0:
                    total_chars += non_ws
                    sizes.append(float(sp.get("size", 10.0)))
                    font_name = str(sp.get("font", "")).lower()
                    flags = int(sp.get("flags", 0))
                    if (flags & 16) or "bold" in font_name or "heavy" in font_name or "black" in font_name:
                        bold_chars += non_ws
                    if text_color is None:
                        c_hex = _rgb_int_to_hex(sp.get("color"))
                        if c_hex and c_hex != "000000":
                            text_color = c_hex
            joined = "".join(parts).strip()
            if joined:
                lines_with_y.append((ln_y0, ln_x0, ln_x1, joined))

    # Sort visual lines top-to-bottom, left-to-right
    lines_with_y.sort(key=lambda item: (round(item[0] / 2.5), item[1]))

    # Merge spans on the same visual line (within 2.5pt vertically)
    grouped_lines: list[tuple[float, float, str]] = []
    for y_pos, lx0, lx1, txt in lines_with_y:
        if grouped_lines and abs(y_pos - grouped_lines[-1][0]) <= 2.5:
            prev_y, prev_x0, prev_txt = grouped_lines[-1]
            grouped_lines[-1] = (prev_y, min(prev_x0, lx0), prev_txt + " " + txt)
        else:
            grouped_lines.append((y_pos, lx0, txt))

    raw_cell_text = "\n".join(item[2] for item in grouped_lines)
    clean_text = smart_unwrap_text(raw_cell_text)

    # Infer horizontal alignment from visual text span positions inside the cell
    align = "left"
    cell_w = max(1.0, x1 - x0)
    if lines_with_y and cell_w > 10:
        min_tx0 = min(item[1] for item in lines_with_y)
        max_tx1 = max(item[2] for item in lines_with_y)
        left_margin = max(0.0, min_tx0 - x0)
        right_margin = max(0.0, x1 - max_tx1)
        if left_margin > 4.0 and right_margin > 4.0 and abs(left_margin - right_margin) <= max(6.0, cell_w * 0.18):
            align = "center"
        elif left_margin > 8.0 and right_margin <= 5.0 and left_margin > right_margin * 2.2:
            align = "right"

    # Detect non-white background fill from PDF filled rects covering this cell
    bg_fill: str | None = None
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    for r in fill_rects:
        if r["x0"] <= cx <= r["x1"] and r["top"] <= cy <= r["bottom"]:
            # Require rect to cover at least 60% of the cell area (avoid tiny vector glyphs/QR squares)
            inter_w = max(0.0, min(x1, r["x1"]) - max(x0, r["x0"]))
            inter_h = max(0.0, min(y1, r["bottom"]) - max(y0, r["top"]))
            cell_area = max(1.0, (x1 - x0) * (y1 - y0))
            if (inter_w * inter_h) / cell_area >= 0.6:
                hex_c = r["fill_hex"]
                if hex_c and hex_c not in ("FFFFFF", "FEFEFE", "FDFDFD"):
                    bg_fill = hex_c
                    break

    font_size = round(sum(sizes) / len(sizes), 1) if sizes else 10.0
    font_size = max(7.5, min(font_size, 24.0))
    is_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.5

    return {
        "text": clean_text,
        "font_size": font_size,
        "bold": is_bold,
        "text_color": text_color,
        "fill_color": bg_fill,
        "align": align,
    }


def _is_white_color(color: Any) -> bool:
    if color is None:
        return True
    if isinstance(color, (tuple, list)):
        if len(color) == 1:
            return float(color[0]) >= 0.94
        if len(color) == 3:
            return all(float(c) >= 0.94 for c in color)
        if len(color) == 4:
            return all(float(c) <= 0.06 for c in color)
    return False


def _collect_visible_edges(plumber_page: pdfplumber.page.Page) -> tuple[list[tuple[float, float, float]], list[tuple[float, float, float]]]:
    """Collect visible non-white horizontal (y, x0, x1) and vertical (x, y0, y1) border segments."""
    h_segs: list[tuple[float, float, float]] = []
    v_segs: list[tuple[float, float, float]] = []

    for ln in plumber_page.lines:
        if not ln.get("stroke", True) or _is_white_color(ln.get("stroking_color")):
            continue
        x0, top, x1, bottom = float(ln["x0"]), float(ln["top"]), float(ln["x1"]), float(ln["bottom"])
        if abs(bottom - top) <= 2.5 and (x1 - x0) >= 2.0:
            h_segs.append(((top + bottom) / 2.0, x0, x1))
        elif abs(x1 - x0) <= 2.5 and (bottom - top) >= 2.0:
            v_segs.append(((x0 + x1) / 2.0, top, bottom))

    for r in plumber_page.rects:
        x0, top, x1, bottom = float(r["x0"]), float(r["top"]), float(r["x1"]), float(r["bottom"])
        w, h = x1 - x0, bottom - top
        if r.get("stroke", False) and not _is_white_color(r.get("stroking_color")):
            if w >= 2.0 and h >= 2.0:
                h_segs.append((top, x0, x1))
                h_segs.append((bottom, x0, x1))
                v_segs.append((x0, top, bottom))
                v_segs.append((x1, top, bottom))
        if r.get("fill", False) and not _is_white_color(r.get("non_stroking_color")):
            if h <= 3.0 and w >= 2.0:
                h_segs.append(((top + bottom) / 2.0, x0, x1))
            elif w <= 3.0 and h >= 2.0:
                v_segs.append(((x0 + x1) / 2.0, top, bottom))

    return h_segs, v_segs


def _cell_has_visible_border(
    bbox: tuple[float, float, float, float],
    h_segs: list[tuple[float, float, float]],
    v_segs: list[tuple[float, float, float]],
    tol: float = 2.5,
) -> bool:
    """Return True if at least 2 sides of the cell bbox have visible non-white border segments."""
    x0, y0, x1, y1 = bbox
    sides = 0
    if any(abs(y - y0) <= tol and sx1 >= x0 + 2 and sx0 <= x1 - 2 for y, sx0, sx1 in h_segs):
        sides += 1
    if any(abs(y - y1) <= tol and sx1 >= x0 + 2 and sx0 <= x1 - 2 for y, sx0, sx1 in h_segs):
        sides += 1
    if any(abs(x - x0) <= tol and sy1 >= y0 + 2 and sy0 <= y1 - 2 for x, sy0, sy1 in v_segs):
        sides += 1
    if any(abs(x - x1) <= tol and sy1 >= y0 + 2 and sy0 <= y1 - 2 for x, sy0, sy1 in v_segs):
        sides += 1
    return sides >= 2


def _sharpen_if_qr_or_barcode(pil_img: Any) -> Any:
    """Turn blurry low-DPI monochrome QR codes / barcodes into crisp pure black-and-white graphics."""
    from PIL import Image

    rgb = pil_img.convert("RGB")
    w, h = rgb.size
    if w < 12 or h < 12 or w > 600 or h > 600:
        return pil_img.convert("RGBA")

    # Check if image is near-monochrome (preserve colored logos/stamps untouched)
    sample = rgb.resize((32, 32), Image.Resampling.BILINEAR)
    px = list(sample.getdata())
    chroma = sum(max(p) - min(p) for p in px) / len(px)
    if chroma > 18.0:
        return pil_img.convert("RGBA")

    # Upscale blurry anti-aliased QR/barcode to >= 240px and apply crisp binary threshold
    gray = rgb.convert("L")
    scale = max(2, min(4, 240 // max(1, min(w, h))))
    if scale > 1:
        gray = gray.resize((w * scale, h * scale), Image.Resampling.BICUBIC)
    crisp = gray.point(lambda v: 0 if v < 145 else 255, mode="L")
    return crisp.convert("RGBA")


def _extract_page_images(
    fitz_page: pymupdf.Page,
    table_cells: list[tuple[float, float, float, float]],
    small_dark_rects: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Extract raster images AND vector QR codes (dense grids of tiny black squares) with exact bboxes."""
    images: list[dict[str, Any]] = []
    seen_rects: list[tuple[float, float, float, float]] = []

    def _already_covered(rect: tuple[float, float, float, float]) -> bool:
        rx0, ry0, rx1, ry1 = rect
        rcx, rcy = (rx0 + rx1) / 2.0, (ry0 + ry1) / 2.0
        for sx0, sy0, sx1, sy1 in seen_rects:
            if sx0 <= rcx <= sx1 and sy0 <= rcy <= sy1:
                return True
        return False

    # 1. Embedded raster images (logos, barcodes, QR images)
    for img_info in fitz_page.get_images(full=True):
        xref = img_info[0]
        try:
            rects = fitz_page.get_image_rects(xref)
        except Exception:
            rects = []
        for rect in rects:
            if rect.width < 12 or rect.height < 12:
                continue
            # Skip full-page background scans
            if rect.width > fitz_page.rect.width * 0.85 and rect.height > fitz_page.rect.height * 0.85:
                continue
            bbox = (float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1))
            if _already_covered(bbox):
                continue
            try:
                # Extract clean embedded raster image directly (avoids capturing adjacent PDF table borders)
                extracted = fitz_page.parent.extract_image(xref) if fitz_page.parent else None
                if extracted and extracted.get("image"):
                    from PIL import Image

                    pil_img = _sharpen_if_qr_or_barcode(Image.open(io.BytesIO(extracted["image"])))
                    buf = io.BytesIO()
                    pil_img.save(buf, format="PNG")
                    png_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                else:
                    inset = pymupdf.Rect(rect.x0 + 1.5, rect.y0 + 1.5, rect.x1 - 1.5, rect.y1 - 1.5)
                    pix = fitz_page.get_pixmap(clip=inset if inset.width > 8 and inset.height > 8 else rect, dpi=160)
                    png_b64 = base64.b64encode(pix.tobytes("png")).decode("ascii")
                images.append({"bbox": bbox, "png_b64": png_b64})
                seen_rects.append(bbox)
            except Exception:
                continue

    # 2. Vector QR codes / barcodes (drawn as many small dark squares or thin bars) anywhere on the page
    for cluster_bbox in small_dark_rects:
        bx0, by0, bx1, by1 = cluster_bbox
        if _already_covered(cluster_bbox):
            continue
        pad = 2.0
        clip = pymupdf.Rect(bx0 - pad, by0 - pad, bx1 + pad, by1 + pad) & fitz_page.rect
        try:
            pix = fitz_page.get_pixmap(clip=clip, dpi=200)
            images.append(
                {
                    "bbox": (float(clip.x0), float(clip.y0), float(clip.x1), float(clip.y1)),
                    "png_b64": base64.b64encode(pix.tobytes("png")).decode("ascii"),
                }
            )
            seen_rects.append((float(clip.x0), float(clip.y0), float(clip.x1), float(clip.y1)))
        except Exception:
            continue

    return images


def _detect_vector_codes(fitz_page: pymupdf.Page) -> list[tuple[float, float, float, float]]:
    """Find vector-drawn QR codes / barcodes anywhere on the page by clustering small dark shapes."""
    marks: list[list[float]] = []
    try:
        drawings = fitz_page.get_drawings()
    except Exception:
        return []

    for d in drawings:
        fill = d.get("fill")
        if not fill:
            continue
        lum = sum(float(v) for v in fill[:3]) / max(1, len(fill[:3]))
        if lum > 0.35:
            continue
        # A single drawing may contain many sub-rectangles (one path with 30 bars / 400 QR modules)
        sub_rects: list[Any] = []
        for it in d.get("items", []):
            if it and it[0] == "re":
                sub_rects.append(it[1])
            elif it and it[0] == "qu":
                sub_rects.append(it[1].rect)
        if not sub_rects and d.get("rect") is not None:
            sub_rects.append(d["rect"])

        for r in sub_rects:
            w, h = float(r.width), float(r.height)
            # QR modules: small, non-hairline squares (exclude thin table-border fragments)
            is_module = w <= 8.0 and h <= 8.0 and min(w, h) >= 0.8 and max(w, h) <= min(w, h) * 3.0
            # 1D barcode bars: thin VERTICAL bars only (horizontal table borders never qualify)
            is_bar = w <= 4.0 and h >= 3.0 * w and h <= 80.0 and h >= 6.0
            if is_module or is_bar:
                marks.append([float(r.x0), float(r.y0), float(r.x1), float(r.y1)])

    if len(marks) < 12:
        return []

    # Greedy spatial clustering (gap tolerance 2.5pt)
    tol = 2.5
    clusters: list[dict[str, Any]] = []
    for m in sorted(marks, key=lambda v: (v[1], v[0])):
        placed = None
        for cl in clusters:
            b = cl["bbox"]
            if m[0] <= b[2] + tol and m[2] >= b[0] - tol and m[1] <= b[3] + tol and m[3] >= b[1] - tol:
                placed = cl
                break
        if placed is None:
            clusters.append({"bbox": list(m), "count": 1})
        else:
            b = placed["bbox"]
            b[0], b[1] = min(b[0], m[0]), min(b[1], m[1])
            b[2], b[3] = max(b[2], m[2]), max(b[3], m[3])
            placed["count"] += 1

    # Merge clusters that ended up overlapping after growth
    merged = True
    while merged:
        merged = False
        for i in range(len(clusters)):
            for j in range(i + 1, len(clusters)):
                a, b = clusters[i]["bbox"], clusters[j]["bbox"]
                if a[0] <= b[2] + tol and a[2] >= b[0] - tol and a[1] <= b[3] + tol and a[3] >= b[1] - tol:
                    a[0], a[1] = min(a[0], b[0]), min(a[1], b[1])
                    a[2], a[3] = max(a[2], b[2]), max(a[3], b[3])
                    clusters[i]["count"] += clusters[j]["count"]
                    clusters.pop(j)
                    merged = True
                    break
            if merged:
                break

    out: list[tuple[float, float, float, float]] = []
    for cl in clusters:
        x0, y0, x1, y1 = cl["bbox"]
        w, h = x1 - x0, y1 - y0
        if cl["count"] >= 12 and 14.0 <= w <= 320.0 and 8.0 <= h <= 220.0:
            out.append((x0, y0, x1, y1))
    return out


def _extract_free_text_cells(
    fitz_page: pymupdf.Page,
    table_bboxes: list[tuple[float, float, float, float]],
    page_w: float,
) -> list[dict[str, Any]]:
    """Extract text elements that lie OUTSIDE bordered tables (titles, form headers, footers)."""

    def _inside_any_table(bx0: float, by0: float, bx1: float, by1: float) -> bool:
        cx, cy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
        for tx0, ty0, tx1, ty1 in table_bboxes:
            if tx0 - 1.5 <= cx <= tx1 + 1.5 and ty0 - 1.5 <= cy <= ty1 + 1.5:
                return True
        return False

    raw_spans: list[dict[str, Any]] = []
    text_dict = fitz_page.get_text("dict")
    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for ln in block.get("lines", []):
            for sp in ln.get("spans", []):
                raw_txt = sp.get("text", "")
                if not raw_txt.strip():
                    continue
                bx0, by0, bx1, by1 = sp["bbox"]
                if _inside_any_table(bx0, by0, bx1, by1):
                    continue
                font_name = str(sp.get("font", "")).lower()
                flags = int(sp.get("flags", 0))
                raw_spans.append(
                    {
                        "x0": float(bx0),
                        "y0": float(by0),
                        "x1": float(bx1),
                        "y1": float(by1),
                        "text": raw_txt,
                        "size": float(sp.get("size", 10.0)),
                        "bold": bool((flags & 16) or "bold" in font_name or "heavy" in font_name),
                        "color": _rgb_int_to_hex(sp.get("color")),
                    }
                )

    if not raw_spans:
        return []

    # Group spans into horizontal visual rows (within 4pt vertically)
    raw_spans.sort(key=lambda s: (round(s["y0"] / 4.0), s["x0"]))
    rows: list[list[dict[str, Any]]] = []
    for sp in raw_spans:
        if rows and abs(sp["y0"] - rows[-1][0]["y0"]) <= 4.5:
            rows[-1].append(sp)
        else:
            rows.append([sp])

    free_cells: list[dict[str, Any]] = []
    for row_spans in rows:
        row_spans.sort(key=lambda s: s["x0"])
        # Merge adjacent spans on same row if horizontal gap < 10pt
        merged_groups: list[list[dict[str, Any]]] = [[row_spans[0]]]
        for sp in row_spans[1:]:
            prev_x1 = max(item["x1"] for item in merged_groups[-1])
            if sp["x0"] - prev_x1 < 10.0:
                merged_groups[-1].append(sp)
            else:
                merged_groups.append([sp])

        # Detect centered full-width title line (single group near horizontal center with title-sized font)
        is_centered_title = False
        if len(merged_groups) == 1:
            g = merged_groups[0]
            gx0 = min(s["x0"] for s in g)
            gx1 = max(s["x1"] for s in g)
            g_size = sum(s["size"] for s in g) / len(g)
            center_diff = abs(((gx0 + gx1) / 2.0) - (page_w / 2.0))
            if g_size >= 11.5 and center_diff <= page_w * 0.09 and gx0 > page_w * 0.12:
                is_centered_title = True

        for g in merged_groups:
            gx0 = min(s["x0"] for s in g)
            gy0 = min(s["y0"] for s in g)
            gx1 = max(s["x1"] for s in g)
            gy1 = max(s["y1"] for s in g)
            parts: list[str] = [g[0]["text"]]
            for prev_s, cur_s in zip(g, g[1:]):
                gap = cur_s["x0"] - prev_s["x1"]
                min_space_gap = max(0.9, cur_s["size"] * 0.08)
                needs_space = (
                    gap >= min_space_gap
                    and not prev_s["text"].endswith(" ")
                    and not cur_s["text"].startswith(" ")
                )
                parts.append((" " if needs_space else "") + cur_s["text"])
            text = smart_unwrap_text("".join(parts).strip())
            avg_size = round(sum(s["size"] for s in g) / len(g), 1)
            is_bold = any(s["bold"] for s in g)
            c_hex = next((s["color"] for s in g if s["color"] and s["color"] != "000000"), None)
            free_cells.append(
                {
                    "bbox": (gx0, gy0, gx1, gy1),
                    "text": text,
                    "font_size": max(8.0, min(avg_size, 24.0)),
                    "bold": is_bold,
                    "text_color": c_hex,
                    "fill_color": None,
                    "align": "center" if is_centered_title else "left",
                    "full_width": is_centered_title,
                    "bordered": False,
                }
            )

    return free_cells


def extract_pdf_exact_layout(
    file_path: str,
    target_pages: list[int],
    dedupe_headers: bool = False,
) -> dict[str, Any]:
    """Reconstruct exact 1:1 PDF layout (merged cells, column widths, row heights, borders, styles, QR/images)."""
    fitz_doc = pymupdf.open(file_path)
    page_layouts: list[dict[str, Any]] = []
    all_x_coords: list[float] = []
    warnings: list[str] = []

    try:
        with pdfplumber.open(file_path) as plumber_pdf:
            for page_num in target_pages:
                page_idx = page_num - 1
                fitz_page = fitz_doc[page_idx]
                plumber_page = plumber_pdf.pages[page_idx]
                page_w = float(plumber_page.width)

                page_text_len = len(fitz_page.get_text("text").strip())
                if page_text_len < 15:
                    has_content = bool(fitz_page.get_images(full=False) or fitz_page.get_drawings())
                    if not has_content:
                        # Completely blank trailing page — skip quietly
                        continue
                    warnings.append(
                        f"Trang {page_num} có thể là ảnh scan (không có lớp chữ). "
                        "Hãy chọn chế độ AI OCR nếu cần trích xuất chữ từ ảnh scan."
                    )

                # Collect filled rects for cell background detection & vector QR detection
                fill_rects: list[dict[str, Any]] = []
                small_dark_rects: list[dict[str, Any]] = []
                for rect in plumber_page.rects:
                    if not rect.get("fill"):
                        continue
                    fill_hex = _rgb_tuple_to_hex(rect.get("non_stroking_color"))
                    if not fill_hex:
                        continue
                    w = float(rect["x1"]) - float(rect["x0"])
                    h = float(rect["bottom"]) - float(rect["top"])
                    entry = {
                        "x0": float(rect["x0"]),
                        "top": float(rect["top"]),
                        "x1": float(rect["x1"]),
                        "bottom": float(rect["bottom"]),
                        "fill_hex": fill_hex,
                    }
                    if w <= 8.0 and h <= 8.0 and fill_hex in ("000000", "010101", "111111"):
                        small_dark_rects.append(entry)
                    elif w >= 12.0 and h >= 8.0:
                        fill_rects.append(entry)

                # Collect visible non-white border segments to distinguish real bordered tables from invisible spacer grids
                h_segs, v_segs = _collect_visible_edges(plumber_page)

                # Find bordered tables with exact cell bboxes (preserving merged cells!)
                table_settings = {
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "intersection_tolerance": 3,
                }
                found_tables = plumber_page.find_tables(table_settings=table_settings) or []

                # Keep ONLY tables whose cells actually have visible (non-white) borders
                valid_tables = []
                for t in found_tables:
                    if (t.bbox[2] - t.bbox[0]) < 40.0 or (t.bbox[3] - t.bbox[1]) < 14.0 or len(t.cells) < 2:
                        continue
                    sample_cells = [c for c in t.cells if c is not None][:24]
                    visible_count = sum(1 for c in sample_cells if _cell_has_visible_border(c, h_segs, v_segs))
                    if visible_count >= max(1, len(sample_cells) // 3):
                        valid_tables.append(t)

                table_bboxes = [tuple(float(v) for v in t.bbox) for t in valid_tables]
                all_table_cells: list[tuple[float, float, float, float]] = []
                cells_out: list[dict[str, Any]] = []

                for tbl in valid_tables:
                    for raw_cell in tbl.cells:
                        if raw_cell is None:
                            continue
                        cb = tuple(float(v) for v in raw_cell)
                        all_table_cells.append(cb)
                        all_x_coords.extend([cb[0], cb[2]])
                        info = _extract_cell_text_and_style(fitz_page, cb, fill_rects)
                        cells_out.append(
                            {
                                "bbox": cb,
                                "text": info["text"],
                                "font_size": info["font_size"],
                                "bold": info["bold"],
                                "text_color": info["text_color"],
                                "fill_color": info["fill_color"],
                                "align": info["align"],
                                "full_width": False,
                                "bordered": _cell_has_visible_border(cb, h_segs, v_segs),
                            }
                        )

                # Extract free-floating text outside visible bordered tables (titles, unbordered headers, footers)
                free_cells = _extract_free_text_cells(fitz_page, table_bboxes, page_w)
                for fc in free_cells:
                    if not fc["full_width"]:
                        fx0 = fc["bbox"][0]
                        if not any(abs(fx0 - tx) <= 10.0 for tx in all_x_coords):
                            all_x_coords.append(fx0)
                    cells_out.append(fc)

                # Extract images & vector QR codes
                images = _extract_page_images(fitz_page, all_table_cells, _detect_vector_codes(fitz_page))

                # Build page Y-grid from all cell top/bottom boundaries
                y_coords: list[float] = []
                for c in cells_out:
                    y_coords.extend([c["bbox"][1], c["bbox"][3]])
                for img in images:
                    y_coords.extend([img["bbox"][1], img["bbox"][3]])

                y_grid = _cluster_coords(y_coords, tolerance=3.5)

                page_layouts.append(
                    {
                        "page_num": page_num,
                        "page_w": page_w,
                        "y_grid": y_grid,
                        "cells": cells_out,
                        "images": images,
                    }
                )
    finally:
        fitz_doc.close()

    # Build unified X-column grid across ALL pages so multi-page tables align 1:1!
    x_grid = _cluster_coords(all_x_coords, tolerance=4.5)
    if len(x_grid) < 2:
        x_grid = [0.0, 500.0]

    # Filter out micro-columns (< 6pt wide) by merging closely spaced X lines
    clean_x = [x_grid[0]]
    for xv in x_grid[1:]:
        if xv - clean_x[-1] >= 6.0:
            clean_x.append(xv)
    if len(clean_x) < 2:
        clean_x = [x_grid[0], x_grid[-1]]
    x_grid = clean_x

    num_cols = len(x_grid) - 1
    col_widths_pt = [max(14.0, x_grid[i + 1] - x_grid[i]) for i in range(num_cols)]

    # Assemble stacked multi-page worksheet model (1-based Excel row/col indices)
    excel_cells: list[dict[str, Any]] = []
    excel_images: list[dict[str, Any]] = []
    row_heights_pt: list[float] = []
    preview_matrix: list[list[str]] = []
    page_break_rows: list[int] = []

    current_row_offset = 0
    first_table_header_sig: tuple[str, ...] | None = None

    for p_idx, pl in enumerate(page_layouts):
        y_grid = pl["y_grid"]
        if len(y_grid) < 2:
            continue

        # Filter micro-rows (< 6pt)
        clean_y = [y_grid[0]]
        for yv in y_grid[1:]:
            if yv - clean_y[-1] >= 6.0:
                clean_y.append(yv)
        if len(clean_y) < 2:
            continue
        y_grid = clean_y

        page_num_rows = len(y_grid) - 1
        page_row_heights = [max(14.0, y_grid[i + 1] - y_grid[i]) for i in range(page_num_rows)]

        # Map each cell on this page to (r0, r1, c0, c1) 0-based inclusive
        mapped_cells: list[dict[str, Any]] = []
        occupied_rows: set[int] = set()

        for c in pl["cells"]:
            bx0, by0, bx1, by1 = c["bbox"]
            r0 = _nearest_grid_idx(by0, y_grid)
            r1 = max(r0, _nearest_grid_idx(by1, y_grid) - 1)
            r0 = min(r0, page_num_rows - 1)
            r1 = min(r1, page_num_rows - 1)

            if c["full_width"]:
                c0, c1 = 0, num_cols - 1
            else:
                c0 = _nearest_grid_idx(bx0, x_grid)
                c1 = max(c0, _nearest_grid_idx(bx1, x_grid) - 1)
                c0 = min(c0, num_cols - 1)
                c1 = min(c1, num_cols - 1)

            # Only mark row occupied if bordered OR has text
            if c["bordered"] or c["text"]:
                for rr in range(r0, r1 + 1):
                    occupied_rows.add(rr)

            mapped_cells.append(
                {
                    "r0": r0,
                    "r1": r1,
                    "c0": c0,
                    "c1": c1,
                    "text": c["text"],
                    "font_size": c["font_size"],
                    "bold": c["bold"],
                    "text_color": c["text_color"],
                    "fill_color": c["fill_color"],
                    "align": c["align"],
                    "bordered": c["bordered"],
                }
            )

        # Also keep rows containing images
        mapped_images: list[dict[str, Any]] = []
        for img in pl["images"]:
            bx0, by0, bx1, by1 = img["bbox"]
            r0 = min(_nearest_grid_idx(by0, y_grid), page_num_rows - 1)
            r1 = min(max(r0, _nearest_grid_idx(by1, y_grid) - 1), page_num_rows - 1)
            c0 = min(_nearest_grid_idx(bx0, x_grid), num_cols - 1)
            c1 = min(max(c0, _nearest_grid_idx(bx1, x_grid) - 1), num_cols - 1)
            for rr in range(r0, r1 + 1):
                occupied_rows.add(rr)
            mapped_images.append(
                {
                    "r0": r0,
                    "r1": r1,
                    "c0": c0,
                    "c1": c1,
                    "width_pt": max(14.0, bx1 - bx0),
                    "height_pt": max(14.0, by1 - by0),
                    "png_b64": img["png_b64"],
                }
            )

        # Compress completely blank gap rows (compact layout so headers don't bloat and fit 1 printed page)
        row_remap: dict[int, int] = {}
        new_r = 0
        for rr in range(page_num_rows):
            if rr in occupied_rows:
                row_remap[rr] = new_r
                new_r += 1

        if new_r == 0:
            continue

        # Compute remapped row heights
        remapped_heights = [16.0] * new_r
        for old_r, target_r in row_remap.items():
            if target_r < new_r:
                remapped_heights[target_r] = page_row_heights[old_r]

        # Build page preview rows and detect optional repeated header on subsequent pages
        page_preview: list[list[str]] = [[""] * num_cols for _ in range(new_r)]
        final_page_cells: list[dict[str, Any]] = []

        # Deduplicate overlapping cells (prefer bordered over free-text)
        mapped_cells.sort(key=lambda item: (0 if item["bordered"] else 1, item["r0"], item["c0"]))
        cell_grid_taken: set[tuple[int, int]] = set()

        for mc in mapped_cells:
            if mc["r0"] not in row_remap:
                continue
            nr0 = row_remap[mc["r0"]]
            # Find last valid remapped row <= mc["r1"]
            valid_r1s = [row_remap[rr] for rr in range(mc["r0"], mc["r1"] + 1) if rr in row_remap and row_remap[rr] < new_r]
            if not valid_r1s:
                continue
            nr1 = max(valid_r1s)
            if nr0 >= new_r:
                continue

            # Skip if already occupied by a bordered cell
            overlap = any(
                (rr, cc) in cell_grid_taken
                for rr in range(nr0, nr1 + 1)
                for cc in range(mc["c0"], mc["c1"] + 1)
            )
            if overlap:
                continue
            for rr in range(nr0, nr1 + 1):
                for cc in range(mc["c0"], mc["c1"] + 1):
                    cell_grid_taken.add((rr, cc))

            page_preview[nr0][mc["c0"]] = mc["text"]
            final_page_cells.append(
                {
                    "r0": nr0,
                    "r1": nr1,
                    "c0": mc["c0"],
                    "c1": mc["c1"],
                    "text": mc["text"],
                    "font_size": mc["font_size"],
                    "bold": mc["bold"],
                    "text_color": mc["text_color"],
                    "fill_color": mc["fill_color"],
                    "align": mc["align"],
                    "bordered": mc["bordered"],
                }
            )

        # Auto-expand unbordered cells rightward into empty adjacent columns so labels/dates stay on 1 line
        for fc in final_page_cells:
            if fc["bordered"] or fc["c1"] >= num_cols - 1:
                continue
            next_c = fc["c1"] + 1
            while next_c < num_cols:
                if any((rr, next_c) in cell_grid_taken for rr in range(fc["r0"], fc["r1"] + 1)):
                    break
                for rr in range(fc["r0"], fc["r1"] + 1):
                    cell_grid_taken.add((rr, next_c))
                fc["c1"] = next_c
                next_c += 1

        # Optional: skip repeated header row on page 2+ if identical to page 1's main bordered table header
        skip_first_row = False
        if dedupe_headers and p_idx > 0 and page_preview:
            first_sig = tuple(re.sub(r"\s+", " ", v.strip().lower()) for v in page_preview[0])
            if first_table_header_sig and first_sig == first_table_header_sig and any(first_sig):
                skip_first_row = True

        if p_idx == 0:
            # Record first dense bordered row as header signature candidate
            for r_row in page_preview:
                if sum(1 for v in r_row if v) >= max(3, num_cols // 2):
                    first_table_header_sig = tuple(re.sub(r"\s+", " ", v.strip().lower()) for v in r_row)
                    break

        row_shift = -1 if skip_first_row else 0
        kept_rows = new_r - (1 if skip_first_row else 0)

        for fc in final_page_cells:
            if skip_first_row and fc["r0"] == 0:
                continue
            excel_cells.append(
                {
                    "row_start": current_row_offset + fc["r0"] + row_shift + 1,
                    "row_end": current_row_offset + fc["r1"] + row_shift + 1,
                    "col_start": fc["c0"] + 1,
                    "col_end": fc["c1"] + 1,
                    "text": fc["text"],
                    "font_size": fc["font_size"],
                    "bold": fc["bold"],
                    "text_color": fc["text_color"],
                    "fill_color": fc["fill_color"],
                    "align": fc["align"],
                    "bordered": fc["bordered"],
                }
            )

        for img in mapped_images:
            if img["r0"] not in row_remap:
                continue
            nr0 = row_remap[img["r0"]]
            if skip_first_row and nr0 == 0:
                continue
            valid_r1s = [row_remap[rr] for rr in range(img["r0"], img["r1"] + 1) if rr in row_remap and row_remap[rr] < new_r]
            nr1 = max(valid_r1s) if valid_r1s else nr0
            excel_images.append(
                {
                    "row_start": current_row_offset + nr0 + row_shift + 1,
                    "row_end": current_row_offset + nr1 + row_shift + 1,
                    "col_start": img["c0"] + 1,
                    "col_end": img["c1"] + 1,
                    "width_pt": img["width_pt"],
                    "height_pt": img["height_pt"],
                    "png_b64": img["png_b64"],
                }
            )

        row_heights_pt.extend(remapped_heights[1:] if skip_first_row else remapped_heights)
        preview_matrix.extend(page_preview[1:] if skip_first_row else page_preview)
        current_row_offset += kept_rows
        # Keep a single page break after PDF Page 1 so front page = Page 1, back page = all remaining steps (1 sheet duplex)
        if p_idx == 0 and len(page_layouts) > 1 and current_row_offset > 0:
            page_break_rows.append(current_row_offset)

    return {
        "num_rows": current_row_offset,
        "num_cols": num_cols,
        "col_widths_pt": col_widths_pt,
        "row_heights_pt": row_heights_pt,
        "cells": excel_cells,
        "images": excel_images,
        "preview_rows": preview_matrix,
        "page_break_rows": page_break_rows,
        "warnings": warnings,
    }
