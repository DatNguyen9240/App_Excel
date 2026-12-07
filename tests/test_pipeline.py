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
from core.layout_extractor import smart_unwrap_text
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


def test_smart_unwrap_production_card_samples() -> None:
    cases = [
        ("8018991CTIA05-0\n3", "8018991CTIA05-03"),
        ("2026-11-1\n4", "2026-11-14"),
        ("進站 Vào trạ\nm", "進站 Vào trạm"),
        ("完工日\nNgày hoà\nn thành", "完工日\nNgày hoàn thành"),
        ("完⼯數\nSố lượng\nhoàn thàn\nh", "完工數\nSố lượng hoàn thành"),
        ("作業員\nnhân vi\nên tác n\nghiệp", "作業員\nnhân viên tác nghiệp"),
        ("移轉員\nNgười c\nhuyển đ\nổi", "移轉員\nNgười chuyển đổi"),
        ("铣床攻牙 PHAY TẠ\nO REN", "铣床攻牙 PHAY TẠO REN"),
        ("油压去披锋1 KHỬ\nBAVIA BẰNG THỦ\nY LỰC1", "油压去披锋1 KHỬ BAVIA BẰNG THỦY LỰC1"),
        ("吹铁屑1 THỔI MẠ\nT SẮT LẦN 1", "吹铁屑1 THỔI MẠT SẮT LẦN 1"),
        ("锁螺栓 BẮT BU LÔ\nNG", "锁螺栓 BẮT BU LÔNG"),
        ("拆螺栓 THÁO BU L\nÔNG", "拆螺栓 THÁO BU LÔNG"),
        ("振动研磨 MÀI RU\nNG", "振动研磨 MÀI RUNG"),
        ("喷丸 BẮN PEENIN\nG", "喷丸 BẮN PEENING"),
        ("清牙 LÀM SẠCH R\nEN", "清牙 LÀM SẠCH REN"),
        ("钻床去披锋1 KHỬ\nBAVIA BẰNG MÁ\nY KHOAN1", "钻床去披锋1 KHỬ BAVIA BẰNG MÁY KHOAN1"),
        ("外圆磨1+平面1 M\nÀI TRÒN NGOÀI\n1+MẶT PHẲNG 1", "外圆磨1+平面1 MÀI TRÒN NGOÀI 1+MẶT PHẲNG 1"),
        ("成品清洗 LÀM SẠ\nCH THÀNH PHẨ\nM", "成品清洗 LÀM SẠCH THÀNH PHẨM"),
        ("工程順序\nThứ tự kỹ\nthuật", "工程順序\nThứ tự kỹ thuật"),
        ("Lỗ lục giác\n六角孔", "Lỗ lục giác\n六角孔"),
        ("長槽孔\nLỗ\nrãnh\ndài", "長槽孔\nLỗ rãnh dài"),
        ("備註/NG數\nGhi chú/\nsố lượng\nNG", "備註/NG數\nGhi chú/ số lượng NG"),
        ("Ø8.5\n内孔\nLỗ\ntrong\nØ8.5", "Ø8.5\n内孔\nLỗ trong Ø8.5"),
        ("Ø2\n内孔\nLỗ\ntrong\nØ2", "Ø2\n内孔\nLỗ trong Ø2"),
        ("泡油\nNgâm\ndầu", "泡油\nNgâm dầu"),
        ("槽寬\nChiều\nrộng\nrãnh", "槽寬\nChiều rộng rãnh"),
        ("進站 Vào trạ\nm", "進站 Vào trạm"),
        ("銑翅膀+槽孔+平面\nPhay cánh + rãnh\n+ mặt phẳng", "銑翅膀+槽孔+平面\nPhay cánh + rãnh + mặt phẳng"),
    ]
    for raw, expected in cases:
        got = smart_unwrap_text(raw)
        assert got == expected, f"Unwrap failed:\n  raw:      {raw!r}\n  expected: {expected!r}\n  got:      {got!r}"
    print("[PASS] test_smart_unwrap_production_card_samples")


def _create_production_card_replica(tmp_dir: Path) -> Path:
    """Create a 2-page production card PDF with centered title, merged header cells, empty right columns on page 2, and a QR image."""
    from PIL import Image, ImageDraw

    pdf_path = tmp_dir / "production_card_33.pdf"
    doc = pymupdf.open()
    font_kwargs = {"fontname": "vi_arial", "fontfile": ARIAL_FONT} if os.path.exists(ARIAL_FONT) else {"fontname": "helv"}

    # Generate a crisp synthetic QR code PNG
    qr_img = Image.new("RGB", (60, 60), "white")
    draw = ImageDraw.Draw(qr_img)
    draw.rectangle([4, 4, 20, 20], fill="black")
    draw.rectangle([8, 8, 16, 16], fill="white")
    draw.rectangle([10, 10, 14, 14], fill="black")
    draw.rectangle([40, 4, 56, 20], fill="black")
    draw.rectangle([4, 40, 20, 56], fill="black")
    for k in range(24, 54, 6):
        draw.rectangle([k, k, k + 4, k + 4], fill="black")
    qr_buf = io.BytesIO()
    qr_img.save(qr_buf, format="PNG")
    qr_bytes = qr_buf.getvalue()

    # Page 1: Centered title + 6-column process table with 2-row merged header + QR image in last column
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((210, 40), "So yeu ly lich san xuat", fontsize=15, **font_kwargs)

    x0, y0 = 35, 70
    col_w = [40, 55, 165, 90, 90, 80]  # 6 columns
    xs = [x0]
    for w in col_w:
        xs.append(xs[-1] + w)

    # Row Ys: 2-row header (y=70..95, 95..120) where col 4 splits into Vao tram / Xuat tram, others merge vertically!
    ys_p1 = [70, 95, 120, 155, 190]
    sh = p1.new_shape()
    # Outer box
    sh.draw_rect(pymupdf.Rect(xs[0], ys_p1[0], xs[-1], ys_p1[-1]))
    # Vertical lines
    for x in xs[1:-1]:
        sh.draw_line((x, ys_p1[0]), (x, ys_p1[-1]))
    # Horizontal line at y=95 ONLY across column 4 (creating vertical merges in cols 0,1,2,3,5!)
    sh.draw_line((xs[4], ys_p1[1]), (xs[5], ys_p1[1]))
    # Full horizontal lines for rows below header
    for y in ys_p1[2:-1]:
        sh.draw_line((xs[0], y), (xs[-1], y))
    sh.finish(color=(0, 0, 0), width=0.8)
    sh.commit()

    # Header text
    p1.insert_textbox(pymupdf.Rect(xs[0] + 3, 75, xs[1] - 3, 118), "STT", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[1] + 3, 75, xs[2] - 3, 118), "Nguon", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[2] + 3, 75, xs[3] - 3, 118), "Ten quy trinh", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[3] + 3, 75, xs[4] - 3, 118), "Ghi chu", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[4] + 3, 74, xs[5] - 3, 94), "Vao tram", fontsize=9, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[4] + 3, 99, xs[5] - 3, 119), "Xuat tram", fontsize=9, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[5] + 3, 75, xs[6] - 3, 118), "Ma QR", fontsize=10, **font_kwargs)

    # Row 1 & Row 2 data + QR code in col 5
    p1.insert_textbox(pymupdf.Rect(xs[0] + 3, 125, xs[1] - 3, 152), "1", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[1] + 3, 125, xs[2] - 3, 152), "Tu lam", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[2] + 3, 125, xs[3] - 3, 152), "CNC1", fontsize=10, **font_kwargs)
    p1.insert_image(pymupdf.Rect(xs[5] + 20, 123, xs[5] + 52, 153), stream=qr_bytes)

    p1.insert_textbox(pymupdf.Rect(xs[0] + 3, 160, xs[1] - 3, 187), "2", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[1] + 3, 160, xs[2] - 3, 187), "Tu lam", fontsize=10, **font_kwargs)
    p1.insert_textbox(pymupdf.Rect(xs[2] + 3, 160, xs[3] - 3, 187), "PHAY TẠ\nO REN", fontsize=10, **font_kwargs)

    # Page 2: Continuation rows 3 & 4 with SAME 6 columns, where cols 3..5 are completely empty!
    p2 = doc.new_page(width=595, height=842)
    ys_p2 = [50, 85, 120]
    sh2 = p2.new_shape()
    sh2.draw_rect(pymupdf.Rect(xs[0], ys_p2[0], xs[-1], ys_p2[-1]))
    for x in xs[1:-1]:
        sh2.draw_line((x, ys_p2[0]), (x, ys_p2[-1]))
    sh2.draw_line((xs[0], ys_p2[1]), (xs[-1], ys_p2[1]))
    sh2.finish(color=(0, 0, 0), width=0.8)
    sh2.commit()

    p2.insert_textbox(pymupdf.Rect(xs[0] + 3, 55, xs[1] - 3, 82), "3", fontsize=10, **font_kwargs)
    p2.insert_textbox(pymupdf.Rect(xs[1] + 3, 55, xs[2] - 3, 82), "Tu lam", fontsize=10, **font_kwargs)
    p2.insert_textbox(pymupdf.Rect(xs[2] + 3, 55, xs[3] - 3, 82), "BẮT BU LÔ\nNG", fontsize=10, **font_kwargs)

    p2.insert_textbox(pymupdf.Rect(xs[0] + 3, 90, xs[1] - 3, 117), "4", fontsize=10, **font_kwargs)
    p2.insert_textbox(pymupdf.Rect(xs[1] + 3, 90, xs[2] - 3, 117), "Tu lam", fontsize=10, **font_kwargs)
    p2.insert_textbox(pymupdf.Rect(xs[2] + 3, 90, xs[3] - 3, 117), "ĐÓNG GÓI", fontsize=10, **font_kwargs)

    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


def test_exact_layout_1to1_production_card(tmp_dir: Path) -> None:
    card_pdf = _create_production_card_replica(tmp_dir)
    res = extract_pdf(str(card_pdf), ExtractionOptions(mode="exact_layout", smart_numbers=True))
    assert "layout" in res
    layout = res["layout"]
    assert layout["num_cols"] == 6, f"Expected 6 columns, got {layout['num_cols']}"
    assert len(layout["images"]) >= 1, "Expected embedded QR image to be extracted"

    # Write Excel in exact_layout mode and inspect every detail
    out_dir = tmp_dir / "out_exact"
    bundle = write_batch_to_excel([res], str(out_dir), output_mode="separate", bundle_name="Card33")
    wb = load_workbook(bundle["primary_download"])
    ws = wb.active

    # 1. Verify merged cells exist (centered title + vertical header merges in cols 0,1,2,3,5)
    assert len(ws.merged_cells.ranges) >= 5, f"Expected >=5 merged ranges, got {len(ws.merged_cells.ranges)}"

    # 2. Verify NO fake "Trang 1 - Bảng" or "Trang 2" divider text exists anywhere!
    all_vals = [
        str(cell.value or "")
        for row in ws.iter_rows()
        for cell in row
        if cell.value is not None
    ]
    assert not any("Trang 1" in v or "Trang 2" in v for v in all_vals), f"Found unwanted divider text: {all_vals}"

    # 3. Verify mid-word broken Vietnamese text was cleanly repaired
    assert any("PHAY TẠO REN" in v for v in all_vals), f"Expected repaired 'PHAY TẠO REN' in {all_vals}"
    assert any("BẮT BU LÔNG" in v for v in all_vals), f"Expected repaired 'BẮT BU LÔNG' in {all_vals}"

    # 4. Verify continuation row '3' does NOT get forced dark-navy header fill!
    for row in ws.iter_rows():
        if row[0].value == 3:
            fill_rgb = row[0].fill.start_color.rgb if row[0].fill and row[0].fill.fill_type else None
            assert fill_rgb != "001E3A5F" and fill_rgb != "FF1E3A5F", "Row 3 should not have forced navy header fill!"

    # 5. Verify embedded QR image was written to worksheet
    assert len(ws._images) >= 1, "Expected QR code image embedded in Excel worksheet"

    # 6. Verify exact_layout also works seamlessly via Vercel stateless endpoints!
    client = TestClient(app)
    r_ext = client.post(
        "/api/extract-stateless",
        files={"file": (card_pdf.name, card_pdf.read_bytes(), "application/pdf")},
        data={"mode": "exact_layout"},
    )
    assert r_ext.status_code == 200, r_ext.text
    ext_json = r_ext.json()
    assert ext_json.get("layout") and len(ext_json["layout"]["images"]) >= 1

    r_exp = client.post(
        "/api/export-stateless",
        json={"results": [ext_json], "output_mode": "separate", "bundle_name": "Card33Cloud"},
    )
    assert r_exp.status_code == 200
    wb_cloud = load_workbook(io.BytesIO(r_exp.content))
    assert len(wb_cloud.active.merged_cells.ranges) >= 5
    assert len(wb_cloud.active._images) >= 1

    print("[PASS] test_exact_layout_1to1_production_card")


def test_card_id_vector_barcode(tmp_dir: Path) -> None:
    """Card ID value drawn as a vector barcode (no text layer) must be captured as an image."""
    pdf_path = tmp_dir / "card_id_barcode.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    font_kwargs = {"fontname": "vi_arial", "fontfile": ARIAL_FONT} if os.path.exists(ARIAL_FONT) else {"fontname": "helv"}
    page.insert_text((40, 60), "Card ID:", fontsize=10, **font_kwargs)
    page.insert_text((300, 60), "滿箱數:" if os.path.exists(ARIAL_FONT) else "Full box:", fontsize=10, **font_kwargs)
    # Vector 1D barcode: 30 thin vertical bars right of "Card ID:"
    sh = page.new_shape()
    x = 100.0
    for k in range(30):
        bw = 1.0 if k % 3 else 2.0
        sh.draw_rect(pymupdf.Rect(x, 45, x + bw, 75))
        x += bw + 1.2
    sh.finish(color=None, fill=(0, 0, 0), width=0)
    sh.commit()
    # A small bordered table below so the layout has a grid
    sh2 = page.new_shape()
    sh2.draw_rect(pymupdf.Rect(40, 100, 400, 130))
    sh2.draw_line((200, 100), (200, 130))
    sh2.finish(color=(0, 0, 0), width=0.8)
    sh2.commit()
    page.insert_text((45, 120), "A", fontsize=10, **font_kwargs)
    page.insert_text((205, 120), "B", fontsize=10, **font_kwargs)
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf(str(pdf_path), ExtractionOptions(mode="exact_layout"))
    imgs = res["layout"]["images"]
    assert len(imgs) == 1, f"Expected 1 barcode image for Card ID, got {len(imgs)}"
    texts = [c["text"] for c in res["layout"]["cells"]]
    assert any("Card ID" in t for t in texts)
    # The barcode must sit on the same Excel row as the 'Card ID:' label
    card_row = next(c["row_start"] for c in res["layout"]["cells"] if "Card ID" in c["text"])
    assert imgs[0]["row_start"] <= card_row <= imgs[0]["row_end"], (imgs[0], card_row)

    bundle = write_batch_to_excel([res], str(tmp_dir / "out_card"), output_mode="separate", bundle_name="CardID")
    ws = load_workbook(bundle["primary_download"]).active
    assert len(ws._images) == 1
    print("[PASS] test_card_id_vector_barcode")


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


def test_docx_to_excel_conversion(tmp_dir: Path) -> None:
    from docx import Document

    docx_path = tmp_dir / "sample_word.docx"
    doc = Document()
    doc.add_paragraph("Sơ yếu lý lịch sản xuất")
    tbl = doc.add_table(rows=3, cols=3)
    tbl.cell(0, 0).merge(tbl.cell(0, 1))
    tbl.cell(0, 0).text = "Tên sản phẩm"
    tbl.cell(0, 2).text = "Số lượng"
    tbl.cell(1, 0).text = "00123"
    tbl.cell(1, 1).text = "Bàn phím cơ"
    tbl.cell(1, 2).text = "1.500"
    tbl.cell(2, 0).text = "00456"
    tbl.cell(2, 1).text = "Chuột"
    tbl.cell(2, 2).text = "250"
    doc.save(str(docx_path))

    client = TestClient(app)
    r_ext = client.post(
        "/api/extract-stateless",
        files={"file": (docx_path.name, docx_path.read_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
        data={"mode": "exact_layout"},
    )
    assert r_ext.status_code == 200, r_ext.text
    payload = r_ext.json()
    assert payload["pdf_type"] == "docx"
    assert payload["total_rows"] >= 4

    r_exp = client.post(
        "/api/export-stateless",
        json={"results": [payload], "output_mode": "separate", "bundle_name": "WordOut"},
    )
    assert r_exp.status_code == 200
    wb = load_workbook(io.BytesIO(r_exp.content))
    ws = wb.active
    assert len(ws.merged_cells.ranges) >= 2
    vals = [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]
    assert any("Sơ yếu lý lịch sản xuất" in v for v in vals)
    assert any("00123" in v for v in vals)
    print("[PASS] test_docx_to_excel_conversion")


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
    test_smart_unwrap_production_card_samples()
    with tempfile.TemporaryDirectory(prefix="pdf_excel_test_") as td:
        tmp_dir = Path(td)
        sample_pdfs = _create_sample_pdfs(tmp_dir)
        test_clipboard_path_helpers(tmp_dir, sample_pdfs)
        test_extraction_and_excel_modes(tmp_dir, sample_pdfs)
        test_exact_layout_1to1_production_card(tmp_dir)
        test_card_id_vector_barcode(tmp_dir)
        test_fastapi_endpoints(tmp_dir, sample_pdfs)
        test_stateless_vercel_endpoints(sample_pdfs)
        test_docx_to_excel_conversion(tmp_dir)
    print("\nALL TESTS PASSED SUCCESSFULLY!")


if __name__ == "__main__":
    main()
