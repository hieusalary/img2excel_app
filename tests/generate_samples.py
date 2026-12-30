"""Generate realistic Vietnamese table images and PDF samples for functional testing."""

from __future__ import annotations

from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw, ImageFont


def _get_font(size: int = 18, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\tahomabd.ttf" if bold else r"C:\Windows\Fonts\tahoma.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def _draw_table_image(
    out_path: Path,
    title: str,
    rows: list[list[str]],
    col_widths: list[int],
    rotate_deg: float = 0.0,
) -> Path:
    row_h = 42
    pad_x = 30
    pad_y = 30
    table_w = sum(col_widths)
    img_w = table_w + pad_x * 2
    img_h = len(rows) * row_h + pad_y * 2 + 50

    img = Image.new("RGB", (img_w, img_h), "white")
    draw = ImageDraw.Draw(img)

    title_font = _get_font(22, bold=True)
    header_font = _get_font(17, bold=True)
    body_font = _get_font(16, bold=False)

    draw.text((pad_x, pad_y), title, fill="#111111", font=title_font)

    y = pad_y + 45
    for r_idx, row in enumerate(rows):
        x = pad_x
        is_header = r_idx == 0
        is_total = any(k in row[0].lower() for k in ("tổng", "tạm tính", "chiết khấu", "vat"))
        bg = "#1F4E79" if is_header else ("#F2F4F8" if is_total else "#FFFFFF")
        fg = "#FFFFFF" if is_header else "#111111"
        font = header_font if (is_header or is_total) else body_font

        for c_idx, cell_text in enumerate(row):
            w = col_widths[c_idx]
            draw.rectangle([x, y, x + w, y + row_h], fill=bg, outline="#888888", width=1)
            draw.text((x + 10, y + 11), cell_text, fill=fg, font=font)
            x += w
        y += row_h

    if rotate_deg != 0.0:
        img = img.rotate(rotate_deg, expand=True, fillcolor="white")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(out_path)
    return out_path


def generate_all(samples_dir: Path) -> dict[str, Path]:
    samples_dir.mkdir(parents=True, exist_ok=True)

    # TC-F01: Basic invoice (slightly tilted to also cover TC-F04)
    invoice_path = _draw_table_image(
        samples_dir / "invoice_basic.png",
        title="HÓA ĐƠN BÁN HÀNG",
        col_widths=[60, 260, 80, 130, 150],
        rows=[
            ["STT", "Tên hàng hóa", "SL", "Đơn giá", "Thành tiền"],
            ["1", "Bút bi Thiên Long", "20", "5,000", "100,000"],
            ["2", "Vở 200 trang", "15", "12,000", "180,000"],
            ["3", "Giấy A4 Double A", "4", "85,000", "340,000"],
            ["Tổng cộng", "", "", "", "620,000"],
        ],
        rotate_deg=1.5,
    )

    # TC-F02: Quote with discount and VAT
    quote_path = _draw_table_image(
        samples_dir / "quote_vat.png",
        title="BẢNG BÁO GIÁ THIẾT BỊ",
        col_widths=[260, 80, 140, 160],
        rows=[
            ["Hạng mục", "SL", "Đơn giá", "Thành tiền"],
            ["Màn hình Dell 24 inch", "2", "3,500,000", "7,000,000"],
            ["Bàn phím cơ", "2", "1,200,000", "2,400,000"],
            ["Tạm tính", "", "", "9,400,000"],
            ["Chiết khấu (5%)", "", "", "470,000"],
            ["Thuế VAT (10%)", "", "", "893,000"],
            ["Tổng thanh toán", "", "", "9,823,000"],
        ],
    )

    # TC-F03: 2D revenue table (row totals + column totals)
    rev_path = _draw_table_image(
        samples_dir / "revenue_2d.png",
        title="DOANH THU THEO QUÝ (TRIỆU ĐỒNG)",
        col_widths=[180, 100, 100, 100, 100, 130],
        rows=[
            ["Nhân viên", "Quý 1", "Quý 2", "Quý 3", "Quý 4", "Tổng năm"],
            ["Nguyễn Văn An", "120", "150", "140", "190", "600"],
            ["Trần Thị Bình", "100", "110", "130", "160", "500"],
            ["Lê Hoàng Cường", "90", "95", "105", "110", "400"],
            ["Tổng cộng", "310", "355", "375", "460", "1500"],
        ],
    )

    # TC-F06: Tax percentage + blank discount column table (matches user's real screenshot)
    tax_pct_path = _draw_table_image(
        samples_dir / "tax_percent_table.png",
        title="BẢNG KÊ CHI TIẾT HÀNG HÓA",
        col_widths=[50, 180, 90, 90, 100, 130, 140, 100, 110, 120],
        rows=[
            ["STT", "Tên hàng", "Đơn vị tính", "Số lượng", "Đơn giá", "Chiết khấu (%)", "Tiền chưa thuế", "Thuế suất", "Tiền thuế", "Thành tiền"],
            ["1", "Băng dính nhỏ", "Cuộn", "2", "12,000", "", "24,000", "8%", "1,920", "25,920"],
            ["2", "Bút bi xanh", "cái", "10", "3,200", "", "32,000", "8%", "2,560", "34,560"],
            ["3", "Ghim bấm", "Hộp", "5", "2,400", "", "12,000", "10%", "1,200", "13,200"],
            ["4", "Giấy in A4", "ram", "3", "58,796", "", "176,388", "8%", "14,111", "190,499"],
        ],
    )

    # TC-F07: Vietnamese dot-thousands negative & large numbers (regression test)
    vn_dots_path = _draw_table_image(
        samples_dir / "vn_dot_thousands.png",
        title="BẢNG ĐỐI CHIẾU CÔNG NỢ",
        col_widths=[160, 160, 160, 180],
        rows=[
            ["Mã chứng từ", "Tiền hàng", "Tiền thuế", "Ghi chú"],
            ["HD001", "100.000.000", "10.000.000", ""],
            ["HD002", "50.000.000", "4.000.000", ""],
            ["HD003", "-10.000.000", "-800.000", "Hóa đơn CKTM"],
            ["Tổng cộng", "140.000.000", "13.200.000", ""],
        ],
    )

    # TC-F05: Multi-page PDF combining 2 tables
    pdf_path = samples_dir / "multi_page.pdf"
    doc = pymupdf.open()
    for img_p in (invoice_path, rev_path):
        with Image.open(img_p) as im:
            w, h = im.size
        page = doc.new_page(width=w, height=h)
        page.insert_image(pymupdf.Rect(0, 0, w, h), filename=str(img_p))
    doc.save(pdf_path)
    doc.close()

    return {
        "invoice_basic": invoice_path,
        "quote_vat": quote_path,
        "revenue_2d": rev_path,
        "tax_percent_table": tax_pct_path,
        "vn_dot_thousands": vn_dots_path,
        "multi_page_pdf": pdf_path,
    }


if __name__ == "__main__":
    out = generate_all(Path(__file__).resolve().parent / "samples")
    for k, v in out.items():
        print(f"Generated {k}: {v}")
