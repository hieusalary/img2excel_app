"""Unit tests for excel_builder module (TC-U03, TC-U04)."""

from pathlib import Path

from openpyxl import load_workbook

from src.excel_builder import CellData, RowData, SheetData, WorkbookData, build_excel


def test_build_excel_preserves_formulas_and_numbers(tmp_path: Path) -> None:
    wb_data = WorkbookData(
        sheets=[
            SheetData(
                name="Hoa_Don",
                rows=[
                    RowData(
                        cells=[
                            CellData(type="header", value="Sản phẩm"),
                            CellData(type="header", value="SL"),
                            CellData(type="header", value="Đơn giá"),
                            CellData(type="header", value="Thành tiền"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="text", value="Bút bi"),
                            CellData(type="number", value="10"),
                            CellData(type="number", value="5000"),
                            CellData(type="formula", value="=B2*C2"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="text", value="Vở 200 trang"),
                            CellData(type="number", value="5"),
                            CellData(type="number", value="12000"),
                            CellData(type="formula", value="=B3*C3"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="total_label", value="Tổng cộng"),
                            CellData(type="text", value=""),
                            CellData(type="text", value=""),
                            CellData(type="formula", value="=SUM(D2:D3)"),
                        ]
                    ),
                ],
            )
        ]
    )

    out_path = tmp_path / "out.xlsx"
    result = build_excel(wb_data, out_path)
    assert result.exists()

    wb = load_workbook(result, data_only=False)
    ws = wb["Hoa_Don"]
    assert ws["B2"].value == 10
    assert ws["C2"].value == 5000
    assert ws["D2"].value == "=B2*C2"
    assert ws["D3"].value == "=B3*C3"
    assert ws["D4"].value == "=SUM(D2:D3)"
    assert ws["A4"].font.bold is True


def test_build_excel_normalizes_missing_equals_and_invalid_sheet_name(tmp_path: Path) -> None:
    wb_data = WorkbookData(
        sheets=[
            SheetData(
                name="Báo/Cáo:2026*?[Test]",
                rows=[
                    RowData(
                        cells=[
                            CellData(type="number", value="10%"),
                            CellData(type="formula", value="SUM(A1:A1)"),
                        ]
                    )
                ],
            )
        ]
    )
    out_path = tmp_path / "normalized.xlsx"
    build_excel(wb_data, out_path)

    wb = load_workbook(out_path, data_only=False)
    ws = wb.active
    assert ws["A1"].value == 0.1
    assert ws["B1"].value == "=SUM(A1:A1)"


def test_build_excel_parses_vietnamese_dot_thousands(tmp_path: Path) -> None:
    wb_data = WorkbookData(
        sheets=[
            SheetData(
                name="VN_Numbers",
                rows=[
                    RowData(
                        cells=[
                            CellData(type="number", value="100.000.000"),
                            CellData(type="number", value="-10.000.000"),
                            CellData(type="number", value="-800.000"),
                            CellData(type="formula", value="=SUM(A1:C1)"),
                        ]
                    )
                ],
            )
        ]
    )
    out_path = tmp_path / "vn.xlsx"
    build_excel(wb_data, out_path)

    wb = load_workbook(out_path, data_only=False)
    ws = wb["VN_Numbers"]
    assert ws["A1"].value == 100000000
    assert ws["B1"].value == -10000000
    assert ws["C1"].value == -800000
    assert ws["D1"].value == "=SUM(A1:C1)"


def test_build_excel_creates_table_and_formats_empty_percent_column(tmp_path: Path) -> None:
    wb_data = WorkbookData(
        sheets=[
            SheetData(
                name="BanHang",
                rows=[
                    RowData(
                        cells=[
                            CellData(type="header", value="Tên hàng"),
                            CellData(type="header", value="SL"),
                            CellData(type="header", value="Đơn giá"),
                            CellData(type="header", value="Chiết khấu (%)"),
                            CellData(type="header", value="Tiền chưa thuế"),
                            CellData(type="header", value="Thuế suất"),
                            CellData(type="header", value="Tiền thuế"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="text", value="Giấy A4 Double A 80gsm định lượng cao siêu trắng mịn dài dòng"),
                            CellData(type="number", value="2"),
                            CellData(type="number", value="12000"),
                            CellData(type="text", value=""),
                            CellData(type="formula", value="=B2*C2*(1-D2)"),
                            CellData(type="text", value="8%"),
                            CellData(type="formula", value="=E2*F2"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="total_label", value="Tổng cộng"),
                            CellData(type="text", value=""),
                            CellData(type="text", value=""),
                            CellData(type="text", value=""),
                            CellData(type="formula", value="=SUM(E2:E2)"),
                            CellData(type="text", value=""),
                            CellData(type="formula", value="=SUM(G2:G2)"),
                        ]
                    ),
                ],
            )
        ]
    )
    out_path = tmp_path / "extensible.xlsx"
    build_excel(wb_data, out_path)

    wb = load_workbook(out_path, data_only=False)
    ws = wb["BanHang"]
    # Percentage stored as real float 0.08, not text
    assert ws["F2"].value == 0.08
    assert ws["F2"].number_format == "0%"
    # Blank Chiết khấu (%) cell gets 0% format ready for user input
    assert ws["D2"].number_format == "0%"
    # Excel Table covers header + data rows only (A1:G2), excluding Tổng cộng row 3
    assert len(ws.tables) == 1
    tbl = next(iter(ws.tables.values()))
    assert tbl.ref == "A1:G2"
    # Wrapped long text adjusts row height
    assert (ws.row_dimensions[2].height or 0) >= 22
