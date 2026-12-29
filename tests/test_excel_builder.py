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
