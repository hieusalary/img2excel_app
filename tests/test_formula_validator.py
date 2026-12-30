"""Unit tests for formula_validator module (hardcoded rate replacement & % normalization)."""

from src.excel_builder import CellData, RowData, SheetData, WorkbookData
from src.formula_validator import normalize_and_validate_workbook


def test_replaces_hardcoded_rate_with_cell_reference() -> None:
    wb = WorkbookData(
        sheets=[
            SheetData(
                name="Sheet1",
                rows=[
                    RowData(
                        cells=[
                            CellData(type="header", value="Tiền chưa thuế"),
                            CellData(type="header", value="Thuế suất"),
                            CellData(type="header", value="Tiền thuế"),
                            CellData(type="header", value="Thành tiền"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="number", value="24000"),
                            CellData(type="text", value="8%"),  # mistakenly tagged text
                            CellData(type="formula", value="=A2*0.08"),  # hardcoded 0.08!
                            CellData(type="formula", value="=A2+C2"),
                        ]
                    ),
                    RowData(
                        cells=[
                            CellData(type="number", value="12000"),
                            CellData(type="number", value="10%"),
                            CellData(type="formula", value="=A3*10%"),  # hardcoded 10%!
                            CellData(type="formula", value="=A3+C3"),
                        ]
                    ),
                ],
            )
        ]
    )

    fixed = normalize_and_validate_workbook(wb)
    row2 = fixed.sheets[0].rows[1].cells
    row3 = fixed.sheets[0].rows[2].cells

    assert row2[1].type == "number"
    assert row2[2].value == "=A2*B2"
    assert row3[2].value == "=A3*B3"


def test_pads_uneven_rows_uniformly() -> None:
    wb = WorkbookData(
        sheets=[
            SheetData(
                name="Sheet1",
                rows=[
                    RowData(cells=[CellData(type="header", value="A"), CellData(type="header", value="B")]),
                    RowData(cells=[CellData(type="text", value="x")]),
                ],
            )
        ]
    )
    fixed = normalize_and_validate_workbook(wb)
    assert len(fixed.sheets[0].rows[1].cells) == 2
    assert fixed.sheets[0].rows[1].cells[1].value == ""
