"""Build formatted Excel (.xlsx) workbooks with real formulas from extracted data."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Literal, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field


class CellData(BaseModel):
    """Represents a single cell in an extracted table."""

    type: Literal["header", "text", "number", "formula", "total_label"] = "text"
    value: str = ""
    number_format: Optional[str] = None


class RowData(BaseModel):
    """Represents one row of cells."""

    cells: list[CellData] = Field(default_factory=list)


class SheetData(BaseModel):
    """Represents one Excel worksheet."""

    name: str = "Sheet1"
    rows: list[RowData] = Field(default_factory=list)


class WorkbookData(BaseModel):
    """Represents the complete extracted workbook."""

    sheets: list[SheetData] = Field(default_factory=list)


_INVALID_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")
_THIN_SIDE = Side(style="thin", color="D0D7DE")
_DOUBLE_SIDE = Side(style="double", color="8C959F")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_TOTAL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_DOUBLE_SIDE)

_HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
_TOTAL_FILL = PatternFill(start_color="F2F4F8", end_color="F2F4F8", fill_type="solid")

_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_BODY_FONT = Font(name="Calibri", size=11, bold=False, color="1F2328")
_TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color="1F2328")


def _sanitize_sheet_name(name: str, existing: set[str]) -> str:
    cleaned = _INVALID_SHEET_CHARS.sub("_", (name or "Sheet1").strip())[:31]
    if not cleaned:
        cleaned = "Sheet1"
    candidate = cleaned
    counter = 2
    while candidate in existing:
        suffix = f"_{counter}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate)
    return candidate


_THOUSANDS_DOT_RE = re.compile(r"^-?\d{1,3}(\.\d{3})+$")


def _parse_number(raw: str) -> int | float | None:
    text = raw.strip().replace(" ", "")
    if not text:
        return None
    # Handle percentage string like "10%"
    if text.endswith("%"):
        try:
            return float(text[:-1].replace(",", "")) / 100.0
        except ValueError:
            return None
    # Vietnamese thousands separator with dots: e.g. "100.000.000", "-800.000"
    if "," not in text and _THOUSANDS_DOT_RE.match(text):
        try:
            return int(text.replace(".", ""))
        except ValueError:
            return None
    # Multiple dots without commas is always thousands separators
    if "," not in text and text.count(".") >= 2:
        try:
            return int(text.replace(".", ""))
        except ValueError:
            return None
    # Remove comma thousands separators if standard format
    normalized = text.replace(",", "")
    try:
        if "." in normalized:
            val = float(normalized)
            return int(val) if val.is_integer() and "." not in text else val
        return int(normalized)
    except ValueError:
        return None


def _normalize_formula(raw: str) -> str:
    formula = raw.strip()
    if not formula.startswith("="):
        formula = "=" + formula
    return formula


def build_excel(workbook_data: WorkbookData, output_path: str | Path) -> Path:
    """Write WorkbookData into a styled .xlsx file with real Excel formulas."""
    wb = Workbook()
    # Remove default sheet once we add ours
    default_ws = wb.active

    sheets = workbook_data.sheets or [SheetData(name="Sheet1", rows=[])]
    used_names: set[str] = set()

    for idx, sheet_data in enumerate(sheets):
        sheet_name = _sanitize_sheet_name(sheet_data.name, used_names)
        ws = default_ws if idx == 0 else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name

        col_max_widths: dict[int, int] = {}

        for r_idx, row in enumerate(sheet_data.rows, start=1):
            row_has_total = any(c.type == "total_label" for c in row.cells)

            for c_idx, cell_data in enumerate(row.cells, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                ctype = cell_data.type
                raw_val = cell_data.value or ""

                if ctype == "formula":
                    cell.value = _normalize_formula(raw_val)
                    cell.font = _TOTAL_FONT if row_has_total else _BODY_FONT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = cell_data.number_format or "#,##0"
                    cell.border = _TOTAL_BORDER if row_has_total else _CELL_BORDER
                    if row_has_total:
                        cell.fill = _TOTAL_FILL
                    display_len = max(len(raw_val), 12)

                elif ctype == "number":
                    parsed = _parse_number(raw_val)
                    cell.value = parsed if parsed is not None else raw_val
                    cell.font = _TOTAL_FONT if row_has_total else _BODY_FONT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if parsed is not None:
                        if cell_data.number_format:
                            cell.number_format = cell_data.number_format
                        elif raw_val.strip().endswith("%"):
                            cell.number_format = "0%"
                        elif isinstance(parsed, float):
                            cell.number_format = "#,##0.##"
                        else:
                            cell.number_format = "#,##0"
                    cell.border = _TOTAL_BORDER if row_has_total else _CELL_BORDER
                    if row_has_total:
                        cell.fill = _TOTAL_FILL
                    if parsed is not None:
                        if isinstance(parsed, (int, float)):
                            display_len = len(f"{parsed:,}") + 3
                        else:
                            display_len = len(raw_val) + 3
                    else:
                        display_len = len(raw_val) + 3

                elif ctype == "header":
                    cell.value = raw_val
                    cell.font = _HEADER_FONT
                    cell.fill = _HEADER_FILL
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cell.border = _CELL_BORDER
                    display_len = len(raw_val) + 3

                elif ctype == "total_label":
                    cell.value = raw_val
                    cell.font = _TOTAL_FONT
                    cell.fill = _TOTAL_FILL
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    cell.border = _TOTAL_BORDER
                    display_len = len(raw_val) + 2

                else:  # text
                    cell.value = raw_val
                    cell.font = _TOTAL_FONT if row_has_total else _BODY_FONT
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    cell.border = _TOTAL_BORDER if row_has_total else _CELL_BORDER
                    if row_has_total:
                        cell.fill = _TOTAL_FILL
                    display_len = len(raw_val) + 2

                prev = col_max_widths.get(c_idx, 10)
                col_max_widths[c_idx] = min(45, max(prev, display_len))

            if any(c.type == "header" for c in row.cells):
                ws.row_dimensions[r_idx].height = 24

        for c_idx, width in col_max_widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = width + 4

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
