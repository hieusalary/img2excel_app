"""Build formatted Excel (.xlsx) workbooks with real formulas from extracted data."""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Literal, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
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
_PERCENT_TEXT_RE = re.compile(r"^\s*-?\d+(?:[.,]\d+)?\s*%\s*$")


def _parse_number(raw: str) -> int | float | None:
    text = raw.strip().replace(" ", "")
    if not text:
        return None
    # Handle percentage string like "10%" or "8,5%"
    if text.endswith("%"):
        try:
            return float(text[:-1].replace(",", ".")) / 100.0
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


def _infer_column_formats(rows: list[RowData]) -> dict[int, str]:
    """Infer default Excel number formats from header labels for blank/editable input cells."""
    col_formats: dict[int, str] = {}
    for row in rows:
        if not any(c.type == "header" for c in row.cells):
            continue
        for c_idx, cell in enumerate(row.cells, start=1):
            label = (cell.value or "").strip().lower()
            if not label:
                continue
            if "%" in label or any(k in label for k in ("thuế suất", "tỷ lệ", "chiết khấu")):
                col_formats[c_idx] = "0%"
            elif any(k in label for k in ("số lượng", "đơn giá", "tiền", "thuế", "giá", "phụ phí", "cộng", "tổng")):
                col_formats[c_idx] = "#,##0"
        break
    return col_formats


def _attach_excel_table(ws, sheet_data: SheetData, table_index: int) -> None:
    """Wrap contiguous header + data rows as an official Excel Table for auto-expanding formulas."""
    header_row_idx: int | None = None
    for r_idx, row in enumerate(sheet_data.rows, start=1):
        if any(c.type == "header" for c in row.cells):
            header_row_idx = r_idx
            break

    if header_row_idx is None:
        return

    header_row = sheet_data.rows[header_row_idx - 1]
    max_col = len(header_row.cells)
    if max_col == 0:
        return

    # Require non-empty header names across 1..max_col so Excel never complains about blank table headers
    seen_lower: set[str] = set()
    table_names: list[str] = []
    for c_idx, cell_data in enumerate(header_row.cells, start=1):
        base_name = (cell_data.value or "").strip()
        if not base_name:
            return
        candidate = base_name
        suffix = 2
        while candidate.lower() in seen_lower:
            candidate = f"{base_name} ({suffix})"
            suffix += 1
        seen_lower.add(candidate.lower())
        if candidate != cell_data.value:
            ws.cell(row=header_row_idx, column=c_idx).value = candidate
        table_names.append(candidate)

    # Find contiguous data rows immediately below header_row_idx (stop before total/summary rows)
    data_end_idx = header_row_idx
    for r_idx in range(header_row_idx + 1, len(sheet_data.rows) + 1):
        row = sheet_data.rows[r_idx - 1]
        is_summary = any(c.type in ("total_label", "header") for c in row.cells)
        is_empty = all(not (c.value or "").strip() for c in row.cells)
        if is_summary or is_empty:
            break
        data_end_idx = r_idx

    if data_end_idx <= header_row_idx:
        return

    ref = f"A{header_row_idx}:{get_column_letter(max_col)}{data_end_idx}"
    tbl = Table(displayName=f"BangDuLieu_{table_index}", ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)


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
        inferred_formats = _infer_column_formats(sheet_data.rows)
        row_texts_for_height: dict[int, list[tuple[int, str]]] = {}

        for r_idx, row in enumerate(sheet_data.rows, start=1):
            row_has_total = any(c.type == "total_label" for c in row.cells)
            is_header_row = any(c.type == "header" for c in row.cells)

            for c_idx, cell_data in enumerate(row.cells, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                ctype = cell_data.type
                raw_val = cell_data.value or ""

                # Auto-upgrade percentage strings mistakenly tagged as text
                if ctype == "text" and _PERCENT_TEXT_RE.match(raw_val):
                    ctype = "number"

                if ctype == "formula":
                    cell.value = _normalize_formula(raw_val)
                    cell.font = _TOTAL_FONT if row_has_total else _BODY_FONT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = cell_data.number_format or inferred_formats.get(c_idx, "#,##0")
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
                    display_len = len(raw_val) + 4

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
                    if not raw_val.strip() and not is_header_row and c_idx in inferred_formats:
                        cell.number_format = inferred_formats[c_idx]
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.border = _TOTAL_BORDER if row_has_total else _CELL_BORDER
                    if row_has_total:
                        cell.fill = _TOTAL_FILL
                    display_len = len(raw_val) + 2
                    if raw_val:
                        row_texts_for_height.setdefault(r_idx, []).append((c_idx, raw_val))

                prev = col_max_widths.get(c_idx, 10)
                col_max_widths[c_idx] = min(50, max(prev, display_len))

            if is_header_row:
                ws.row_dimensions[r_idx].height = 26

        for c_idx, width in col_max_widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = width + 4

        # Adjust height for wrapped multi-line text rows so content is never clipped
        for r_idx, items in row_texts_for_height.items():
            max_lines = 1
            for c_idx, text in items:
                col_w = col_max_widths.get(c_idx, 14) + 2
                lines = sum(max(1, math.ceil(len(part) / max(1, col_w))) for part in text.splitlines())
                max_lines = max(max_lines, lines)
            if max_lines > 1:
                ws.row_dimensions[r_idx].height = max(22, max_lines * 16 + 6)

        _attach_excel_table(ws, sheet_data, table_index=idx + 1)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
