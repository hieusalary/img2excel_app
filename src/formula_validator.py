"""Post-extraction normalization and deterministic formula validation."""

from __future__ import annotations

import re

from openpyxl.utils import get_column_letter

from src.excel_builder import CellData, RowData, SheetData, WorkbookData

_PERCENT_TEXT_RE = re.compile(r"^\s*-?\d+(?:[.,]\d+)?\s*%\s*$")
_HARDCODED_RATE_RE = re.compile(r"(?<![A-Z0-9_$])(0\.\d+|\d+(?:\.\d+)?%)(?![A-Z0-9_])")


def _parse_rate_value(raw: str) -> float | None:
    text = raw.strip().replace(" ", "")
    if not text:
        return None
    if text.endswith("%"):
        try:
            return float(text[:-1].replace(",", ".")) / 100.0
        except ValueError:
            return None
    try:
        val = float(text.replace(",", ""))
        return val
    except ValueError:
        return None


def _normalize_row_lengths(sheet: SheetData) -> SheetData:
    if not sheet.rows:
        return sheet
    max_cols = max(len(r.cells) for r in sheet.rows)
    if max_cols == 0:
        return sheet
    padded_rows: list[RowData] = []
    for row in sheet.rows:
        if len(row.cells) < max_cols:
            extra = [CellData(type="text", value="") for _ in range(max_cols - len(row.cells))]
            padded_rows.append(RowData(cells=[*row.cells, *extra]))
        else:
            padded_rows.append(row)
    return SheetData(name=sheet.name, rows=padded_rows)


def _fix_percent_text_cells(sheet: SheetData) -> None:
    for row in sheet.rows:
        for cell in row.cells:
            if cell.type == "text" and _PERCENT_TEXT_RE.match(cell.value or ""):
                cell.type = "number"
                cell.value = cell.value.strip().replace(",", ".")
                if not cell.number_format:
                    cell.number_format = "0%"


def _replace_hardcoded_rates_in_row(row: RowData, row_idx: int) -> None:
    """Replace hardcoded rates like '*0.08' or '*8%' with cell references in the same row."""
    rate_cells: dict[float, str] = {}
    for c_idx, cell in enumerate(row.cells, start=1):
        if cell.type != "number":
            continue
        raw = (cell.value or "").strip()
        is_percent = raw.endswith("%") or (cell.number_format or "").endswith("%")
        val = _parse_rate_value(raw)
        if val is None or val <= 0 or val >= 1:
            continue
        # Prefer explicit percentage / decimal rate cells
        if is_percent or (0 < val < 1):
            coord = f"{get_column_letter(c_idx)}{row_idx}"
            rate_cells.setdefault(round(val, 6), coord)

    if not rate_cells:
        return

    for c_idx, cell in enumerate(row.cells, start=1):
        if cell.type != "formula" or not cell.value:
            continue
        own_coord = f"{get_column_letter(c_idx)}{row_idx}"
        formula = cell.value.strip()
        if not formula.startswith("="):
            formula = "=" + formula

        def _sub(match: re.Match[str]) -> str:
            token = match.group(1)
            parsed = _parse_rate_value(token)
            if parsed is None:
                return token
            coord = rate_cells.get(round(parsed, 6))
            if coord and coord != own_coord:
                return coord
            return token

        cell.value = _HARDCODED_RATE_RE.sub(_sub, formula)


def normalize_and_validate_workbook(wb_data: WorkbookData) -> WorkbookData:
    """Normalize cell types, pad columns, and replace hardcoded rate literals with cell references."""
    normalized_sheets: list[SheetData] = []
    for sheet in wb_data.sheets:
        padded = _normalize_row_lengths(sheet)
        _fix_percent_text_cells(padded)
        for r_idx, row in enumerate(padded.rows, start=1):
            _replace_hardcoded_rates_in_row(row, r_idx)
        normalized_sheets.append(padded)
    return WorkbookData(sheets=normalized_sheets)
