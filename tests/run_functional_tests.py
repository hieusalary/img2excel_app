"""End-to-end functional test against the real Gemini API using generated samples."""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.ai_extractor import extract_workbook
from src.config import get_api_key
from src.excel_builder import build_excel
from src.input_loader import load_file
from tests.generate_samples import generate_all


def _inspect_formulas(xlsx_path: Path) -> list[tuple[str, str, str]]:
    wb = load_workbook(xlsx_path, data_only=False)
    found: list[tuple[str, str, str]] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    found.append((ws.title, cell.coordinate, cell.value))
    return found


def main() -> int:
    api_key = get_api_key()
    if not api_key:
        print("ERROR: No API key found in config.")
        return 1

    base_dir = Path(__file__).resolve().parent
    samples = generate_all(base_dir / "samples")
    outputs_dir = base_dir / "outputs"
    outputs_dir.mkdir(parents=True, exist_ok=True)

    all_passed = True
    for name, sample_path in samples.items():
        print(f"\n=== Testing {name} ({sample_path.name}) ===")
        pages = load_file(sample_path)
        wb_data = extract_workbook(pages, api_key=api_key, merge_pages=False)
        out_xlsx = outputs_dir / f"{name}.xlsx"
        build_excel(wb_data, out_xlsx)

        formulas = _inspect_formulas(out_xlsx)
        print(f"Output: {out_xlsx}")
        print(f"Formulas found ({len(formulas)}):")
        for sheet_name, coord, formula in formulas:
            print(f"  [{sheet_name}] {coord} -> {formula}")

        if not formulas:
            print(f"FAIL: No Excel formulas generated for {name}!")
            all_passed = False

        if name == "tax_percent_table":
            # Verify NO hardcoded 0.08 / 0.1 in formulas and percentage cells are numeric
            for _s, coord, formula in formulas:
                if "0.08" in formula or "0.1" in formula or "8%" in formula or "10%" in formula:
                    print(f"FAIL: Hardcoded tax rate found in {coord}: {formula}")
                    all_passed = False
            wb = load_workbook(out_xlsx, data_only=False)
            ws = wb.active
            has_numeric_pct = any(
                isinstance(cell.value, float) and cell.value in (0.08, 0.1)
                for row in ws.iter_rows()
                for cell in row
            )
            if not has_numeric_pct:
                print("FAIL: Expected numeric percentage values (0.08 / 0.1), found none!")
                all_passed = False
            has_discount_ref = any("F" in formula for _s, _c, formula in formulas)
            if not has_discount_ref:
                print("FAIL: Expected row formula to include optional blank Chiết khấu (%) column F!")
                all_passed = False

    return 0 if all_passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
