"""Read-only structural and formula audit for the hotel model workbook."""
from __future__ import annotations
import json
import sys
from pathlib import Path
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
CANDIDATES = [ROOT / "model" / "Hotel_Integrated_Model_Decision_Ready_v2.xlsx", ROOT / "Hotel_Integrated_Model.xlsx", ROOT / "model" / "Hotel_Integrated_Model.xlsx"]

def main() -> int:
    workbook_path = next((p for p in CANDIDATES if p.is_file()), None)
    if workbook_path is None:
        raise SystemExit("Workbook not found at repository root or model/")
    wb = load_workbook(workbook_path, data_only=False, read_only=False)
    formula_count = 0
    formula_cells = []
    sheets = []
    for ws in wb.worksheets:
        sheet_formulas = 0
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
                    sheet_formulas += 1
                    if len(formula_cells) < 25:
                        formula_cells.append(f"{ws.title}!{cell.coordinate}")
        sheets.append({"name": ws.title, "max_row": ws.max_row, "max_column": ws.max_column,
                       "formula_count": sheet_formulas, "hidden": ws.sheet_state != "visible"})
    cached = load_workbook(workbook_path, data_only=True, read_only=True)
    cached_errors = []
    for ws in cached.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "e":
                    cached_errors.append({"sheet": ws.title, "cell": cell.coordinate, "value": str(cell.value)})
                    if len(cached_errors) >= 100:
                        break
            if len(cached_errors) >= 100:
                break
        if len(cached_errors) >= 100:
            break
    report = {
        "workbook": str(workbook_path.relative_to(ROOT)),
        "file_size_bytes": workbook_path.stat().st_size,
        "sheet_count": len(sheets), "sheets": sheets,
        "formula_count": formula_count, "formula_cell_samples": formula_cells,
        "cached_error_cells": cached_errors,
        "external_link_count": len(getattr(wb, "_external_links", [])),
        "defined_name_count": len(wb.defined_names),
        "calculation_mode": getattr(wb.calculation, "calcMode", None),
        "limitations": [
            "openpyxl does not calculate formulas; cached values may be absent or stale.",
            "Structural checks do not prove balance-sheet balance, cash-flow integrity, debt circularity, or valuation correctness.",
            "Business logic requires dedicated reconciliation tests."
        ]
    }
    out = ROOT / "outputs"
    out.mkdir(exist_ok=True)
    (out / "workbook_audit.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(json.dumps(report, indent=2))
    if formula_count == 0:
        print("WARNING: no Excel formulas found.", file=sys.stderr)
    if cached_errors:
        print(f"WARNING: found {len(cached_errors)} cached Excel error cells.", file=sys.stderr)
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
