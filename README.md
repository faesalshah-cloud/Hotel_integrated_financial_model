# Multi-Centre Hotel: Five-Year Integrated Financial Model

Driver-based three-statement and DCF model for a four-property hotel portfolio (FY28-FY32), built in Excel with Python validation tooling. **All current operating and financial assumptions are synthetic and illustrative.** This is a model-development project, not a certified investment valuation.

## Repository contents

| Path | Purpose |
|---|---|
| Hotel_Integrated_Model.xlsx | Excel financial model (currently stored at repository root) |
| assumptions.json | Central model inputs, in INR lakh unless stated |
| src/audit_workbook.py | Read-only workbook structure/formula audit |
| tests/test_assumptions.py | Assumption-shape and mathematical guardrail tests |
| docs/METHODOLOGY.md | Scope, assumptions and validation limitations |
| .github/workflows/model-validation.yml | CI checks for pushes and pull requests |
| outputs/ | Generated audit report (created by the audit script) |

## Reproduce locally

Requires Python 3.10+.

    python -m pip install -r requirements.txt
    python -m pytest -q
    python src/audit_workbook.py

The audit report is written to outputs/workbook_audit.json. openpyxl reads formulas but does not calculate them. Open the workbook in Excel or LibreOffice to recalculate formulas before relying on cached values. Keep permanent model input changes in assumptions.json and update the workbook-generation process accordingly.

## Published headline outputs (not yet independently reconciled)

The following figures are transcribed from the initial project documentation and have not yet been independently reproduced:

| Scenario | FY32 Revenue (₹ crore) | FY32 EBITDA (₹ crore) | Enterprise value (₹ crore) | Minimum DSCR | Peak revolver (₹ crore) |
|---|---:|---:|---:|---:|---:|
| Base | 189.8 | 63.8 | 391.8 | 1.67x | 0 |
| Upside | 207.1 | 76.4 | 479.7 | 1.86x | 0 |
| Downside | 155.9 | 37.9 | 210.4 | 1.15x | 6.7 |

The initial documentation states that downside DSCR falls below the 1.25x covenant and that terminal value is a substantial share of base enterprise value. Both claims require independent calculation and reconciliation before use.

## Validation status

The automated suite checks assumption dimensions and selected mathematical guardrails, and inspects workbook structure and cached Excel error cells. It does not yet establish three-statement integrity, formula correctness, debt schedule integrity, or DCF correctness. See docs/METHODOLOGY.md for explicit limitations.

## Important limitations

- Synthetic assumptions are not evidence of achievable hotel performance.
- No market benchmarking, tax/legal diligence, lender confirmation, or property-level operational diligence has been performed.
- Do not use the headline valuation or covenant outputs for investment, lending, acquisition, or board decisions until independent reconciliation is completed.
