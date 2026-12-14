# Multi-Centre Hotel: Five-Year Integrated Financial Model

Driver-based three-statement and DCF model for a four-property hotel portfolio (FY28-FY32), built in Excel with Python validation tooling. **All current operating and financial assumptions are synthetic and illustrative.** The model has passed automated recalculation and reconciliation checks, but it is not a certified investment valuation.

## Repository contents

| Path | Purpose |
|---|---|
| Hotel_Integrated_Model.xlsx | Excel financial model |
| assumptions.json | Central model inputs, in INR lakh unless stated |
| src/audit_workbook.py | Read-only workbook structure/formula audit |
| src/validate_financial_model.py | LibreOffice recalculation and independent financial reconciliations for all scenarios |
| tests/test_assumptions.py | Assumption-shape and mathematical guardrail tests |
| docs/METHODOLOGY.md | Scope, validation results and model limitations |
| .github/workflows/model-validation.yml | CI checks for pushes and pull requests |
| outputs/ | Generated audit and validation reports |

## Reproduce locally

Requires Python 3.10+ and LibreOffice Calc for the full suite.

    python -m pip install -r requirements.txt
    python -m pytest -q
    python src/audit_workbook.py
    python src/validate_financial_model.py

The structural report is written to `outputs/workbook_audit.json`; the scenario report is written to `outputs/model_validation.json`. The full validation script recalculates Base, Upside and Downside copies of the workbook with LibreOffice and independently reconciles key financial schedules.

## Recalculated scenario outputs

Results below are from the current illustrative workbook. Amounts are INR crore unless stated otherwise.

| Scenario | FY32 Revenue | FY32 EBITDA | Enterprise value | Equity value | Minimum DSCR | Peak revolver |
|---|---:|---:|---:|---:|---:|---:|
| Base | 189.82 | 63.77 | 391.84 | 319.84 | 1.67x | 0.00 |
| Upside | 207.06 | 76.45 | 479.69 | 407.69 | 1.86x | 0.00 |
| Downside | 155.93 | 37.93 | 210.45 | 138.45 | 1.15x | 6.69 |

## Validation status

<badge>PASS WITH DOWNSIDE COVENANT WARNING</badge>

- All 1,091 formula cells recalculate in LibreOffice for each scenario, with no missing cached formula values or spreadsheet errors.
- All built-in workbook integrity checks pass in Base, Upside and Downside.
- Independent reconciliations pass for room-night and revenue build, operating profit, working capital, capex and PP&E, debt roll-forwards, cash flow, balance sheet, DSCR, WACC, DCF and valuation bridge.
- Scenario ordering is consistent: Upside exceeds Base, which exceeds Downside for revenue and enterprise value.
- Base and Upside pass the 1.25x DSCR covenant. Downside breaches it in FY29-FY32. The Downside case is therefore not covenant-compliant even though its mathematical integrity checks pass.
- The Base terminal value contributes approximately 75.4% of enterprise value, making valuation sensitive to WACC and terminal growth.

## Important limitations and review points

- Synthetic assumptions are not evidence of achievable hotel performance. No market benchmarking, tax/legal diligence, lender confirmation, or property-level operational diligence has been performed.
- Debt interest is calculated on opening balances. Same-year draws do not incur interest until the following forecast year, which may understate financing costs in drawdown years.
- LibreOffice provides an independent spreadsheet calculation engine, but final production sign-off should also compare key outputs in Microsoft Excel where available.
- Passing integrity tests does not mean every scenario is financeable or covenant-compliant. The Downside DSCR breach must be addressed before using that case for financing decisions.
- Do not use the headline valuation or covenant outputs for investment, lending, acquisition, or board decisions without review of the assumptions, financing terms, tax treatment, and market evidence.

See [docs/METHODOLOGY.md](docs/METHODOLOGY.md) for detailed methodology and validation boundaries.
