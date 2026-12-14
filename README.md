# Multi-Centre Hotel: Five-Year Integrated Financial Model

Five-year, four-property hotel portfolio model (FY28-FY32) with property operating drivers, three statements, working capital, capex, debt schedules, scenarios and DCF valuation.

- **V2 calculation validation:** passed using LibreOffice recalculation and independent scenario reconciliations.
- **Decision-use gate:** NOT READY. All operating, financing and valuation assumptions remain illustrative / synthetic until replaced with evidence-backed actual data and independently reviewed.

## Repository contents

| Path | Purpose |
|---|---|
| `Hotel_Integrated_Model.xlsx` | Preserved original workbook |
| `model/Hotel_Integrated_Model_Decision_Ready_v2.xlsx` | Enhanced, recalculated V2 release candidate |
| `assumptions.json` | Illustrative central assumptions, INR lakh unless stated |
| `src/build_decision_ready.py` | Rebuilds V2 from the preserved original |
| `src/audit_workbook.py` | Structural and formula audit |
| `src/validate_financial_model.py` | Scenario recalculation and independent financial reconciliations |
| `tests/test_assumptions.py` | Assumption-shape and guardrail tests |
| `docs/METHODOLOGY.md` | Methodology, V2 improvements, validation results and decision-use limitations |
| `.github/workflows/model-validation.yml` | Automated validation and workbook publication |

## V2 improvements

- TLA and TLB interest calculated on average opening / closing balances, assuming even timing through the year.
- RCF interest transparently remains on opening balance to avoid a circular cash-sweep calculation. Actual draw dates and daily balances are required for lender-grade RCF interest.
- Terminal value discounted at FY32 year-end (five full years); mid-year convention applies only to forecast FCFF.
- WACC / terminal-growth sensitivity formulas use the corrected year-end terminal discounting.
- Separate display of integrity checks, covenant warnings and decision-use readiness.
- A ten-item evidence register on the `Readiness` worksheet. The decision-use gate remains closed until all items are evidenced and marked Verified.

## Recalculated V2 scenario outputs

INR crore except ratios. Outputs are based on illustrative assumptions, not actual hotel results.

| Scenario | FY32 Revenue | FY32 EBITDA | Enterprise value | Equity value | Minimum DSCR | Peak revolver |
|---|---:|---:|---:|---:|---:|---:|
| Base | 189.82 | 63.77 | 375.07 | 303.07 | 1.67x | 0.00 |
| Upside | 207.06 | 76.45 | 459.09 | 387.09 | 1.86x | 0.00 |
| Downside | 155.93 | 37.93 | 201.54 | 129.54 | 1.18x | 5.78 |

Base and Upside pass the 1.25x DSCR covenant in all forecast years. Downside breaches it in FY29-FY32. This is a credit / operating warning, not a model-integrity failure. Base terminal value is approximately 74.3% of enterprise value, so the DCF is sensitive to WACC and terminal growth.

## Validation

The automated suite recalculates Base, Upside and Downside using LibreOffice Calc and independently checks:
- all formula results and spreadsheet error cells;
- room-night capacity, occupancy, ADR, RevPAR and revenue aggregation;
- EBITDA, EBIT, PBT and PAT;
- working capital, capex and PP&E;
- debt roll-forwards and interest expense;
- cash flow and balance-sheet reconciliation;
- DSCR, WACC, terminal value discounting and valuation bridge;
- scenario ordering, covenant flags and the closed evidence gate.

## What is still required before decision use

This repository does not yet contain audited opening balances, actual monthly property operating data, approved budgets, executed lender terms, tax-adviser confirmation or market-supported valuation evidence. These cannot be responsibly inferred from a synthetic workbook.

Complete the `Readiness` evidence register, replace synthetic assumptions with approved source data, resolve the Downside covenant breach, and obtain finance leadership / independent review before using outputs for investment, lending, acquisition or board decisions.

## Reproduce locally

Requires Python 3.10+ and LibreOffice Calc.

    python -m pip install -r requirements.txt
    python -m pytest -q
    python src/build_decision_ready.py
    python src/audit_workbook.py
    python src/validate_financial_model.py
