# Hotel portfolio model methodology and V2 validation

## Scope and status
This is a five-year, four-property hotel portfolio model (FY28-FY32) with property operating drivers, three financial statements, working capital, capex, debt schedules, scenario analysis and DCF valuation. The original workbook is preserved at the repository root. The enhanced release candidate is `model/Hotel_Integrated_Model_Decision_Ready_v2.xlsx`.

**Calculation status:** the V2 workbook passes LibreOffice recalculation and independent scenario reconciliation.

**Decision-use status:** NOT READY. The operating, financing and valuation inputs are synthetic. The `Readiness` sheet contains a ten-item evidence register and a release gate that remains closed until the evidence is supplied, reviewed and marked Verified. Passing formula and reconciliation checks does not establish that the assumptions are true or that a transaction is financeable.

## Units and periods
- All financial values are INR lakh unless otherwise stated.
- Forecast periods are FY28-FY32, April to March.
- Day counts are 366, 365, 365, 365 and 366.

## V2 model improvements
1. TLA interest is calculated on average opening and closing balances, reflecting scheduled principal repayments assumed evenly through each year.
2. TLB interest is calculated on average opening and closing balances, reflecting scheduled drawdowns and repayments assumed evenly through each year.
3. RCF interest remains on opening balance to avoid circularity between the cash-balancing draw, interest expense and closing cash. This is a simplifying convention; actual draw dates and daily balances are needed for lender-grade interest.
4. DCF terminal value is discounted at the FY32 year-end, five full years from the valuation date. The mid-year convention applies to interim forecast FCFF only.
5. The WACC / terminal-growth sensitivity table uses the same year-end terminal value discounting convention.
6. The workbook separately displays mathematical integrity, covenant compliance and the decision-use evidence gate.
7. A ten-item Readiness register requires evidence for opening balances, hotel operating history, revenue mix, payroll and costs, capex, debt agreements, tax, working capital and market-supported valuation assumptions.

## Scenario results after V2 improvements
All figures below are recalculated from the current illustrative workbook. Currency is INR crore except ratios.

| Scenario | FY32 revenue | FY32 EBITDA | Enterprise value | Equity value | Minimum DSCR | Peak revolver |
|---|---:|---:|---:|---:|---:|---:|
| Base | 189.82 | 63.77 | 375.07 | 303.07 | 1.67x | 0.00 |
| Upside | 207.06 | 76.45 | 459.09 | 387.09 | 1.86x | 0.00 |
| Downside | 155.93 | 37.93 | 201.54 | 129.54 | 1.18x | 5.78 |

- Base and Upside pass the 1.25x DSCR covenant in all forecast years.
- Downside breaches the 1.25x DSCR covenant in FY29-FY32; its minimum DSCR is approximately 1.18x. Peak revolver usage is approximately INR 5.78 crore.
- The Downside covenant breach is a business / financing warning, not a model-integrity failure.
- Base terminal value remains approximately 74.3% of enterprise value. The DCF remains sensitive to WACC and terminal growth.

## Validation performed
The CI workflow:
1. Runs assumption-shape and guardrail tests.
2. Builds the V2 release candidate from the preserved original workbook.
3. Audits workbook structure, formulas, external links and cached spreadsheet errors.
4. Recalculates Base, Upside and Downside using LibreOffice Calc.
5. Checks that all formula cells have calculated cached results and no spreadsheet errors.
6. Independently reconciles room-night capacity, occupancy, ADR, RevPAR, property revenue aggregation, EBITDA, EBIT, PBT, PAT, working capital, capex, PP&E, debt roll-forwards, interest expense, cash flow, balance sheet, DSCR, WACC, terminal value discounting and enterprise-to-equity bridge.
7. Checks scenario ordering, covenant flags, sensitivity centre and the closed decision-use gate.
8. Publishes the recalculated V2 workbook and validation reports to the audit branch and CI artifact.

## Remaining real-world work before decision use
- Replace every synthetic input with approved, source-documented actual data.
- Tie opening balances to audited financial statements / trial balance.
- Load property-level historical monthly data and budget / forecast assumptions.
- Validate debt balances, draw dates, interest bases, fees, amortisation and covenant definitions against executed lender agreements.
- Confirm tax rate, tax losses, depreciation, tax depreciation and indirect-tax treatment with tax advisers.
- Benchmark terminal growth, WACC, market multiples and exit assumptions to current market evidence.
- Review the downside covenant breach and build a documented funding / mitigation plan.
- Have finance leadership and an independent reviewer sign off the assumptions, model logic and outputs.

## Reproduction
Requires Python 3.10+ and LibreOffice Calc.

    python -m pip install -r requirements.txt
    python -m pytest -q
    python src/build_decision_ready.py
    python src/audit_workbook.py
    python src/validate_financial_model.py

The validation report is written to `outputs/model_validation.json`; the structural audit is `outputs/workbook_audit.json`.
