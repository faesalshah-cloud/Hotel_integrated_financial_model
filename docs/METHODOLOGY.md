# Model methodology and validation boundaries

## Scope
This repository contains a five-year, four-property hotel portfolio model (FY28-FY32) with operating drivers, three financial statements, debt schedules, scenario analysis and DCF valuation. Current assumptions are explicitly illustrative and synthetic, not actual property or market data.

## Units and periods
- Currency inputs are INR lakh unless a field explicitly states otherwise.
- Financial years run April to March.
- The five-year day-count vector is 366, 365, 365, 365, 366.

## Operating drivers
Property-level assumptions include room inventory, occupancy, average daily rate (ADR), ADR growth, food-and-beverage revenue per occupied room, other revenue share, room cost per occupied room, payroll, fixed costs and project capex. Scenario overlays adjust occupancy, ADR growth and cost inflation.

## Financing and valuation assumptions
Inputs include working-capital days, maintenance capex, opening balances, term-loan draws and repayments, revolver limits, cash/debt interest rates, tax, payout, CAPM inputs, terminal growth and an exit-multiple cross-check.

## Validation performed
The GitHub Actions workflow:
1. Runs the assumption-shape and guardrail tests.
2. Audits workbook structure, formulas, external links and cached error cells.
3. Recalculates independent copies of Base, Upside and Downside using LibreOffice Calc.
4. Confirms all 1,091 formula cells have recalculated cached values and scans for spreadsheet errors.
5. Independently reconciles room nights, occupancy/RevPAR, property revenue aggregation, EBITDA/EBIT/PBT/PAT, working capital, capex/PP&E, debt balances, cash flow, balance sheet, DSCR, WACC and the DCF valuation bridge.
6. Checks scenario ordering, covenant flags and the centre of the WACC/terminal-growth sensitivity table.

The scenario recalculation report is written to `outputs/model_validation.json`. The structural report is `outputs/workbook_audit.json`.

## Observed scenario results
These are calculated from the current illustrative workbook, in INR lakh:
- Base: FY32 revenue 18,982.35; FY32 EBITDA 6,377.05; EV 39,183.57.
- Upside: FY32 revenue 20,706.31; FY32 EBITDA 7,644.51; EV 47,969.45.
- Downside: FY32 revenue 15,593.09; FY32 EBITDA 3,793.07; EV 21,044.89.

All three scenarios pass the workbook's mathematical integrity checks and the independent reconciliation suite. The Downside scenario nevertheless breaches the 1.25x DSCR covenant in FY29-FY32. Its minimum DSCR is approximately 1.15x and peak revolver usage is approximately INR 668.84 lakh (INR 6.69 crore). This is a scenario risk, not a calculation-integrity failure.

## Model limitations and review points
- Debt interest is calculated on opening balances. Consequently, debt drawn during a forecast year does not incur interest until the following year. This is a simplifying convention and can understate first-year financing cost; an average-balance or draw-timing convention should be considered before decision use.
- The terminal value contributes approximately 75.4% of Base enterprise value. The DCF is therefore materially sensitive to WACC and terminal growth, and the exit-multiple cross-check is not a substitute for market evidence.
- LibreOffice recalculation provides an independent spreadsheet calculation engine, but final production sign-off should also compare key outputs in Microsoft Excel where available.
- The model's synthetic operating, tax, debt and valuation assumptions have not been benchmarked to actual hotel contracts, lender terms, market data or audited financial statements.
- Covenant breaches are reported as business warnings; passing model-integrity checks does not mean the scenario is financeable or covenant-compliant.

## Reproduction
Run: `python -m pip install -r requirements.txt`
Then: `python -m pytest -q`
Then: `python src/audit_workbook.py`
For the full suite, install LibreOffice Calc and run: `python src/validate_financial_model.py`.

The workbook is expected at the repository root. The structural audit also accepts the historical `model/Hotel_Integrated_Model.xlsx` path.
