# Model methodology and validation boundaries

## Scope
This repository describes a five-year, four-property hotel portfolio model (FY28-FY32) with operating drivers, three financial statements, debt schedules, scenario analysis and DCF valuation. Current assumptions are explicitly illustrative and synthetic, not actual property or market data.

## Units and periods
- Currency inputs are INR lakh unless a field explicitly states otherwise.
- Financial years run April to March.
- The five-year day-count vector is 366, 365, 365, 365, 366.

## Operating drivers
Property-level assumptions include room inventory, occupancy, average daily rate (ADR), ADR growth, food-and-beverage revenue per occupied room, other revenue share, room cost per occupied room, payroll, fixed costs and project capex. Scenario overlays adjust occupancy, ADR and costs.

## Financing and valuation assumptions
Inputs include working-capital days, maintenance capex, opening balances, term-loan draws and repayments, revolver limits, cash/debt interest rates, tax, payout, CAPM inputs, terminal growth and an exit-multiple cross-check.

## Validation boundaries
Automated checks currently validate assumption shape and selected mathematical guardrails, plus workbook structure and cached Excel error cells. They do not independently prove:
- balance sheet balances in every forecast period;
- cash flow statement reconciliation to cash movement;
- debt roll-forward, interest, revolver draw/paydown and covenant calculations;
- formula equivalence between Excel and an independent calculation engine;
- DCF cash flow definition, WACC construction, terminal value, or enterprise-to-equity bridge;
- reasonableness of synthetic operating assumptions against a real hotel market.

The workbook audit uses openpyxl, which reads formulas but does not calculate them. Cached formula results can be missing or stale. A clean structural report is not a financial-model certification.

## Reproduction
Run: python -m pip install -r requirements.txt
Then: python -m pytest -q
Then: python src/audit_workbook.py

The workbook is expected at the repository root. The audit also accepts the historical model/Hotel_Integrated_Model.xlsx path.
