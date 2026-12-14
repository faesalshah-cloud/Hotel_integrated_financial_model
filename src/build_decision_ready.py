"""Build a controlled, enhanced V2 workbook without modifying the original."""
from __future__ import annotations

from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "Hotel_Integrated_Model.xlsx"
DEST = ROOT / "model" / "Hotel_Integrated_Model_Decision_Ready_v2.xlsx"


def main() -> None:
    if not SOURCE.is_file():
        raise SystemExit(f"Original source workbook not found: {SOURCE}")
    DEST.parent.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(SOURCE, data_only=False)

    # Term loans with scheduled drawdowns/repayments accrue interest on average balances.
    debt = wb["Debt"]
    debt["A9"] = "Interest (average TLA balance)"
    debt["A9"].comment = Comment(
        "Average opening and closing principal assumes scheduled repayments occur evenly through the year.",
        "OpenAI"
    )
    debt["A15"] = "Interest (average TLB balance)"
    debt["A15"].comment = Comment(
        "Average opening and closing principal assumes drawdowns and scheduled repayments occur evenly through the year.",
        "OpenAI"
    )
    debt["A21"] = "Interest (opening RCF balance)"
    debt["A21"].comment = Comment(
        "RCF interest remains on opening balance to avoid a circular dependency between cash, the balancing draw and interest. "
        "A daily/monthly debt schedule with actual draw dates is required for lender-grade interest.",
        "OpenAI"
    )
    for col in range(4, 9):
        letter = chr(64 + col)
        debt[f"{letter}9"] = f"=AVERAGE({letter}6,{letter}8)*Inputs!$C$100"
        debt[f"{letter}15"] = f"=AVERAGE({letter}11,{letter}14)*Inputs!$C$102"
        # Explicitly retain opening-balance RCF interest. This is documented, not hidden.
        debt[f"{letter}21"] = f"={letter}18*Inputs!$C$105"

    # Mid-year convention applies to interim forecast FCFF only. Terminal value is at FY32 year-end.
    dcf = wb["DCF"]
    dcf["A23"] = "PV of terminal value (year-end discount at year 5)"
    dcf["C23"] = "=C22/(1+C8)^5"
    dcf["C23"].comment = Comment(
        "Terminal value is measured at the end of FY32 and must be discounted for five full years. "
        "The mid-year convention applies to annual forecast FCFF, not to the terminal value.",
        "OpenAI"
    )
    dashboard = wb["Dashboard"]
    for row in range(32, 37):
        for col in range(4, 9):
            cell = dashboard.cell(row, col)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = cell.value.replace("DCF!$H$16", "5")

    # Surface the difference between model integrity and covenant compliance.
    cover = wb["Cover"]
    cover["A3"] = "Integrity status"
    cover["A4"] = "Covenant status"
    cover["B4"] = '=IF(COUNTIF(Checks!D21:H22,"BREACH")>0,"BREACH - REVIEW REQUIRED","NO FORECAST BREACH")'
    cover["B4"].comment = Comment(
        "A covenant breach is a credit/business warning and is separate from mathematical model integrity.",
        "OpenAI"
    )
    cover["B8"] = (
        "No circularity: TLA/TLB interest uses average balances; RCF interest uses opening balance "
        "because the RCF is a cash-balancing facility."
    )
    cover["A9"] = "Release boundary"
    cover["B9"] = (
        "Illustrative template only. Replace all synthetic assumptions with approved actual data, "
        "lender terms and tax advice before transaction or board use."
    )
    dashboard["A3"] = "Covenant status"
    dashboard["C3"] = '=IF(COUNTIF(Checks!D21:H22,"BREACH")>0,"BREACH - REVIEW REQUIRED","NO FORECAST BREACH")'
    dashboard["C3"].comment = Comment(
        "Covenant flags are business warnings. See Checks rows 21-22 by forecast year.",
        "OpenAI"
    )

    # Keep calculation mode deterministic and force a full recalculation in spreadsheet software.
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(DEST)
    print(f"Created {DEST.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
