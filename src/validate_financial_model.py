"""Independent recalculation and financial reconciliation checks for all scenarios."""
from __future__ import annotations

import json
import math
import shutil
import subprocess
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE_CANDIDATES = [ROOT / "model" / "Hotel_Integrated_Model_Decision_Ready_v2.xlsx", ROOT / "Hotel_Integrated_Model.xlsx"]
SOURCE = next((p for p in SOURCE_CANDIDATES if p.is_file()), SOURCE_CANDIDATES[-1])
YEARS = range(4, 9)  # D:H
TOL = 0.02  # INR lakh, allowing for spreadsheet rounding


def close(actual: float, expected: float, label: str, tol: float = TOL) -> None:
    if not isinstance(actual, (int, float)) or not isinstance(expected, (int, float)):
        raise AssertionError(f"{label}: non-numeric values {actual!r}, {expected!r}")
    if not math.isfinite(actual) or abs(actual - expected) > tol:
        raise AssertionError(f"{label}: {actual} != {expected} (tolerance {tol})")


def number(ws, cell: str) -> float:
    value = ws[cell].value
    if not isinstance(value, (int, float)) or not math.isfinite(value):
        raise AssertionError(f"{ws.title}!{cell}: expected finite number, got {value!r}")
    return float(value)


def validate_recalculated(path: Path, scenario: str) -> dict:
    formulas_wb = load_workbook(path, data_only=False, read_only=False)
    values_wb = load_workbook(path, data_only=True, read_only=False)
    required = {"Cover", "Dashboard", "Inputs", "Revenue", "Opex", "WorkingCapital",
                "Capex", "Debt", "IS", "BS", "CF", "DCF", "Checks", "Readiness"}
    missing_sheets = required.difference(formulas_wb.sheetnames)
    if missing_sheets:
        raise AssertionError(f"Missing worksheets: {sorted(missing_sheets)}")

    formula_count = 0
    missing_caches = []
    formula_errors = []
    cached_errors = []
    for fws in formulas_wb.worksheets:
        vws = values_wb[fws.title]
        for row in fws.iter_rows():
            for cell in row:
                cached = vws[cell.coordinate]
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
                    if cached.value is None:
                        missing_caches.append(f"{fws.title}!{cell.coordinate}")
                    if any(token in cell.value.upper() for token in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!")):
                        formula_errors.append(f"{fws.title}!{cell.coordinate}")
                if cached.data_type == "e":
                    cached_errors.append(f"{fws.title}!{cell.coordinate}={cached.value}")
    if formula_count < 1000:
        raise AssertionError(f"Unexpectedly low formula count: {formula_count}")
    if missing_caches:
        raise AssertionError(f"Formula cells without recalculated values: {missing_caches[:20]}")
    if formula_errors or cached_errors:
        raise AssertionError(f"Formula/cached errors: {formula_errors[:20]} {cached_errors[:20]}")
    if len(formulas_wb._external_links):
        raise AssertionError("Unexpected external workbook links")

    v = values_wb
    inp, rev, opx = v["Inputs"], v["Revenue"], v["Opex"]
    wc, cap, debt = v["WorkingCapital"], v["Capex"], v["Debt"]
    inc, bs, cf, dcf, checks = v["IS"], v["BS"], v["CF"], v["DCF"], v["Checks"]

    if inp["C6"].value != scenario:
        raise AssertionError(f"Scenario selection failed: expected {scenario}, got {inp['C6'].value}")

    for col in YEARS:
        year = rev.cell(4, col).value
        suffix = f"{scenario} {year}"
        prior = chr(63 + col)
        # Hotel operating drivers and revenue build.
        close(number(rev, f"{rev.cell(50,col).coordinate}"),
              sum(number(rev, f"{chr(64+col)}{r}") for r in (6,16,26,36)),
              f"{suffix} available room nights")
        close(number(rev, f"{rev.cell(51,col).coordinate}"),
              sum(number(rev, f"{chr(64+col)}{r}") for r in (8,18,28,38)),
              f"{suffix} occupied room nights")
        for base_row in (6,16,26,36):
            letter = chr(64 + col)
            close(number(rev, f"{letter}{base_row+2}"),
                  number(rev, f"{letter}{base_row}") * number(rev, f"{letter}{base_row+1}"),
                  f"{suffix} occupied nights centre row {base_row}")
        for base_row in (6,16,26,36):
            letter = chr(64 + col)
            close(number(rev, f"{letter}{base_row+4}"),
                  number(rev, f"{letter}{base_row+3}") * number(rev, f"{letter}{base_row+1}"),
                  f"{suffix} RevPAR centre row {base_row}")
        close(number(rev, f"{chr(64+col)}49"),
              sum(number(rev, f"{chr(64+col)}{r}") for r in (14,24,34,44)),
              f"{suffix} centre revenue aggregation")
        close(number(rev, f"{chr(64+col)}49"), number(inc, f"{chr(64+col)}8"),
              f"{suffix} revenue to income statement")
        close(number(rev, f"{chr(64+col)}46"),
              sum(number(rev, f"{chr(64+col)}{r}") for r in (11,21,31,41)),
              f"{suffix} rooms revenue aggregation")
        close(number(inc, f"{chr(64+col)}14"),
              number(inc, f"{chr(64+col)}8") - number(opx, f"{chr(64+col)}43"),
              f"{suffix} EBITDA")
        close(number(inc, f"{chr(64+col)}16"),
              number(inc, f"{chr(64+col)}14") - number(cap, f"{chr(64+col)}12"),
              f"{suffix} EBIT")
        close(number(debt, f"{chr(64+col)}9"),
              ((number(debt, f"{chr(64+col)}6") + number(debt, f"{chr(64+col)}8")) / 2) *
              number(inp, "C100"), f"{suffix} average-balance TLA interest")
        close(number(debt, f"{chr(64+col)}15"),
              ((number(debt, f"{chr(64+col)}11") + number(debt, f"{chr(64+col)}14")) / 2) *
              number(inp, "C102"), f"{suffix} average-balance TLB interest")
        close(number(debt, f"{chr(64+col)}21"),
              number(debt, f"{chr(64+col)}18") * number(inp, "C105"),
              f"{suffix} opening-balance RCF interest")
        close(number(inc, f"{chr(64+col)}17"),
              number(debt, f"{chr(64+col)}9") + number(debt, f"{chr(64+col)}15") +
              number(debt, f"{chr(64+col)}21"),
              f"{suffix} interest expense")
        close(number(inc, f"{chr(64+col)}19"),
              number(inc, f"{chr(64+col)}16") - number(inc, f"{chr(64+col)}17") +
              number(inc, f"{chr(64+col)}18"),
              f"{suffix} profit before tax")
        close(number(inc, f"{chr(64+col)}24"),
              number(inc, f"{chr(64+col)}19") - number(inc, f"{chr(64+col)}23"),
              f"{suffix} profit after tax")

        letter = chr(64 + col)
        # Property-level operating drivers, revenue build and scenario overlays.
        input_rows = [
            (6, 21, 22, 24, 25, 26, 27),
            (16, 32, 33, 35, 36, 37, 38),
            (26, 43, 44, 46, 47, 48, 49),
            (36, 54, 55, 57, 58, 59, 60),
        ]
        for base_row, key_row, occ_row, adr_row, adr_growth_row, fnb_row, other_row in input_rows:
            actual_occ = number(rev, f"{letter}{base_row+1}")
            expected_occ = max(0, min(0.95, number(inp, f"{letter}{occ_row}") + number(inp, "C16")))
            close(actual_occ, expected_occ, f"{suffix} scenario occupancy row {base_row+1}")
            close(number(rev, f"{letter}{base_row}"),
                  number(inp, f"{letter}{key_row}") * number(inp, f"{letter}19"),
                  f"{suffix} available room nights row {base_row}")
            close(number(rev, f"{letter}{base_row+2}"),
                  number(rev, f"{letter}{base_row}") * actual_occ,
                  f"{suffix} occupied room nights row {base_row+2}")
            prior_adr = number(inp, f"C{adr_row}") * (1 + number(inp, "C17")) if col == 4 else number(rev, f"{prior}{base_row+3}") * (1 + number(inp, f"C{adr_growth_row}") + number(inp, "C17"))
            close(number(rev, f"{letter}{base_row+3}"), prior_adr,
                  f"{suffix} ADR row {base_row+3}")
            close(number(rev, f"{letter}{base_row+4}"),
                  number(rev, f"{letter}{base_row+3}") * actual_occ,
                  f"{suffix} RevPAR row {base_row+4}")
            close(number(rev, f"{letter}{base_row+5}"),
                  number(rev, f"{letter}{base_row+2}") * number(rev, f"{letter}{base_row+3}") / 100000,
                  f"{suffix} rooms revenue row {base_row+5}")
            close(number(rev, f"{letter}{base_row+6}"),
                  number(rev, f"{letter}{base_row+2}") * number(inp, f"C{fnb_row}") *
                  (number(rev, f"{letter}{base_row+3}") / number(rev, f"D{base_row+3}")) / 100000,
                  f"{suffix} F&B revenue row {base_row+6}")
            close(number(rev, f"{letter}{base_row+7}"),
                  number(rev, f"{letter}{base_row+5}") * number(inp, f"C{other_row}"),
                  f"{suffix} other revenue row {base_row+7}")
            close(number(rev, f"{letter}{base_row+8}"),
                  sum(number(rev, f"{letter}{r}") for r in (base_row+5, base_row+6, base_row+7)),
                  f"{suffix} total centre revenue row {base_row+8}")

        # Income tax losses and tax expense roll-forward.
        close(number(inc, f"{letter}20"),
              number(inp, "C97") if col == 4 else number(inc, f"{prior}22"),
              f"{suffix} tax losses brought forward")
        close(number(inc, f"{letter}21"),
              max(0, number(inc, f"{letter}19") - number(inc, f"{letter}20")),
              f"{suffix} taxable profit")
        close(number(inc, f"{letter}22"),
              max(0, number(inc, f"{letter}20") - number(inc, f"{letter}19")),
              f"{suffix} tax losses carried forward")
        close(number(inc, f"{letter}23"),
              number(inc, f"{letter}21") * number(inp, "C111"),
              f"{suffix} tax expense")

        # Working capital and capex schedules.
        close(number(wc, f"{letter}6"),
              number(rev, f"{letter}49") * number(inp, "C75") / number(inp, f"{letter}19"),
              f"{suffix} receivables")
        close(number(wc, f"{letter}7"),
              sum(number(opx, f"{letter}{r}") for r in (7,15,23,31)) *
              number(inp, "C76") / number(inp, f"{letter}19"),
              f"{suffix} inventory")
        close(number(wc, f"{letter}8"),
              (number(opx, f"{letter}43") - number(opx, f"{letter}39")) *
              number(inp, "C77") / number(inp, f"{letter}19"),
              f"{suffix} payables")
        close(number(wc, f"{letter}9"),
              number(opx, f"{letter}39") * number(inp, "C78") / number(inp, f"{letter}19"),
              f"{suffix} accrued payroll")
        close(number(wc, f"{letter}10"),
              number(rev, f"{letter}46") * number(inp, "C79"),
              f"{suffix} guest advances")
        close(number(cap, f"{letter}6"),
              number(rev, f"{letter}49") * number(inp, "C81"),
              f"{suffix} maintenance capex")
        close(number(cap, f"{letter}7"),
              sum(number(inp, f"{letter}{r}") for r in (23,34,45,56)),
              f"{suffix} project capex")
        close(number(cap, f"{letter}10"),
              (number(inp, "C89") - number(inp, "C84")) / number(inp, "C83"),
              f"{suffix} existing asset depreciation")
        cumulative_capex = sum(number(cap, f"{chr(64+k)}8") for k in range(4, col+1))
        close(number(cap, f"{letter}11"),
              (cumulative_capex - 0.5 * number(cap, f"{letter}8")) / number(inp, "C82"),
              f"{suffix} forecast capex depreciation")
        close(number(cap, f"{letter}12"),
              number(cap, f"{letter}10") + number(cap, f"{letter}11"),
              f"{suffix} total depreciation")
        close(number(wc, f"{letter}11"),
              number(wc, f"{letter}6") + number(wc, f"{letter}7") -
              number(wc, f"{letter}8") - number(wc, f"{letter}9") -
              number(wc, f"{letter}10"), f"{suffix} net working capital")
        close(number(cap, f"{letter}17"),
              number(cap, f"{prior}17") + number(cap, f"{letter}15") +
              number(cap, f"{letter}16"), f"{suffix} PP&E roll-forward")
        close(number(cap, f"{letter}8"),
              number(cap, f"{letter}6") + number(cap, f"{letter}7"),
              f"{suffix} capex aggregation")

        # Debt and cash-flow roll-forwards.
        close(number(debt, f"{letter}8"),
              number(debt, f"{letter}6") - number(debt, f"{letter}7"),
              f"{suffix} TLA roll-forward")
        close(number(debt, f"{letter}14"),
              number(debt, f"{letter}11") + number(debt, f"{letter}12") -
              number(debt, f"{letter}13"), f"{suffix} capex facility roll-forward")
        close(number(debt, f"{letter}20"),
              number(debt, f"{letter}18") + number(debt, f"{letter}19"),
              f"{suffix} revolver roll-forward")
        close(number(debt, f"{letter}23"),
              number(debt, f"{letter}8") + number(debt, f"{letter}14") +
              number(debt, f"{letter}20"), f"{suffix} total debt")
        close(number(cf, f"{letter}22"),
              number(cf, f"{letter}20") + number(cf, f"{letter}21"),
              f"{suffix} cash roll-forward")
        close(number(cf, f"{letter}22"), number(bs, f"{letter}6"),
              f"{suffix} cash flow to balance sheet")
        close(number(bs, f"{letter}10"), number(bs, f"{letter}23"),
              f"{suffix} balance sheet balances")
        close(number(bs, f"{letter}9"),
              number(bs, f"{prior}9") + number(cap, f"{letter}8") -
              number(cap, f"{letter}12"), f"{suffix} balance sheet PP&E")
        close(number(bs, f"{letter}21"),
              number(bs, f"{prior}21") + number(inc, f"{letter}24") -
              number(cf, f"{letter}17"), f"{suffix} retained earnings")
        close(number(debt, f"{letter}24"),
              number(debt, f"{letter}23") - number(cf, f"{letter}22"),
              f"{suffix} net debt")
        if number(cf, f"{letter}22") < number(inp, "C107") - TOL:
            raise AssertionError(f"{suffix} minimum cash covenant breached")
        if number(debt, f"{letter}20") > number(inp, "C106") + TOL:
            raise AssertionError(f"{suffix} revolver limit breached")

        # DSCR independently reconstructed from the stated definition.
        debt_service = number(inc, f"{letter}17") + number(debt, f"{letter}7") + number(debt, f"{letter}13")
        dscr = (number(inc, f"{letter}14") - number(inc, f"{letter}23") -
                number(cap, f"{letter}6")) / debt_service if debt_service > 0 else 0
        close(number(debt, f"{letter}26"), dscr, f"{suffix} DSCR")
        if abs(number(checks, f"{letter}6")) > TOL:
            raise AssertionError(f"{suffix} workbook balance sheet check failed")
        if number(checks, f"{letter}7") != 0 or number(checks, f"{letter}8") != 0:
            raise AssertionError(f"{suffix} workbook cash checks failed")

    # Valuation bridge and discount-rate guardrails.
    close(number(dcf, "C6"), number(inp, "C113") + number(inp, "C114") * number(inp, "C115"),
          f"{scenario} CAPM cost of equity")
    close(number(dcf, "C7"), number(inp, "C116") * (1 - number(inp, "C111")),
          f"{scenario} after-tax cost of debt")
    close(number(dcf, "C23"),
          number(dcf, "C22") / (1 + number(dcf, "C8")) ** 5,
          f"{scenario} terminal value discounted at year 5")
    for col in YEARS:
        letter = chr(64 + col)
        close(number(dcf, f"{letter}11"),
              -max(0, number(dcf, f"{letter}10")) * number(inp, "C111"),
              f"{scenario} {letter} tax on EBIT")
        close(number(dcf, f"{letter}15"),
              number(dcf, f"{letter}10") + number(dcf, f"{letter}11") +
              number(dcf, f"{letter}12") + number(dcf, f"{letter}13") +
              number(dcf, f"{letter}14"), f"{scenario} {letter} FCFF")
        close(number(dcf, f"{letter}18"),
              number(dcf, f"{letter}15") / (1 + number(dcf, "C8")) ** number(dcf, f"{letter}16"),
              f"{scenario} {letter} PV of FCFF")
    close(number(dcf, "C20"),
          number(inc, "H16") * (1-number(inp, "C111")) + number(cap, "H12") -
          number(rev, "H49") * number(inp, "C119"),
          f"{scenario} normalised terminal FCF")
    close(number(dcf, "C21"),
          number(dcf, "C20") * (1+number(inp, "C118")) -
          number(wc, "H11") * number(inp, "C118"),
          f"{scenario} terminal-year FCF")
    close(number(dcf, "C22"),
          number(dcf, "C21") / (number(dcf, "C8")-number(inp, "C118")),
          f"{scenario} terminal value")
    close(number(dcf, "C25"),
          sum(number(dcf, f"{chr(64+k)}18") for k in YEARS),
          f"{scenario} PV forecast FCFF")
    close(number(dcf, "C26"), number(dcf, "C25") + number(dcf, "C23"),
          f"{scenario} enterprise value")
    close(number(dcf, "C29"), number(dcf, "C26") + number(dcf, "C27") + number(dcf, "C28"),
          f"{scenario} equity value")
    if number(dcf, "C8") <= number(inp, "C118"):
        raise AssertionError(f"{scenario}: WACC must exceed terminal growth")
    close(number(v["Dashboard"], "F34"), number(dcf, "C26"),
          f"{scenario} sensitivity centre cross-check")
    for row in range(32, 37):
        values = [number(v["Dashboard"], f"{chr(64+col)}{row}") for col in range(4, 9)]
        if any(values[i+1] <= values[i] for i in range(4)):
            raise AssertionError(f"{scenario}: EV sensitivity must rise with terminal growth in row {row}")
    for col in range(4, 9):
        values = [number(v["Dashboard"], f"{chr(64+col)}{row}") for row in range(32, 37)]
        if any(values[i+1] >= values[i] for i in range(4)):
            raise AssertionError(f"{scenario}: EV sensitivity must fall as WACC rises in column {col}")

    if checks["C19"].value != "ALL CHECKS PASS" or number(checks, "C18") != 0:
        raise AssertionError(f"{scenario}: workbook integrity checks failed")
    readiness = v["Readiness"]
    if readiness["B3"].value != "NOT READY - EVIDENCE REQUIRED":
        raise AssertionError(f"{scenario}: evidence gate must remain closed while evidence register is unverified")
    if sum(1 for r in range(6, 16) if readiness.cell(r, 5).value != "Verified") != 10:
        raise AssertionError(f"{scenario}: readiness evidence register is incomplete or unexpectedly marked verified")
    dscr_values = [number(debt, f"{chr(64+c)}26") for c in YEARS]
    dscr_flags = [checks.cell(22, c).value for c in YEARS]
    leverage_flags = [checks.cell(21, c).value for c in YEARS]
    result = {
        "scenario": scenario,
        "formula_count": formula_count,
        "workbook_status": checks["C19"].value,
        "failed_integrity_checks": number(checks, "C18"),
        "decision_use_gate": readiness["B3"].value,
        "fy32_revenue_inr_lakh": number(inc, "H8"),
        "fy32_ebitda_inr_lakh": number(inc, "H14"),
        "enterprise_value_inr_lakh": number(dcf, "C26"),
        "equity_value_inr_lakh": number(dcf, "C29"),
        "minimum_dscr": min(dscr_values),
        "maximum_revolver_inr_lakh": max(number(debt, f"{chr(64+c)}20") for c in YEARS),
        "dscr_covenant_flags": dscr_flags,
        "leverage_covenant_flags": leverage_flags,
        "terminal_value_share_of_ev": number(dcf, "C30"),
        "cached_formula_errors": 0,
    }
    return result


def main() -> int:
    if not SOURCE.is_file():
        raise SystemExit(f"Workbook not found: {SOURCE}")
    if not shutil.which("libreoffice"):
        raise SystemExit("LibreOffice is required for independent formula recalculation")

    results = []
    with tempfile.TemporaryDirectory(prefix="hotel-model-validation-") as tmp:
        tmp_path = Path(tmp)
        for scenario in ("Base", "Upside", "Downside"):
            source_dir = tmp_path / f"{scenario.lower()}-source"
            output_dir = tmp_path / f"{scenario.lower()}-recalculated"
            source_dir.mkdir()
            output_dir.mkdir()
            scenario_file = source_dir / SOURCE.name
            book = load_workbook(SOURCE)
            book["Inputs"]["C6"] = scenario
            book.save(scenario_file)
            profile = tmp_path / f"lo-profile-{scenario.lower()}"
            cmd = [
                "libreoffice", "--headless", f"-env:UserInstallation={profile.as_uri()}",
                "--convert-to", "xlsx", "--outdir", str(output_dir), str(scenario_file)
            ]
            completed = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
            recalculated = output_dir / SOURCE.name
            if completed.returncode != 0 or not recalculated.is_file():
                raise AssertionError(
                    f"LibreOffice recalculation failed for {scenario}: "
                    f"{completed.stdout}\n{completed.stderr}"
                )
            results.append(validate_recalculated(recalculated, scenario))

    by_scenario = {item["scenario"]: item for item in results}
    if not (by_scenario["Upside"]["fy32_revenue_inr_lakh"] >
            by_scenario["Base"]["fy32_revenue_inr_lakh"] >
            by_scenario["Downside"]["fy32_revenue_inr_lakh"]):
        raise AssertionError("Scenario revenue ordering is not Upside > Base > Downside")
    if not (by_scenario["Upside"]["enterprise_value_inr_lakh"] >
            by_scenario["Base"]["enterprise_value_inr_lakh"] >
            by_scenario["Downside"]["enterprise_value_inr_lakh"]):
        raise AssertionError("Scenario EV ordering is not Upside > Base > Downside")
    if not any(flag == "BREACH" for flag in by_scenario["Downside"]["dscr_covenant_flags"]):
        raise AssertionError("Downside scenario should visibly flag DSCR covenant breaches")
    if any(flag == "BREACH" for scenario in ("Base", "Upside")
           for flag in by_scenario[scenario]["dscr_covenant_flags"]):
        raise AssertionError("Base/upside unexpectedly breach DSCR covenant")

    report = {
        "status": "PASS_WITH_DOWNSIDE_COVENANT_WARNING",
        "engine": "LibreOffice Calc headless recalculation",
        "scenarios": results,
        "interpretation": [
            "All three scenarios recalculate with no formula cache gaps or spreadsheet errors.",
            "All built-in integrity checks and independent statement/debt/valuation reconciliations pass.",
            "Downside DSCR breaches the 1.25x minimum covenant in FY29-FY32; this is a business warning, not a model-integrity failure.",
            "TLA and TLB interest use average opening/closing balances; RCF interest uses opening balance to avoid a circular cash-sweep dependency.",
            "Terminal value is discounted at the FY32 year-end (five full years); mid-year convention applies only to forecast-period FCFF.",
            "Terminal value contributes a material share of enterprise value; valuation remains sensitive to WACC and terminal growth."
        ]
    }
    output = ROOT / "outputs"
    output.mkdir(exist_ok=True)
    (output / "model_validation.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(json.dumps(report, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
