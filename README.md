# Multi-Centre Hotel: Five-Year Integrated Financial Model

Driver-based three-statement and DCF model for a four-property hotel portfolio (FY28-FY32), built in Excel with live formulas and verified in Python. **All data is synthetic.**

## What is inside
| Path | Purpose |
|---|---|
| `model/Hotel_Integrated_Model.xlsx` | The model |
| `assumptions.json` | All inputs |
| `src/build_model.py` | Generates the workbook |
| `src/engine.py` | Independent Python calculation |
| `src/reconcile.py` | Excel vs Python, all scenarios |
| `tests/` | Reconciliation, stress and control tests |
| `docs/METHODOLOGY.md` | Logic and limitations |
| `outputs/` | Scenario summary and reconciliation report |

## Reproduce
Requires Python 3.10+ and LibreOffice (`soffice` on PATH).

    pip install -r requirements.txt
    python src/build_model.py
    python src/reconcile.py
    python -m pytest -q

A freshly built workbook holds formulas without stored values; Excel calculates them on opening. Edits made in Excel are lost on rebuild, so put permanent changes in `assumptions.json`. Reconciliation compares against `assumptions.json`.

## Headline results (INR crore; 1 crore = 100 lakh)
| Scenario | Revenue FY32 | EBITDA FY32 | Enterprise value | Minimum DSCR | Peak revolver |
|---|---|---|---|---|---|
| Base | 189.8 | 63.8 | 391.8 | 1.67x | 0 |
| Upside | 207.1 | 76.4 | 479.7 | 1.86x | 0 |
| Downside | 155.9 | 37.9 | 210.4 | 1.15x | 6.7 |

## Analyst observations
- Downside breaches the 1.25x DSCR covenant in FY29-FY32 and needs the revolver from FY29.
- About 75% of Base enterprise value is terminal value, so WACC and growth matter most.
- The 10x exit-multiple cross-check gives 451.9 crore, about 15% above the perpetuity method.
