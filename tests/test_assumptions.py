import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = json.loads((ROOT / "assumptions.json").read_text(encoding="utf-8"))

def test_forecast_horizon_and_day_counts():
    assert len(DATA["years"]) == 5
    assert len(DATA["days"]) == 5
    assert DATA["years"] == ["FY28", "FY29", "FY30", "FY31", "FY32"]
    assert DATA["days"] == [366, 365, 365, 365, 366]

def test_scenario_definitions_are_complete():
    assert set(DATA["scenarios"]) == {"Base", "Upside", "Downside"}
    for scenario in DATA["scenarios"].values():
        assert {"occ_adj", "adr_adj", "cost_adj"} <= set(scenario)

def test_each_property_has_five_year_operating_drivers():
    assert len(DATA["centres"]) == 4
    for hotel in DATA["centres"]:
        assert len(hotel["keys"]) == 5
        assert len(hotel["occ"]) == 5
        assert len(hotel["project"]) == 5
        assert all(0 <= occupancy <= 1 for occupancy in hotel["occ"])
        assert all(keys > 0 for keys in hotel["keys"])
        assert hotel["adr"] > 0
        assert hotel["adr_g"] > -1

def test_debt_and_covenant_inputs_are_sensible():
    debt = DATA["debt"]
    assert len(debt["tla_repay"]) == 5
    assert len(debt["tlb_draw"]) == 5
    assert len(debt["tlb_repay"]) == 5
    assert debt["rcf_limit"] >= 0
    assert 0 <= debt["payout"] <= 1
    assert DATA["covenants"]["min_dscr"] > 0
    assert DATA["covenants"]["max_leverage"] > 0

def test_terminal_growth_is_below_derived_wacc():
    dcf = DATA["dcf"]
    tax = DATA["tax"]["rate"]
    cost_of_equity = dcf["rf"] + dcf["beta"] * dcf["erp"]
    after_tax_cost_of_debt = dcf["kd"] * (1 - tax)
    debt_weight = dcf["debt_weight"]
    wacc = cost_of_equity * (1 - debt_weight) + after_tax_cost_of_debt * debt_weight
    assert 0 <= debt_weight <= 1
    assert dcf["tg"] < wacc
    assert dcf["tg"] >= 0
    assert 0 < tax < 1

def test_assumptions_explicitly_identify_synthetic_data():
    assert "synthetic" in DATA["_note"].lower()
