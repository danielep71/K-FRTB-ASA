# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical final aggregation (tests/analytical_total.py).

Every expected value is worked out by hand from synthetic per-class charges:
the scenario totals of CRR Article 325h(3), the highest of them of Article
325h(4), the plain sum of Article 325c(2) and Article 325v(2), the 0.9 of
Article 495s(1) and the bank-specific multiplier of Article 495v(1) of
Delegated Regulation (EU) 2026/1221.
"""

from __future__ import annotations

import csv
import math
from datetime import date
from pathlib import Path

import pytest

from analytical_total import (
    ComponentCharge,
    Inputs,
    aggregate,
    article_495s_multiplier,
    binding_scenario,
    check_market_risk_multiplier,
    check_sbm_multiplier,
    main,
    read_multipliers,
    run_case,
    scenario_totals,
)

AFTER_WINDOW = date(2030, 1, 1)


def charges_of(per_class: dict[tuple[str, str], tuple[float, float, float]]) -> tuple[ComponentCharge, ...]:
    """(risk class, component) -> (LOW, MEDIUM, HIGH) charges."""
    out: list[ComponentCharge] = []
    for (risk_class, component), values in per_class.items():
        for scenario, value in zip(("LOW", "MEDIUM", "HIGH"), values):
            out.append(ComponentCharge(risk_class, component, scenario, value))
    return tuple(out)


def inputs_of(low: float, medium: float, high: float, *, drc: tuple[float, float, float] = (0.0, 0.0, 0.0),
              rrao: tuple[float, float] = (0.0, 0.0), sbm_multiplier: float = 0.9,
              market_risk_multiplier: float = 1.0) -> Inputs:
    return Inputs(
        charges=charges_of({("GIRR", "DELTA"): (low, medium, high)}),
        drc_nonsec=drc[0],
        drc_sec_nctp=drc[1],
        drc_sec_ctp=drc[2],
        rrao_before=rrao[0],
        rrao=rrao[1],
        sbm_multiplier=sbm_multiplier,
        market_risk_multiplier=market_risk_multiplier,
    )


# --------------------------------------------------------------------------
# Article 325h(3): scenario totals
# --------------------------------------------------------------------------


def test_scenario_totals_sum_classes_and_components() -> None:
    charges = charges_of({
        ("GIRR", "DELTA"): (10.0, 20.0, 30.0),
        ("GIRR", "VEGA"): (1.0, 2.0, 3.0),
        ("EQ", "CURVATURE"): (100.0, 200.0, 300.0),
    })
    assert scenario_totals(charges) == {"LOW": 111.0, "MEDIUM": 222.0, "HIGH": 333.0}


def test_scenario_totals_of_nothing_are_zero() -> None:
    assert scenario_totals([]) == {"LOW": 0.0, "MEDIUM": 0.0, "HIGH": 0.0}


def test_unknown_scenario_is_refused() -> None:
    with pytest.raises(ValueError, match="scenario"):
        scenario_totals([ComponentCharge("GIRR", "DELTA", "EXTREME", 1.0)])


def test_unknown_component_is_refused() -> None:
    with pytest.raises(ValueError, match="component"):
        scenario_totals([ComponentCharge("GIRR", "GAMMA", "LOW", 1.0)])


# --------------------------------------------------------------------------
# Article 325h(4): the binding scenario and ties
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("totals", "expected"),
    [
        ((30.0, 20.0, 10.0), "LOW"),
        ((10.0, 30.0, 20.0), "MEDIUM"),
        ((10.0, 20.0, 30.0), "HIGH"),
    ],
)
def test_binding_scenario_is_the_largest(totals: tuple[float, float, float], expected: str) -> None:
    assert binding_scenario(dict(zip(("LOW", "MEDIUM", "HIGH"), totals))) == expected


def test_three_way_tie_names_low() -> None:
    assert binding_scenario({"LOW": 5.0, "MEDIUM": 5.0, "HIGH": 5.0}) == "LOW"


def test_tie_of_medium_and_high_names_medium() -> None:
    assert binding_scenario({"LOW": 4.0, "MEDIUM": 5.0, "HIGH": 5.0}) == "MEDIUM"


def test_tie_of_low_and_high_names_low() -> None:
    assert binding_scenario({"LOW": 5.0, "MEDIUM": 4.0, "HIGH": 5.0}) == "LOW"


def test_rounding_noise_still_ties() -> None:
    # 0.1 + 0.2 = 0.30000000000000004 in binary arithmetic: equal to 0.3 in exact arithmetic.
    assert binding_scenario({"LOW": 0.3, "MEDIUM": 0.1 + 0.2, "HIGH": 0.3}) == "LOW"
    assert binding_scenario({"LOW": 0.3, "MEDIUM": 0.0, "HIGH": 0.1 + 0.2}) == "LOW"


def test_a_real_difference_is_not_a_tie() -> None:
    assert binding_scenario({"LOW": 100.0, "MEDIUM": 99.0, "HIGH": 100.000001}) == "HIGH"


def test_scenario_is_chosen_on_the_total_not_per_class() -> None:
    # GIRR binds in LOW (10), EQ in HIGH (10); totals LOW 11, MEDIUM 12, HIGH 14.
    inputs = Inputs(
        charges=charges_of({("GIRR", "DELTA"): (10.0, 7.0, 4.0), ("EQ", "DELTA"): (1.0, 5.0, 10.0)}),
        drc_nonsec=0.0, drc_sec_nctp=0.0, drc_sec_ctp=0.0, rrao_before=0.0, rrao=0.0,
        sbm_multiplier=1.0, market_risk_multiplier=1.0,
    )
    summary = aggregate(inputs, AFTER_WINDOW)
    assert summary.sbm_scenario == "HIGH"
    assert summary.sbm == 14.0  # not 10 + 10 = 20


def test_tie_keeps_the_amount() -> None:
    summary = aggregate(inputs_of(50.0, 50.0, 40.0))
    assert summary.sbm_scenario == "LOW"
    assert summary.sbm == 50.0
    assert summary.sbm_after_multiplier == pytest.approx(45.0)


# --------------------------------------------------------------------------
# Article 325c(2), Article 325v(2) and the multipliers
# --------------------------------------------------------------------------


def test_full_aggregation_by_hand() -> None:
    # SBM = max(100, 120, 110) = 120; x 0.9 = 108; DRC = 50 + 30 + 20 = 100; RRAO 7 (10 before).
    summary = aggregate(inputs_of(100.0, 120.0, 110.0, drc=(50.0, 30.0, 20.0), rrao=(10.0, 7.0)))
    assert (summary.sbm_low, summary.sbm_medium, summary.sbm_high) == (100.0, 120.0, 110.0)
    assert summary.sbm_scenario == "MEDIUM"
    assert summary.sbm == 120.0
    assert summary.sbm_after_multiplier == pytest.approx(108.0)
    assert summary.drc == 100.0
    assert summary.rrao_before == 10.0
    assert summary.rrao == 7.0
    assert summary.total_before_multiplier == pytest.approx(215.0)
    assert summary.total == pytest.approx(215.0)
    assert summary.sbm_multiplier_note == ""
    assert summary.market_risk_multiplier_note == ""


def test_bank_specific_multiplier_applies_to_the_whole_total() -> None:
    # (108 + 100 + 7) x 0.8 = 172.
    summary = aggregate(inputs_of(100.0, 120.0, 110.0, drc=(50.0, 30.0, 20.0), rrao=(10.0, 7.0),
                                  market_risk_multiplier=0.8))
    assert summary.total_before_multiplier == pytest.approx(215.0)
    assert summary.total == pytest.approx(172.0)
    assert summary.market_risk_multiplier_note == ""


def test_sbm_multiplier_does_not_touch_drc_or_rrao() -> None:
    summary = aggregate(inputs_of(0.0, 0.0, 0.0, drc=(1000.0, 0.0, 0.0), rrao=(50.0, 50.0)))
    assert summary.sbm_after_multiplier == 0.0
    assert summary.total == 1050.0


def test_multipliers_off_after_the_window() -> None:
    # 31 December 2029 has passed: no 0.9, and Article 495v no longer applies.
    summary = aggregate(inputs_of(100.0, 120.0, 110.0, drc=(50.0, 30.0, 20.0), rrao=(10.0, 7.0),
                                  sbm_multiplier=1.0), AFTER_WINDOW)
    assert summary.sbm_after_multiplier == 120.0
    assert summary.total == 227.0
    assert summary.sbm_multiplier_note == ""


def test_sbm_multiplier_off_in_the_window_is_used_but_warned() -> None:
    summary = aggregate(inputs_of(100.0, 120.0, 110.0, sbm_multiplier=1.0))
    assert summary.sbm_after_multiplier == 120.0
    assert "495s" in summary.sbm_multiplier_note


def test_rrao_after_its_multipliers_enters_the_total() -> None:
    # Article 495p: a REALIZED_VOL add-on with a multiplier of 0; only the add-on after the multiplier is summed.
    summary = aggregate(inputs_of(0.0, 0.0, 0.0, rrao=(250.0, 0.0)))
    assert summary.rrao_before == 250.0
    assert summary.total == 0.0


def test_drc_components_are_summed_without_diversification() -> None:
    summary = aggregate(inputs_of(0.0, 0.0, 0.0, drc=(109500.0, 40000.0, 25600.0)))
    assert summary.drc == 175100.0
    assert summary.total_before_multiplier == 175100.0


def test_empty_everything() -> None:
    summary = aggregate(inputs_of(0.0, 0.0, 0.0))
    assert summary.sbm_scenario == "LOW"
    assert summary.total == 0.0


# --------------------------------------------------------------------------
# The settings checks
# --------------------------------------------------------------------------


def test_article_495s_value_by_date() -> None:
    assert article_495s_multiplier(date(2027, 1, 1)) == 0.9
    assert article_495s_multiplier(date(2029, 12, 31)) == 0.9
    assert article_495s_multiplier(date(2026, 12, 31)) == 1.0
    assert article_495s_multiplier(AFTER_WINDOW) == 1.0


def test_sbm_multiplier_checks() -> None:
    assert check_sbm_multiplier(0.9) == ""
    assert check_sbm_multiplier(0.9, AFTER_WINDOW) != ""
    assert check_sbm_multiplier(0.8) != ""
    for bad in (0.0, -0.9, math.nan, math.inf):
        with pytest.raises(ValueError):
            check_sbm_multiplier(bad)


def test_market_risk_multiplier_checks() -> None:
    assert check_market_risk_multiplier(1.0) == ""
    assert check_market_risk_multiplier(0.85) == ""
    assert "above 1" in check_market_risk_multiplier(1.2)
    assert "outside" in check_market_risk_multiplier(0.85, AFTER_WINDOW)
    assert check_market_risk_multiplier(1.0, AFTER_WINDOW) == ""
    for bad in (-0.1, math.nan):
        with pytest.raises(ValueError):
            check_market_risk_multiplier(bad)


def test_market_risk_multiplier_above_one_is_applied_and_warned() -> None:
    # The case of the workbook: (0.9 x 11000 x sqrt(2) + 175100 + 10000) x 1.2.
    sbm = 11000.0 * math.sqrt(2.0)
    summary = aggregate(inputs_of(sbm, sbm, sbm, drc=(109500.0, 40000.0, 25600.0), rrao=(10000.0, 10000.0),
                                  market_risk_multiplier=1.2))
    assert summary.total == pytest.approx((0.9 * sbm + 185100.0) * 1.2)
    assert summary.market_risk_multiplier_note != ""


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def _write(path: Path, text: str) -> None:
    path.write_text(text, encoding="utf-8")


def test_read_multipliers(tmp_path: Path) -> None:
    params = tmp_path / "params.csv"
    _write(params, "table,key,value\nsettings,sbm_multiplier,0.9\nsettings,market_risk_multiplier,0.75\n")
    assert read_multipliers(params) == (0.9, 0.75)
    _write(params, "table,key,value\nsettings,reporting_ccy,EUR\n")
    assert read_multipliers(params) == (0.9, 1.0)
    assert read_multipliers(params, AFTER_WINDOW) == (1.0, 1.0)
    _write(params, "table,key,value\nsettings,sbm_multiplier,ninety\n")
    with pytest.raises(ValueError, match="sbm_multiplier"):
        read_multipliers(params)


def test_rows_names_and_order() -> None:
    summary = aggregate(inputs_of(1.0, 3.0, 2.0, drc=(4.0, 0.0, 0.0), rrao=(5.0, 5.0)))
    rows = summary.rows()
    assert [r[6] for r in rows] == [
        "SBM_LOW", "SBM_MEDIUM", "SBM_HIGH", "SBM_SCENARIO", "SBM", "SBM_AFTER_MULTIPLIER", "DRC_NONSEC",
        "DRC_SEC_NCTP", "DRC_SEC_CTP", "DRC", "RRAO_BEFORE_MULTIPLIER", "RRAO", "TOTAL_BEFORE_MULTIPLIER", "TOTAL",
        "TOTAL_WITHOUT_MULTIPLIERS",
    ]
    assert all(r[0] == "summary" and r[1:6] == [""] * 5 for r in rows)
    assert rows[3][7] == "MEDIUM"
    assert float(rows[13][7]) == pytest.approx(0.9 * 3.0 + 4.0 + 5.0)
    assert float(rows[14][7]) == pytest.approx(3.0 + 4.0 + 5.0)


def test_run_case_with_empty_sensitivities(tmp_path: Path) -> None:
    # NCTP: 1,000,000 x 50% x 8% = 40,000 (Article 325aa(1)); RRAO OTHER: 10,000,000 x 0.1% = 10,000.
    _write(tmp_path / "params.csv", "table,key,value\nsettings,sbm_multiplier,0.9\n"
           "settings,market_risk_multiplier,0.5\n")
    _write(tmp_path / "delta.csv", "id,risk_class,bucket,qualifier,sub_type,tenor,sensitivity\n")
    _write(tmp_path / "drc_sec.csv", "id,portfolio,pool,tranche,bucket,product,risk_weight,credit_quality,"
           "market_value,maturity,cash\nS1,NCTP,P,A,AUTO_EUROPE,TRANCHED,0.5,,1000000.0,1.0,N\n")
    _write(tmp_path / "rrao.csv", "id,category,gross_notional\nR1,OTHER,10000000.0\n")
    out = tmp_path / "out.csv"
    summary = run_case(tmp_path, out)
    assert summary.sbm == 0.0
    assert summary.drc == pytest.approx(40000.0)
    assert summary.total == pytest.approx(25000.0)
    with out.open(newline="", encoding="utf-8") as handle:
        values = {r["measure"]: r["value"] for r in csv.DictReader(handle)}
    assert values["SBM_SCENARIO"] == "LOW"
    assert float(values["TOTAL"]) == pytest.approx(25000.0)


def test_main_reports_a_failing_module(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    _write(tmp_path / "rrao.csv", "id,category,gross_notional\nR1,OTHER,-5\n")
    assert main([str(tmp_path), str(tmp_path / "out.csv")]) == 1
    assert "analytical_rrao" in capsys.readouterr().err
    assert not (tmp_path / "out.csv").exists()


def test_main_usage() -> None:
    assert main([]) == 2
