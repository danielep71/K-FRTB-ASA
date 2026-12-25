# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical residual risk add-on (tests/analytical_rrao.py).

Every expected value is worked out from the text with literals: the weights
of CRR Article 325u(3) (1.0% for an exotic underlying, 0.1% for other
residual risks), the scope of Article 325u(2), the exclusions of Article
325u(4), the hedge exemption of Article 325u(4a) (until 31 December 2032)
and the multiplier of 0 of Article 495p of Delegated Regulation (EU)
2026/1221 (from 1 January 2027 until 31 December 2029).
"""

from __future__ import annotations

import csv
import json
from datetime import date
from pathlib import Path

import pytest

from analytical_rrao import (
    CATEGORIES,
    Instrument,
    RraoRow,
    classify,
    compute,
    main,
    multiplier,
    read_rejected,
    read_rrao,
    run_case,
)


def row(category: str, notional: float, id: str = "R") -> RraoRow:
    """An RRAO row."""
    return RraoRow(id=id, category=category, gross_notional=notional)


def _write_case(case: Path, rows: list[list[str]], rejected: list[str]) -> None:
    case.mkdir(parents=True)
    with (case / "rrao.csv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(["id", "category", "gross_notional"])
        writer.writerows(rows)
    (case / "manifest.json").write_text(json.dumps({"rejected": {"rrao": rejected}}), encoding="utf-8")


# --------------------------------------------------------------------------
# Weights and multipliers per category
# --------------------------------------------------------------------------


def test_category_weights() -> None:
    # Article 325u(3)(a) 1.0% for an exotic underlying, (3)(b) 0.1% for other residual risks.
    weights = {code: rule.risk_weight for code, rule in CATEGORIES.items()}
    assert weights == {
        "EXOTIC": 0.01,
        "OTHER": 0.001,
        "REALIZED_VOL": 0.01,
        "BERMUDAN": 0.001,
        "CMS_SPREAD": 0.001,
        "EXOTIC_HEDGE": 0.01,
        "OTHER_HEDGE": 0.001,
    }


def test_multipliers_in_2027() -> None:
    # Article 495p(a) to (c) and Article 325u(4a): 0; the two plain categories: 1.
    factors = {code: multiplier(rule, date(2027, 6, 30)) for code, rule in CATEGORIES.items()}
    assert factors == {
        "EXOTIC": 1.0,
        "OTHER": 1.0,
        "REALIZED_VOL": 0.0,
        "BERMUDAN": 0.0,
        "CMS_SPREAD": 0.0,
        "EXOTIC_HEDGE": 0.0,
        "OTHER_HEDGE": 0.0,
    }


def test_article_495p_last_day_included() -> None:
    assert multiplier(CATEGORIES["BERMUDAN"], date(2029, 12, 31)) == 0.0
    assert multiplier(CATEGORIES["BERMUDAN"], date(2030, 1, 1)) == 1.0


def test_article_325u_4a_outlasts_495p() -> None:
    assert multiplier(CATEGORIES["OTHER_HEDGE"], date(2030, 1, 1)) == 0.0
    assert multiplier(CATEGORIES["OTHER_HEDGE"], date(2032, 12, 31)) == 0.0
    assert multiplier(CATEGORIES["OTHER_HEDGE"], date(2033, 1, 1)) == 1.0


def test_no_multiplier_before_application() -> None:
    assert multiplier(CATEGORIES["REALIZED_VOL"], date(2026, 12, 31)) == 1.0


# --------------------------------------------------------------------------
# Add-on (Article 325u(3))
# --------------------------------------------------------------------------


def test_exotic_addon() -> None:
    # 2,000,000 * 1.0% = 20,000
    result = compute([row("EXOTIC", 2_000_000.0)])
    assert result.before_multiplier == pytest.approx(20_000.0)
    assert result.total == pytest.approx(20_000.0)


def test_other_addon() -> None:
    # 10,000,000 * 0.1% = 10,000
    result = compute([row("OTHER", 10_000_000.0)])
    assert result.total == pytest.approx(10_000.0)


def test_notionals_summed_within_category() -> None:
    # (1,000,000 + 3,000,000) * 1.0% = 40,000
    result = compute([row("EXOTIC", 1_000_000.0, "A"), row("EXOTIC", 3_000_000.0, "B")])
    (category,) = result.categories
    assert category.gross_notional == pytest.approx(4_000_000.0)
    assert category.addon == pytest.approx(40_000.0)


def test_all_categories_in_transition() -> None:
    # EXOTIC 4e6*1 % = 40,000; OTHER 15e6*0.1% = 15,000; REALIZED_VOL 2e6*1 % = 20,000;
    # BERMUDAN 3e6*0.1% = 3,000; CMS_SPREAD 1e6*0.1% = 1,000; EXOTIC_HEDGE 5e5*1 % = 5,000;
    # OTHER_HEDGE 7e5*0.1% = 700. Before: 84,700; after: 40,000 + 15,000 = 55,000.
    rows = [
        row("EXOTIC", 4_000_000.0),
        row("OTHER", 15_000_000.0),
        row("REALIZED_VOL", 2_000_000.0),
        row("BERMUDAN", 3_000_000.0),
        row("CMS_SPREAD", 1_000_000.0),
        row("EXOTIC_HEDGE", 500_000.0),
        row("OTHER_HEDGE", 700_000.0),
    ]
    result = compute(rows, date(2027, 1, 1))
    assert result.before_multiplier == pytest.approx(84_700.0)
    assert result.total == pytest.approx(55_000.0)
    assert [c.category for c in result.categories] == list(CATEGORIES)


def test_all_categories_after_2029() -> None:
    # 495p over: 55,000 + 20,000 + 3,000 + 1,000 = 79,000; hedges still exempt.
    rows = [
        row("EXOTIC", 4_000_000.0),
        row("OTHER", 15_000_000.0),
        row("REALIZED_VOL", 2_000_000.0),
        row("BERMUDAN", 3_000_000.0),
        row("CMS_SPREAD", 1_000_000.0),
        row("EXOTIC_HEDGE", 500_000.0),
        row("OTHER_HEDGE", 700_000.0),
    ]
    assert compute(rows, date(2030, 6, 30)).total == pytest.approx(79_000.0)
    assert compute(rows, date(2033, 1, 1)).total == pytest.approx(84_700.0)


def test_zero_multiplier_keeps_addon_before() -> None:
    (category,) = compute([row("CMS_SPREAD", 1_000_000.0)]).categories
    assert category.addon_before == pytest.approx(1_000.0)
    assert category.addon == 0.0


def test_zero_notional_accepted() -> None:
    result = compute([row("OTHER", 0.0)])
    assert result.categories[0].gross_notional == 0.0
    assert result.total == 0.0


def test_empty_input() -> None:
    result = compute([])
    assert result.categories == []
    assert result.total == 0.0


def test_negative_notional_refused() -> None:
    with pytest.raises(ValueError, match="negative"):
        compute([row("EXOTIC", -1.0)])


def test_unknown_category_refused() -> None:
    with pytest.raises(ValueError, match="unknown RRAO category"):
        compute([row("WEATHER", 1.0)])


# --------------------------------------------------------------------------
# Classification (Article 325u(2), (4), (4a); Article 495p)
# --------------------------------------------------------------------------


def test_classify_out_of_scope() -> None:
    assert classify(Instrument()) is None


@pytest.mark.parametrize(
    "excluded",
    [Instrument(exotic_underlying=True, listed=True), Instrument(exotic_underlying=True, centrally_clearable=True)],
)
def test_classify_article_325u_4_exclusions(excluded: Instrument) -> None:
    assert classify(excluded) is None


def test_classify_perfect_offset() -> None:
    assert classify(Instrument(non_replicable_payoff=True, perfectly_offset=True)) is None


def test_classify_single_reasons() -> None:
    assert classify(Instrument(exotic_underlying=True)) == "EXOTIC"
    assert classify(Instrument(non_replicable_payoff=True)) == "OTHER"
    assert classify(Instrument(realized_volatility_underlying=True)) == "REALIZED_VOL"
    assert classify(Instrument(bermudan_exercise=True)) == "BERMUDAN"
    assert classify(Instrument(cms_spread_option=True)) == "CMS_SPREAD"


def test_classify_495p_needs_no_other_reason() -> None:
    # Article 495p: "would not attract a residual risk add-on for other reasons".
    assert classify(Instrument(bermudan_exercise=True, non_replicable_payoff=True)) == "OTHER"
    assert classify(Instrument(bermudan_exercise=True, cms_spread_option=True)) == "OTHER"
    assert classify(Instrument(realized_volatility_underlying=True, bermudan_exercise=True)) == "EXOTIC"


def test_classify_exotic_wins_over_other() -> None:
    assert classify(Instrument(exotic_underlying=True, non_replicable_payoff=True)) == "EXOTIC"


def test_classify_point_b_i_needs_vega_and_curvature() -> None:
    assert classify(Instrument(non_replicable_payoff=True, subject_to_vega_and_curvature=False)) is None


def test_classify_actp() -> None:
    # Article 325u(2)(b)(ii): ACTP positions are in; ACTP hedges of Article 325(8) are not.
    assert classify(Instrument(actp_position=True)) == "OTHER"
    assert classify(Instrument(actp_position=True, actp_hedge=True)) is None


def test_classify_permitted_hedges() -> None:
    assert classify(Instrument(exotic_underlying=True, permitted_hedge=True)) == "EXOTIC_HEDGE"
    assert classify(Instrument(non_replicable_payoff=True, permitted_hedge=True)) == "OTHER_HEDGE"
    assert classify(Instrument(realized_volatility_underlying=True, permitted_hedge=True)) == "EXOTIC_HEDGE"
    assert classify(Instrument(permitted_hedge=True)) is None


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def test_read_skips_rejected_and_upper_cases(tmp_path: Path) -> None:
    _write_case(
        tmp_path / "c", [["Q0", " exotic ", "1000000"], ["Q1", "BAD", "1"], ["Q2", "OTHER", "-5"]], ["Q1", "Q2"]
    )
    rejected = read_rejected(tmp_path / "c" / "manifest.json")
    assert rejected == {"Q1", "Q2"}
    assert read_rrao(tmp_path / "c" / "rrao.csv", rejected) == [row("EXOTIC", 1_000_000.0, "Q0")]


def test_read_refuses_text_notional(tmp_path: Path) -> None:
    _write_case(tmp_path / "c", [["Q0", "EXOTIC", "abc"]], [])
    with pytest.raises(ValueError, match="not a number"):
        read_rrao(tmp_path / "c" / "rrao.csv", set())


def test_run_case_refuses_unlisted_negative(tmp_path: Path) -> None:
    _write_case(tmp_path / "c", [["Q0", "EXOTIC", "-1"]], [])
    with pytest.raises(ValueError, match="negative"):
        run_case(tmp_path / "c", tmp_path / "out.csv")


def test_main_writes_rows(tmp_path: Path) -> None:
    _write_case(tmp_path / "c", [["A", "OTHER", "10000000"], ["B", "BERMUDAN", "3000000"]], [])
    out = tmp_path / "out.csv"
    assert main([str(tmp_path / "c"), str(out)]) == 0
    with out.open(newline="", encoding="utf-8") as handle:
        records = list(csv.DictReader(handle))
    values = {(r["level"], r["name"], r["measure"]): float(r["value"]) for r in records}
    assert values[("rrao_category", "OTHER", "addon")] == pytest.approx(10_000.0)
    assert values[("rrao_category", "BERMUDAN", "addon_before")] == pytest.approx(3_000.0)
    assert values[("rrao_category", "BERMUDAN", "multiplier")] == 0.0
    assert values[("summary", "", "RRAO_BEFORE_MULTIPLIER")] == pytest.approx(13_000.0)
    assert values[("summary", "", "RRAO")] == pytest.approx(10_000.0)
    assert len(records) == 12


def test_main_as_of_and_usage(tmp_path: Path) -> None:
    _write_case(tmp_path / "c", [["A", "BERMUDAN", "3000000"]], [])
    out = tmp_path / "out.csv"
    assert main([str(tmp_path / "c"), str(out), "--as-of", "2030-01-01"]) == 0
    with out.open(newline="", encoding="utf-8") as handle:
        totals = {r["measure"]: float(r["value"]) for r in csv.DictReader(handle) if r["level"] == "summary"}
    assert totals["RRAO"] == pytest.approx(3_000.0)
    assert main([str(tmp_path / "c")]) == 2
