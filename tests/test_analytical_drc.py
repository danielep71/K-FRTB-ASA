# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical default risk charge (tests/analytical_drc.py).

Every expected value is worked out from the CRR text with literals: the gross
JTD of Article 325w(1), (2) and (5) with P&L = V_A - V_notional of Delegated
Regulation (EU) 2022/2257, Article 1(1), JTD = LGD * N + (MV - N); the LGD of
Article 325w(3) and (6); the offsetting and maturity scaling of Article
325x(1) to (4) and the derogation of Article 495q(a); the default risk weights
of Article 325y(1) and (2); WtS and the bucket charge of Article 325y(4) and
the simple sum of Article 325y(5).
"""

from __future__ import annotations

import csv
import json
from pathlib import Path

import pytest

from analytical_drc import (
    DrcRow,
    DrcSettings,
    bucket_result,
    compute,
    effective_maturity,
    gross_jtd,
    hedge_benefit_ratio,
    main,
    net_jtd,
    obligor_quality,
    obligor_results,
    read_drc_settings,
    run_case,
    scaled_jtd,
)

DEFAULT = DrcSettings()
ANY_MATURITY = DrcSettings(equity_any_maturity=True)


def row(
    obligor: str = "A",
    notional: float = 1_000_000.0,
    market_value: float | None = None,
    *,
    seniority: str = "SENIOR",
    quality: str = "CQS3",
    bucket: str = "CORP",
    maturity: float | None = 1.0,
    lgd: float | None = None,
    id: str = "R",
) -> DrcRow:
    """A DRC row; the market value defaults to the notional."""
    return DrcRow(
        id=id,
        obligor=obligor,
        bucket=bucket,
        credit_quality=quality,
        seniority=seniority,
        notional=notional,
        market_value=notional if market_value is None else market_value,
        maturity=maturity,
        lgd=lgd,
    )


# --------------------------------------------------------------------------
# Gross JTD: Article 325w and Delegated Regulation (EU) 2022/2257
# --------------------------------------------------------------------------


def test_senior_long_at_par() -> None:
    # 0.75 * 1,000,000 + (1,000,000 - 1,000,000) = 750,000
    assert gross_jtd(row()) == pytest.approx(750_000.0)


def test_non_senior_long_with_loss() -> None:
    # 1.00 * 1,000,000 + (950,000 - 1,000,000) = 950,000
    assert gross_jtd(row(market_value=950_000.0, seniority="NON_SENIOR")) == pytest.approx(950_000.0)


def test_senior_long_with_gain() -> None:
    # 0.75 * 1,000,000 + (1,020,000 - 1,000,000) = 770,000
    assert gross_jtd(row(market_value=1_020_000.0)) == pytest.approx(770_000.0)


def test_covered_bond_long() -> None:
    # 0.25 * 1,000,000 + 0 = 250,000
    assert gross_jtd(row(seniority="COVERED")) == pytest.approx(250_000.0)


def test_equity_long() -> None:
    # 325w(5)-(6): 1.00 * 800,000 + (800,000 - 800,000) = 800,000
    assert gross_jtd(row(notional=800_000.0, seniority="EQUITY")) == pytest.approx(800_000.0)


def test_equity_long_below_cost() -> None:
    # V = notional 100,000, MV 80,000: 1.00 * 100,000 + (80,000 - 100,000) = 80,000, the loss on default
    assert gross_jtd(row(notional=100_000.0, market_value=80_000.0, seniority="EQUITY")) == pytest.approx(80_000.0)


def test_long_floored_at_zero() -> None:
    # 0.75 * 1,000,000 + (200,000 - 1,000,000) = -50,000 -> max(-50,000; 0) = 0
    assert gross_jtd(row(market_value=200_000.0)) == 0.0


def test_senior_short_at_par() -> None:
    # 325w(2): 0.75 * (-1,000,000) + (-1,000,000 - (-1,000,000)) = -750,000
    assert gross_jtd(row(notional=-1_000_000.0)) == pytest.approx(-750_000.0)


def test_short_below_par() -> None:
    # short sold at 90: 0.75 * (-100) + (-90 - (-100)) = -75 + 10 = -65 (a gain of 90 - 25 on default)
    assert gross_jtd(row(notional=-100.0, market_value=-90.0)) == pytest.approx(-65.0)


def test_short_capped_at_zero() -> None:
    # 0.25 * (-100) + (-10 - (-100)) = -25 + 90 = 65 -> min(65; 0) = 0
    assert gross_jtd(row(notional=-100.0, market_value=-10.0, seniority="COVERED")) == 0.0


def test_defaulted_bond_jtd() -> None:
    # 0.75 * 1,000,000 + (300,000 - 1,000,000) = 50,000
    assert gross_jtd(row(market_value=300_000.0, quality="DEFAULTED")) == pytest.approx(50_000.0)


def test_lgd_override_long() -> None:
    # the row's LGD replaces 75 %: 0.4 * 2,000,000 = 800,000
    assert gross_jtd(row(notional=2_000_000.0, lgd=0.4)) == pytest.approx(800_000.0)


def test_lgd_override_short() -> None:
    # 0.9 * (-1,000,000) = -900,000
    assert gross_jtd(row(notional=-1_000_000.0, lgd=0.9)) == pytest.approx(-900_000.0)


def test_lgd_override_with_pnl() -> None:
    # 0.5 * 1,000,000 + (900,000 - 1,000,000) = 400,000
    assert gross_jtd(row(market_value=900_000.0, lgd=0.5, seniority="NON_SENIOR")) == pytest.approx(400_000.0)


def test_zero_notional_with_positive_value_is_long() -> None:
    # N = 0, MV = 5,000: 0.75 * 0 + (5,000 - 0) = 5,000, long
    assert gross_jtd(row(notional=0.0, market_value=5_000.0)) == pytest.approx(5_000.0)


# --------------------------------------------------------------------------
# Maturity: Article 325x(2) to (4) and Article 495q
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("maturity", "expected"),
    [
        (0.1, 0.25),  # floor of three months
        (0.6, 0.6),
        (4.0, 1.0),  # no scaling at one year or more
        (None, 1.0),  # no maturity: one year
    ],
)
def test_debt_maturity(maturity: float | None, expected: float) -> None:
    assert effective_maturity(row(maturity=maturity), DEFAULT) == pytest.approx(expected)


def test_scaled_jtd_below_floor() -> None:
    # 750,000 * max(0.1, 0.25) = 187,500
    assert scaled_jtd(row(maturity=0.1), DEFAULT) == pytest.approx(187_500.0)


def test_scaled_jtd_six_months_short() -> None:
    # -750,000 * 0.5 = -375,000
    assert scaled_jtd(row(notional=-1_000_000.0, maturity=0.5), DEFAULT) == pytest.approx(-375_000.0)


@pytest.mark.parametrize(("maturity", "expected"), [(0.25, 0.25), (1.0, 1.0), (2.0, 1.0), (None, 1.0), (0.1, 0.25)])
def test_cash_equity_allowed_maturities(maturity: float | None, expected: float) -> None:
    # Article 325x(4): three months or one year
    assert effective_maturity(row(seniority="EQUITY", maturity=maturity), DEFAULT) == pytest.approx(expected)


def test_cash_equity_six_months_refused_without_derogation() -> None:
    with pytest.raises(ValueError, match="325x"):
        effective_maturity(row(seniority="EQUITY", maturity=0.5), DEFAULT)


def test_cash_equity_six_months_with_derogation() -> None:
    # Article 495q(a): 800,000 * 0.5 = 400,000
    equity = row(notional=800_000.0, seniority="EQUITY", maturity=0.5)
    assert scaled_jtd(equity, ANY_MATURITY) == pytest.approx(400_000.0)


def test_derogation_keeps_floor_for_equity() -> None:
    # 0.05 years is floored to 0.25 under Article 325x(3)
    assert effective_maturity(row(seniority="EQUITY", maturity=0.05), ANY_MATURITY) == pytest.approx(0.25)


def test_debt_maturity_unaffected_by_equity_setting() -> None:
    assert effective_maturity(row(maturity=0.5), DEFAULT) == pytest.approx(0.5)


# --------------------------------------------------------------------------
# Net JTD: Article 325x(1) and (2)
# --------------------------------------------------------------------------


def test_net_same_seniority() -> None:
    # 750,000 - 300,000 = 450,000 long
    assert net_jtd([("SENIOR", 750_000.0), ("SENIOR", -300_000.0)]) == pytest.approx((450_000.0, 0.0))


def test_net_junior_short_offsets_senior_long() -> None:
    # short NON_SENIOR (lower) against long SENIOR: allowed; 750,000 - 1,000,000 -> short 250,000
    assert net_jtd([("SENIOR", 750_000.0), ("NON_SENIOR", -1_000_000.0)]) == pytest.approx((0.0, 250_000.0))


def test_net_senior_short_does_not_offset_equity_long() -> None:
    # short SENIOR is more senior than long EQUITY: no offset
    assert net_jtd([("EQUITY", 500_000.0), ("SENIOR", -750_000.0)]) == pytest.approx((500_000.0, 750_000.0))


def test_net_covered_short_does_not_offset_senior_long() -> None:
    # COVERED > SENIOR: no offset
    assert net_jtd([("SENIOR", 750_000.0), ("COVERED", -250_000.0)]) == pytest.approx((750_000.0, 250_000.0))


def test_net_equity_short_offsets_bond_long() -> None:
    # short EQUITY is the lowest: offsets the long NON_SENIOR; 1,000,000 - 400,000
    assert net_jtd([("NON_SENIOR", 1_000_000.0), ("EQUITY", -400_000.0)]) == pytest.approx((600_000.0, 0.0))


def test_net_ladder_largest_offset() -> None:
    # longs: SENIOR 2,250,000, EQUITY 500,000; shorts: SENIOR 600,000, NON_SENIOR 1,000,000.
    # SENIOR: pool 2,250,000 - 600,000 = 1,650,000; NON_SENIOR: 1,650,000 - 1,000,000 = 650,000;
    # EQUITY: 650,000 + 500,000 = 1,150,000 long, no short left
    amounts = [("SENIOR", 2_250_000.0), ("NON_SENIOR", -1_000_000.0), ("EQUITY", 500_000.0), ("SENIOR", -600_000.0)]
    assert net_jtd(amounts) == pytest.approx((1_150_000.0, 0.0))


def test_net_ladder_partial_block() -> None:
    # longs: COVERED 250, NON_SENIOR 100; shorts: SENIOR 300, EQUITY 50.
    # COVERED: pool 250; SENIOR: offset 250, short left 50; NON_SENIOR: pool 100; EQUITY: offset 50 -> pool 50.
    amounts = [("COVERED", 250.0), ("NON_SENIOR", 100.0), ("SENIOR", -300.0), ("EQUITY", -50.0)]
    assert net_jtd(amounts) == pytest.approx((50.0, 50.0))


def test_partial_offset_with_short_maturity() -> None:
    # Article 325x(2)(b): long 1y 750,000; short 0.5y -750,000 * 0.5 = -375,000 -> net long 375,000
    rows = [row(maturity=1.0), row(notional=-1_000_000.0, maturity=0.5)]
    [result] = obligor_results(rows, DEFAULT)
    assert (result.net_long, result.net_short) == pytest.approx((375_000.0, 0.0))


def test_obligor_names_compared_without_case() -> None:
    # "Acme" and "ACME " are one obligor: 750,000 - 750,000 = 0
    rows = [row(obligor="Acme"), row(obligor="ACME ", notional=-1_000_000.0)]
    [result] = obligor_results(rows, DEFAULT)
    assert result.obligor == "Acme"
    assert (result.net_long, result.net_short) == pytest.approx((0.0, 0.0))


def test_no_netting_across_obligors() -> None:
    # A long 750,000 and B short 750,000 stay separate
    result = compute([row("A"), row("B", notional=-1_000_000.0)], DEFAULT)
    flat = [amount for o in result.obligors for amount in (o.net_long, o.net_short)]
    assert flat == pytest.approx([750_000.0, 0.0, 0.0, 750_000.0])


def test_obligor_in_two_buckets_refused() -> None:
    with pytest.raises(ValueError, match="several buckets"):
        obligor_results([row(bucket="CORP"), row(bucket="SOV")], DEFAULT)


# --------------------------------------------------------------------------
# Risk weights: Article 325y(1), (2) and (6)
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("quality", "weight"),
    [
        ("CQS1", 0.005),
        ("CQS2", 0.03),
        ("CQS3", 0.06),
        ("CQS4", 0.15),
        ("CQS5", 0.30),
        ("CQS6", 0.50),
        ("UNRATED", 0.15),
        ("DEFAULTED", 1.0),
        ("ZERO_RW", 0.0),
    ],
)
def test_table_2_weights(quality: str, weight: float) -> None:
    [result] = obligor_results([row(quality=quality)], DEFAULT)
    assert result.risk_weight == pytest.approx(weight)


def test_two_qualities_take_the_worst() -> None:
    assert obligor_quality(["CQS2", "CQS4", "CQS3"]) == "CQS4"


def test_two_qualities_tie_takes_the_first() -> None:
    # UNRATED and CQS4 are both 15 %: the first written is kept
    assert obligor_quality(["UNRATED", "CQS4"]) == "UNRATED"


def test_unknown_quality_refused() -> None:
    with pytest.raises(ValueError, match="credit quality"):
        obligor_results([row(quality="AAA")], DEFAULT)


# --------------------------------------------------------------------------
# Buckets and total: Article 325y(3) to (5)
# --------------------------------------------------------------------------


def test_hedge_benefit_ratio() -> None:
    # 3,800,000 / (3,800,000 + 1,500,000) = 38 / 53
    assert hedge_benefit_ratio(3_800_000.0, 1_500_000.0) == pytest.approx(38.0 / 53.0)


def test_hedge_benefit_ratio_empty() -> None:
    assert hedge_benefit_ratio(0.0, 0.0) == 0.0


def test_bucket_floored_at_zero() -> None:
    # long CQS1 750,000 * 0.5 % = 3,750; short CQS6 750,000 * 50 % = 375,000; WtS = 0.5
    # 3,750 - 0.5 * 375,000 < 0 -> 0
    obligors = obligor_results([row("A", quality="CQS1"), row("B", notional=-1_000_000.0, quality="CQS6")], DEFAULT)
    result = bucket_result("CORP", obligors)
    assert result.hbr == pytest.approx(0.5)
    assert result.weighted_long == pytest.approx(3_750.0)
    assert result.weighted_short == pytest.approx(375_000.0)
    assert result.charge == 0.0


def test_zero_weight_obligor_counts_in_wts() -> None:
    # SOV: ZERO_RW long 3,750,000 (0 %), CQS3 long 1,500,000 (6 %), CQS2 short 750,000 (3 %)
    # WtS = 5,250,000 / 6,000,000 = 0.875; 90,000 - 0.875 * 22,500 = 70,312.5
    rows = [
        row("Z", 5_000_000.0, quality="ZERO_RW", bucket="SOV"),
        row("S3", 2_000_000.0, quality="CQS3", bucket="SOV"),
        row("S2", -1_000_000.0, quality="CQS2", bucket="SOV"),
    ]
    [bucket] = compute(rows, DEFAULT).buckets
    assert bucket.hbr == pytest.approx(0.875)
    assert bucket.charge == pytest.approx(70_312.5)


def test_every_weight_corporate_bucket() -> None:
    # longs (senior, at par): CQS1, CQS2, CQS4, CQS5, UNRATED at 750,000 each; DEFAULTED MV 300,000 -> 50,000
    # weighted long = 750,000 * (0.005 + 0.03 + 0.15 + 0.30 + 0.15) + 50,000 * 1 = 476,250 + 50,000 = 526,250
    # shorts: CQS3 and CQS6 at 750,000: weighted short = 750,000 * 0.56 = 420,000
    # WtS = 3,800,000 / 5,300,000; charge = 526,250 - 420,000 * 38 / 53 = 225,117.9245...
    rows = [
        row("C1", quality="CQS1"),
        row("C2", quality="CQS2"),
        row("C3", -1_000_000.0, quality="CQS3"),
        row("C4", quality="CQS4"),
        row("C5", quality="CQS5"),
        row("C6", -1_000_000.0, quality="CQS6"),
        row("CU", quality="UNRATED"),
        row("CD", market_value=300_000.0, quality="DEFAULTED"),
    ]
    [bucket] = compute(rows, DEFAULT).buckets
    assert bucket.net_long == pytest.approx(3_800_000.0)
    assert bucket.net_short == pytest.approx(1_500_000.0)
    assert bucket.weighted_long == pytest.approx(526_250.0)
    assert bucket.weighted_short == pytest.approx(420_000.0)
    assert bucket.charge == pytest.approx(526_250.0 - 420_000.0 * 38.0 / 53.0)


def test_total_is_simple_sum_of_buckets() -> None:
    # CORP: 750,000 * 6 % = 45,000; LGM: 2,250,000 * 0.5 % = 11,250; SOV short only -> 0
    # total = 45,000 + 11,250 + 0 = 56,250
    rows = [
        row("C", quality="CQS3"),
        row("L", 3_000_000.0, quality="CQS1", bucket="LGM"),
        row("S", -1_000_000.0, quality="CQS2", bucket="SOV"),
    ]
    result = compute(rows, DEFAULT)
    assert [b.bucket for b in result.buckets] == ["CORP", "SOV", "LGM"]
    assert [b.charge for b in result.buckets] == pytest.approx([45_000.0, 0.0, 11_250.0])
    assert result.total == pytest.approx(56_250.0)


def test_netting_case_charge() -> None:
    # long SENIOR 3,000,000 -> 2,250,000; short NON_SENIOR 1,000,000 -> -1,000,000; long EQUITY 500,000;
    # short SENIOR 800,000 -> -600,000; net long 1,150,000 (ladder above); 15 % -> 172,500
    rows = [
        row("N", 3_000_000.0, quality="CQS4"),
        row("N", -1_000_000.0, seniority="NON_SENIOR", quality="CQS4"),
        row("N", 500_000.0, seniority="EQUITY", quality="CQS4"),
        row("N", -800_000.0, quality="CQS4"),
    ]
    assert compute(rows, DEFAULT).total == pytest.approx(172_500.0)


def test_two_qualities_case_charge() -> None:
    # W: 1,500,000 - 375,000 = 1,125,000 at the worse CQS4 15 % = 168,750; X: 750,000 * 6 % = 45,000
    # WtS = 1 -> 213,750
    rows = [
        row("W", 2_000_000.0, quality="CQS2"),
        row("W", -500_000.0, quality="CQS4"),
        row("X", quality="CQS3"),
    ]
    result = compute(rows, DEFAULT)
    assert result.obligors[0].credit_quality == "CQS4"
    assert result.total == pytest.approx(213_750.0)


def test_maturity_case_charge() -> None:
    # 750,000 * (0.25 + 0.6 + 1 + 1) = 2,137,500; 30 % -> 641,250
    rows = [row(f"M{m}", quality="CQS5", maturity=m) for m in (0.1, 0.6, 4.0, None)]
    assert compute(rows, DEFAULT).total == pytest.approx(641_250.0)


def test_empty_portfolio() -> None:
    result = compute([], DEFAULT)
    assert result.buckets == []
    assert result.total == 0.0


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def _write_case(case: Path, rows: list[list[str]], any_maturity: str, rejected: list[str]) -> None:
    case.mkdir()
    with (case / "drc.csv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["id", "obligor", "bucket", "credit_quality", "seniority", "notional", "market_value",
                         "maturity", "lgd"])
        writer.writerows(rows)
    (case / "params.csv").write_text(
        f"settings,reporting_ccy,EUR\nsettings,drc_equity_any_maturity,{any_maturity}\n", encoding="utf-8"
    )
    (case / "manifest.json").write_text(json.dumps({"rejected": {"drc": rejected}}), encoding="utf-8")


def test_read_settings(tmp_path: Path) -> None:
    _write_case(tmp_path / "case", [], "TRUE", [])
    assert read_drc_settings(tmp_path / "case" / "params.csv") == ANY_MATURITY


def test_run_case_writes_rows(tmp_path: Path) -> None:
    # K2 is rejected and skipped; K0: equity, 800,000 * 0.5 (Article 495q(a)) = 400,000 at 6 % = 24,000;
    # K1: lowercase codes, blank maturity (1 year), LGD 0.5: 0.5 * 1,000,000 = 500,000 at 3 % = 15,000
    rows = [
        ["K0", "E", "CORP", "CQS3", "EQUITY", "800000", "800000", "0.5", ""],
        ["K1", "B", "corp", "cqs2", "senior", "1000000", "1000000", "", "0.5"],
        ["K2", "E", "SOV", "CQS1", "SENIOR", "1", "1", "1", ""],
    ]
    _write_case(tmp_path / "case", rows, "TRUE", ["K2"])
    out = tmp_path / "out.csv"
    assert main([str(tmp_path / "case"), str(out)]) == 0
    with out.open(newline="", encoding="utf-8") as handle:
        records = list(csv.reader(handle))
    assert records[0] == ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value",
                          "note"]
    assert records[1] == ["drc_obligor", "", "", "", "CORP", "E", "net_long_jtd", "400000.0", "CQS3"]
    charge = [r for r in records if r[0] == "drc_bucket" and r[6] == "charge"]
    assert charge == [["drc_bucket", "", "", "", "CORP", "", "charge", "39000.0", ""]]
    assert records[-1] == ["summary", "", "", "", "", "", "DRC_NONSEC", "39000.0", ""]


def test_run_case_refuses_equity_maturity_without_setting(tmp_path: Path) -> None:
    _write_case(tmp_path / "case", [["K0", "E", "CORP", "CQS3", "EQUITY", "1", "1", "0.5", ""]], "FALSE", [])
    with pytest.raises(ValueError):
        run_case(tmp_path / "case", tmp_path / "out.csv")


def test_main_usage() -> None:
    assert main([]) == 2
