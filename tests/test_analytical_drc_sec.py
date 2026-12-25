# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical securitization default risk charge (tests/analytical_drc_sec.py).

Every expected value is worked out from the CRR text with literals: the gross
JTD of Article 325z(1) and 325ac(2) (the market value); the maturity scaling
of Article 325x(2) and (3) through Article 325z(5) and 325ac(4)(a); the
offsetting of Article 325z(2) and 325ac(4); the weights of Article 325aa(1)
and 325ad(1) as replaced by Regulation (EU) 2024/1623; the cap of Article
325aa(3); the buckets of Article 325aa(4) and 325ad(2); WtS and DRC_b of
Article 325y(4), 325aa(6) and 325ad(3); and the totals of Article 325aa(7)
and 325ad(4).
"""

from __future__ import annotations

import csv
import json
from pathlib import Path

import pytest

from analytical_drc_sec import (
    NCTP_BUCKETS,
    GroupResult,
    SecRow,
    actp_total,
    bucket_result,
    cash_cap,
    compute,
    group_results,
    group_risk_weight,
    hedge_benefit_ratio,
    main,
    maturity_scale,
    net_jtd,
    parse_row,
    read_rejected,
    run_case,
    scaled_jtd,
)


def nctp(
    row_id: str,
    market_value: float,
    risk_weight: float = 0.2,
    pool: str = "P1",
    tranche: str = "A",
    bucket: str = "RMBS_EUROPE",
    maturity: float | None = 1.0,
    cash: bool = False,
) -> SecRow:
    return SecRow(
        id=row_id,
        portfolio="NCTP",
        pool=pool,
        tranche=tranche,
        bucket=bucket,
        product="TRANCHED",
        market_value=market_value,
        risk_weight=risk_weight,
        maturity=maturity,
        cash=cash,
    )


def ctp_tranche(
    row_id: str,
    market_value: float,
    risk_weight: float,
    pool: str = "IDX_S1",
    tranche: str = "0-3%",
    bucket: str = "IDX",
    maturity: float | None = 5.0,
    cash: bool = False,
) -> SecRow:
    return SecRow(
        id=row_id,
        portfolio="CTP",
        pool=pool,
        tranche=tranche,
        bucket=bucket,
        product="TRANCHED",
        market_value=market_value,
        risk_weight=risk_weight,
        maturity=maturity,
        cash=cash,
    )


def ctp_index(
    row_id: str, market_value: float, quality: str, pool: str = "IDX_S1", bucket: str = "IDX", maturity: float = 5.0
) -> SecRow:
    return SecRow(
        id=row_id,
        portfolio="CTP",
        pool=pool,
        tranche="",
        bucket=bucket,
        product="NON_TRANCHED",
        market_value=market_value,
        credit_quality=quality,
        maturity=maturity,
    )


def only_group(rows: list[SecRow]) -> GroupResult:
    groups = group_results(rows)
    assert len(groups) == 1
    return groups[0]


# --------------------------------------------------------------------------
# Buckets (Article 325aa(4))
# --------------------------------------------------------------------------


def test_nctp_has_45_buckets() -> None:
    # Article 325aa(4): 1 corporate bucket + 11 asset classes x 4 regions = 45.
    assert len(NCTP_BUCKETS) == 45
    assert len(set(NCTP_BUCKETS)) == 45
    assert NCTP_BUCKETS[0] == "CORPORATE"
    for code in ("RMBS_EUROPE", "AUTO_EUROPE", "CREDIT_CARDS_EUROPE", "SME_EUROPE", "OTHER_RETAIL_ASIA"):
        assert code in NCTP_BUCKETS


# --------------------------------------------------------------------------
# Gross JTD and maturity scaling (Article 325z(1), (5), Article 325x(2), (3))
# --------------------------------------------------------------------------


def test_maturity_scale_one_year_and_more() -> None:
    # min(max(M, 0.25), 1): 1 -> 1, 5 -> 1.
    assert maturity_scale(1.0) == 1.0
    assert maturity_scale(5.0) == 1.0


def test_maturity_scale_below_one_year() -> None:
    # 0.5 -> 0.5; 0.75 -> 0.75.
    assert maturity_scale(0.5) == 0.5
    assert maturity_scale(0.75) == 0.75


def test_maturity_scale_floor_three_months() -> None:
    # 0.1 -> floor 0.25; 0 -> 0.25.
    assert maturity_scale(0.1) == 0.25
    assert maturity_scale(0.0) == 0.25


def test_maturity_blank_is_one_year() -> None:
    assert maturity_scale(None) == 1.0


def test_gross_jtd_is_market_value() -> None:
    # Article 325z(1): JTD = MV = 1,000,000 with M = 2 -> 1,000,000.
    assert scaled_jtd(nctp("a", 1_000_000.0, maturity=2.0)) == 1_000_000.0


def test_gross_jtd_short_scaled() -> None:
    # -800,000 x 0.5 = -400,000.
    assert scaled_jtd(nctp("a", -800_000.0, maturity=0.5)) == -400_000.0


def test_gross_jtd_ctp_is_market_value() -> None:
    # Article 325ac(2): 300,000 x min(max(0.1, 0.25), 1) = 75,000.
    assert scaled_jtd(ctp_tranche("a", 300_000.0, 0.5, maturity=0.1)) == 75_000.0


# --------------------------------------------------------------------------
# Netting (Article 325z(2), Article 325ac(4)); scaling before netting
# --------------------------------------------------------------------------


def test_net_long_after_offset() -> None:
    # 3,000,000 (M 4 -> 1) - 1,000,000 x 0.5 = 2,500,000 net long.
    rows = [nctp("a", 3_000_000.0, maturity=4.0), nctp("b", -1_000_000.0, maturity=0.5)]
    assert net_jtd(rows) == (2_500_000.0, 0.0)


def test_net_short_after_offset() -> None:
    # 400,000 x 0.25 (M 0.2 floored) - 600,000 = -500,000: net short 500,000.
    rows = [nctp("a", 400_000.0, maturity=0.2), nctp("b", -600_000.0, maturity=3.0)]
    assert net_jtd(rows) == (0.0, 500_000.0)


def test_full_offset_is_zero() -> None:
    # 700,000 - 700,000 = 0.
    rows = [nctp("a", 700_000.0), nctp("b", -700_000.0)]
    assert net_jtd(rows) == (0.0, 0.0)


def test_no_offset_across_pools() -> None:
    # Article 325z(2): different pools, same tranche label: two groups, 1,000,000 long and 400,000 short.
    groups = group_results([nctp("a", 1_000_000.0, pool="P1"), nctp("b", -400_000.0, pool="P2")])
    assert [(g.net_long, g.net_short) for g in groups] == [(1_000_000.0, 0.0), (0.0, 400_000.0)]


def test_no_offset_across_tranches() -> None:
    # Article 325z(2): same pool, tranches A and B: two groups.
    groups = group_results([nctp("a", 1_000_000.0, tranche="A"), nctp("b", -400_000.0, tranche="B")])
    assert len(groups) == 2


def test_pool_and_tranche_compared_without_case() -> None:
    # "pool_x"/"a" and "POOL_X"/"A" are one group: 500,000 - 200,000 = 300,000.
    g = only_group(
        [nctp("a", 500_000.0, pool="pool_x", tranche="a"), nctp("b", -200_000.0, pool="POOL_X", tranche="A")]
    )
    assert g.net_long == 300_000.0
    assert g.pool == "pool_x"


def test_ctp_index_and_tranche_do_not_offset() -> None:
    # Article 325ac(4)(d): the untranched index and its 0-3% tranche are different groups.
    groups = group_results([ctp_tranche("a", 1_000_000.0, 0.5), ctp_index("b", -1_000_000.0, "CQS3")])
    assert len(groups) == 2


def test_ctp_different_series_do_not_offset() -> None:
    # Article 325ac(4)(d): series S1 and S2 of the same index family stay apart.
    groups = group_results(
        [ctp_tranche("a", 1_000_000.0, 0.5, pool="IDX_S1"), ctp_tranche("b", -1_000_000.0, 0.5, pool="IDX_S2")]
    )
    assert len(groups) == 2


def test_ctp_offset_across_maturities() -> None:
    # Article 325ac(4)(a): same index, series and tranche, maturities 5 and 0.5:
    # 1,000,000 - 600,000 x 0.5 = 700,000.
    g = only_group([ctp_tranche("a", 1_000_000.0, 0.5, maturity=5.0), ctp_tranche("b", -600_000.0, 0.5, maturity=0.5)])
    assert g.net_long == 700_000.0


# --------------------------------------------------------------------------
# Risk weights (Article 325aa(1), Article 325ad(1))
# --------------------------------------------------------------------------


def test_nctp_weight_is_8_percent_of_tranche_weight() -> None:
    # 0.08 x 0.25 = 0.02; weighted 1,000,000 x 0.02 = 20,000.
    g = only_group([nctp("a", 1_000_000.0, risk_weight=0.25)])
    assert g.risk_weight == pytest.approx(0.02)
    assert g.weighted == pytest.approx(20_000.0)


def test_nctp_weight_1250_percent() -> None:
    # 0.08 x 12.5 = 1.0; weighted 100,000.
    g = only_group([nctp("a", 100_000.0, risk_weight=12.5)])
    assert g.weighted == pytest.approx(100_000.0)


def test_ctp_tranched_weight_from_325aa1() -> None:
    # Article 325ad(1)(b) (CRR3): 0.08 x 0.7 = 0.056; 2,000,000 x 0.056 = 112,000.
    g = only_group([ctp_tranche("a", 2_000_000.0, 0.7)])
    assert g.risk_weight == pytest.approx(0.056)
    assert g.weighted == pytest.approx(112_000.0)


def test_ctp_non_tranched_weight_by_credit_quality() -> None:
    # Article 325ad(1)(a) (CRR3) with Article 325y(1) Table 2: CQS3 6 %; 3,000,000 x 0.06 = 180,000 short.
    g = only_group([ctp_index("a", -3_000_000.0, "CQS3")])
    assert g.risk_weight == 0.06
    assert g.net_short == 3_000_000.0
    assert g.weighted == pytest.approx(180_000.0)


@pytest.mark.parametrize(
    ("quality", "weight"),
    [
        ("CQS1", 0.005),
        ("CQS2", 0.03),
        ("CQS4", 0.15),
        ("CQS5", 0.30),
        ("CQS6", 0.50),
        ("UNRATED", 0.15),
        ("DEFAULTED", 1.0),
        ("ZERO_RW", 0.0),
    ],
)
def test_ctp_non_tranched_table_2(quality: str, weight: float) -> None:
    # Article 325y(1) Table 2 and Article 325y(2) (0 %).
    assert group_risk_weight([ctp_index("a", 1.0, quality)]) == weight


def test_group_with_two_weights_takes_highest() -> None:
    # Point (a): RW 0.2 and 0.4 -> 0.08 x 0.4 = 0.032; net 1,500,000 x 0.032 = 48,000.
    g = only_group([nctp("a", 1_000_000.0, risk_weight=0.2), nctp("b", 500_000.0, risk_weight=0.4)])
    assert g.risk_weight == pytest.approx(0.032)
    assert g.weighted == pytest.approx(48_000.0)


def test_non_tranched_group_with_two_qualities_takes_highest() -> None:
    # CQS2 3 % and CQS4 15 % -> 15 %; (400,000 + 100,000) x 0.15 = 75,000.
    g = only_group([ctp_index("a", 400_000.0, "CQS2"), ctp_index("b", 100_000.0, "CQS4")])
    assert g.weighted == pytest.approx(75_000.0)


# --------------------------------------------------------------------------
# Cash cap (Article 325aa(3))
# --------------------------------------------------------------------------


def test_cash_cap_binds() -> None:
    # RW 15 -> 0.08 x 15 = 1.2; 100,000 x 1.2 = 120,000 capped at fair value 100,000.
    g = only_group([nctp("a", 100_000.0, risk_weight=15.0, cash=True)])
    assert g.weighted == pytest.approx(100_000.0)
    assert g.capped


def test_cash_cap_not_binding() -> None:
    # RW 3 -> 0.24; 400,000 x 0.24 = 96,000 < 400,000.
    g = only_group([nctp("a", 400_000.0, risk_weight=3.0, cash=True)])
    assert g.weighted == pytest.approx(96_000.0)
    assert not g.capped


def test_cash_cap_is_fair_value_of_net_position() -> None:
    # All cash: 300,000 - 100,000 x 0.5 = 250,000 net; RW 20 -> 1.6 -> 400,000;
    # cap |300,000 - 100,000| = 200,000.
    rows = [
        nctp("a", 300_000.0, risk_weight=20.0, cash=True),
        nctp("b", -100_000.0, risk_weight=20.0, maturity=0.5, cash=True),
    ]
    assert cash_cap(rows) == 200_000.0
    assert only_group(rows).weighted == pytest.approx(200_000.0)


def test_cash_cap_net_short() -> None:
    # Short cash -50,000, RW 20 -> 1.6 x 50,000 = 80,000 capped at 50,000.
    g = only_group([nctp("a", -50_000.0, risk_weight=20.0, cash=True)])
    assert g.net_short == 50_000.0
    assert g.weighted == pytest.approx(50_000.0)


def test_mixed_cash_group_not_capped() -> None:
    # Point (b): cash 100,000 + non-cash 50,000 = 150,000; RW 15 -> 1.2 x 150,000 = 180,000, not capped.
    g = only_group([nctp("a", 100_000.0, risk_weight=15.0, cash=True), nctp("b", 50_000.0, risk_weight=15.0)])
    assert g.weighted == pytest.approx(180_000.0)
    assert not g.capped


def test_no_cash_cap_in_actp() -> None:
    # Point (c): ACTP cash 100,000, RW 15 -> 1.2 x 100,000 = 120,000, not capped.
    g = only_group([ctp_tranche("a", 100_000.0, 15.0, cash=True)])
    assert g.weighted == pytest.approx(120_000.0)


# --------------------------------------------------------------------------
# Bucket charge and NCTP total (Article 325aa(6), (7), Article 325y(4))
# --------------------------------------------------------------------------


def test_hedge_benefit_ratio() -> None:
    # 2.5 / (2.5 + 5.5) = 0.3125; both zero -> 0.
    assert hedge_benefit_ratio(2.5, 5.5) == 0.3125
    assert hedge_benefit_ratio(0.0, 0.0) == 0.0


def test_nctp_bucket_with_hedge() -> None:
    # Group 1 (P1/A): long 1,000,000, RW 0.5 -> 0.04 -> 40,000.
    # Group 2 (P2/A): short 1,000,000, RW 0.25 -> 0.02 -> 20,000.
    # WtS = 1/(1+1) = 0.5; DRC_b = 40,000 - 0.5 x 20,000 = 30,000.
    result = compute([nctp("a", 1_000_000.0, 0.5, pool="P1"), nctp("b", -1_000_000.0, 0.25, pool="P2")])
    bucket = result.buckets[0]
    assert bucket.hbr == 0.5
    assert bucket.charge == pytest.approx(30_000.0)
    assert result.total_nctp == pytest.approx(30_000.0)


def test_nctp_bucket_floored_at_zero() -> None:
    # Long 100,000 x 0.016 = 1,600; short 900,000 x 0.12 = 108,000; WtS 0.1;
    # 1,600 - 10,800 < 0 -> 0.
    result = compute([nctp("a", 100_000.0, 0.2, pool="P1"), nctp("b", -900_000.0, 1.5, pool="P2")])
    assert result.buckets[0].hbr == pytest.approx(0.1)
    assert result.buckets[0].charge == 0.0
    assert result.total_nctp == 0.0


def test_nctp_buckets_do_not_offset() -> None:
    # RMBS_EUROPE long 1,000,000 x 0.016 = 16,000; CMBS_ASIA short only -> 0.
    # Total = 16,000 + 0 (simple sum, Article 325aa(7)).
    result = compute([nctp("a", 1_000_000.0, 0.2), nctp("b", -1_000_000.0, 0.2, pool="P2", bucket="CMBS_ASIA")])
    assert [b.bucket for b in result.buckets] == ["RMBS_EUROPE", "CMBS_ASIA"]
    assert result.total_nctp == pytest.approx(16_000.0)


def test_nctp_case_not_actp() -> None:
    # The DRCSEC-NOT-ACTP rows, worked by hand:
    # AUTO: 3,000,000 - 1,000,000 x 0.5 = 2,500,000 x 0.02 = 50,000 (mixed cash, no cap);
    # CARDS: short 800,000 only -> 0; SME: 400,000 x 0.24 = 96,000; OTHER_RETAIL_ASIA: 600,000 x 0.048 = 28,800.
    # Total 50,000 + 0 + 96,000 + 28,800 = 174,800.
    rows = [
        nctp("Q01", 3_000_000.0, 0.25, "POOL_AUTO", "A", "AUTO_EUROPE", 4.0, True),
        nctp("Q02", -1_000_000.0, 0.25, "POOL_AUTO", "A", "AUTO_EUROPE", 0.5, False),
        nctp("Q03", -800_000.0, 1.5, "POOL_CARD", "M", "CREDIT_CARDS_EUROPE", 2.0, False),
        nctp("Q04", 400_000.0, 3.0, "POOL_SME", "B", "SME_EUROPE", 1.0, True),
        nctp("Q05", 600_000.0, 0.6, "POOL_RESID", "A", "OTHER_RETAIL_ASIA", 1.0, False),
    ]
    result = compute(rows)
    charges = {b.bucket: b.charge for b in result.buckets}
    assert charges["AUTO_EUROPE"] == pytest.approx(50_000.0)
    assert charges["CREDIT_CARDS_EUROPE"] == 0.0
    assert charges["SME_EUROPE"] == pytest.approx(96_000.0)
    assert charges["OTHER_RETAIL_ASIA"] == pytest.approx(28_800.0)
    assert result.total_nctp == pytest.approx(174_800.0)
    assert result.total_ctp == 0.0


# --------------------------------------------------------------------------
# ACTP (Article 325ad(2) to (4))
# --------------------------------------------------------------------------


def test_actp_total_formula() -> None:
    # Article 325ad(4): 55,750 + 0.5 x (-625) = 55,437.5.
    assert actp_total([55_750.0, -625.0]) == pytest.approx(55_437.5)


def test_actp_total_floored_at_zero() -> None:
    # 1,000 + 0.5 x (-3,000) = -500 -> 0.
    assert actp_total([1_000.0, -3_000.0]) == 0.0
    assert actp_total([]) == 0.0


def test_actp_bucket_charge_not_floored() -> None:
    # CRR3 Article 325ad(3): long 15,000, short 50,000, WtS 0.3125: 15,000 - 15,625 = -625.
    g_long = GroupResult("CTP", "I", "", "NON_TRANCHED", "IDX", 0.03, 500_000.0, 0.0, 15_000.0, False)
    g_short = GroupResult("CTP", "I", "10-15%", "TRANCHED", "IDX", 0.02, 0.0, 2_500_000.0, 50_000.0, False)
    bucket = bucket_result("CTP", "IDX", [g_long, g_short], hbr=0.3125)
    assert bucket.charge == pytest.approx(-625.0)


def test_actp_case() -> None:
    # The DRCSEC-ACTP rows, worked by hand:
    # EU tranche 2,000,000 x 0.056 = 112,000 long; EU index 3,000,000 x 0.06 = 180,000 short;
    # US tranche 2,500,000 x 0.02 = 50,000 short; US index 500,000 x 0.03 = 15,000 long.
    # WtS_ACTP = 2.5 / (2.5 + 5.5) = 0.3125 across the whole ACTP.
    # EU: 112,000 - 0.3125 x 180,000 = 55,750; US: 15,000 - 0.3125 x 50,000 = -625.
    # DRC_ACTP = 55,750 - 0.5 x 625 = 55,437.5.
    rows = [
        ctp_tranche("Q21", 2_000_000.0, 0.7, "INDEX_EU_S1", "3-7%", "INDEX_EU"),
        ctp_index("Q22", -3_000_000.0, "CQS3", "INDEX_EU_S1", "INDEX_EU"),
        ctp_tranche("Q23", -2_500_000.0, 0.25, "INDEX_US_S2", "10-15%", "INDEX_US"),
        ctp_index("Q24", 500_000.0, "CQS2", "INDEX_US_S2", "INDEX_US"),
    ]
    result = compute(rows)
    charges = {b.bucket: b.charge for b in result.buckets}
    assert all(b.hbr == 0.3125 for b in result.buckets)
    assert charges["INDEX_EU"] == pytest.approx(55_750.0)
    assert charges["INDEX_US"] == pytest.approx(-625.0)
    assert result.total_ctp == pytest.approx(55_437.5)
    assert result.total_nctp == 0.0


def test_actp_hbr_differs_from_bucket_ratio() -> None:
    # Bucket A only long 1,000,000 (RW 0.5 -> 0.04 -> 40,000); bucket B long 1,000,000 and short
    # 3,000,000 in two tranches (RW 0.5 -> 40,000 and 120,000).
    # WtS_ACTP = 2 / (2 + 3) = 0.4 (not B's own 0.25).
    # A: 40,000; B: 40,000 - 0.4 x 120,000 = -8,000; total 40,000 - 4,000 = 36,000.
    rows = [
        ctp_tranche("a", 1_000_000.0, 0.5, pool="A_S1", bucket="A"),
        ctp_tranche("b", 1_000_000.0, 0.5, pool="B_S1", tranche="0-3%", bucket="B"),
        ctp_tranche("c", -3_000_000.0, 0.5, pool="B_S1", tranche="3-7%", bucket="B"),
    ]
    result = compute(rows)
    charges = {b.bucket: b.charge for b in result.buckets}
    assert charges["A"] == pytest.approx(40_000.0)
    assert charges["B"] == pytest.approx(-8_000.0)
    assert result.total_ctp == pytest.approx(36_000.0)


def test_nctp_and_ctp_do_not_mix() -> None:
    # Article 325ab(1): no diversification; NCTP long 1,000,000 x 0.016 = 16,000; CTP short only:
    # WtS_ACTP = 0, DRC_b = 0 - 0 = 0 -> DRC_ACTP 0.
    result = compute([nctp("a", 1_000_000.0, 0.2), ctp_tranche("b", -1_000_000.0, 0.2)])
    assert result.total_nctp == pytest.approx(16_000.0)
    assert result.total_ctp == 0.0


# --------------------------------------------------------------------------
# Input errors
# --------------------------------------------------------------------------


def test_group_in_two_buckets_is_an_error() -> None:
    # Article 325aa(5): one bucket per securitization.
    with pytest.raises(ValueError, match="several buckets"):
        group_results([nctp("a", 1.0, bucket="RMBS_EUROPE"), nctp("b", 1.0, bucket="RMBS_ASIA")])


def test_unknown_nctp_bucket_is_an_error() -> None:
    with pytest.raises(ValueError, match="325aa"):
        group_results([nctp("a", 1.0, bucket="MOON")])


def test_non_tranched_outside_actp_is_an_error() -> None:
    row = SecRow("a", "NCTP", "P", "", "RMBS_EUROPE", "NON_TRANCHED", 1.0, credit_quality="CQS1")
    with pytest.raises(ValueError, match="tranched"):
        group_results([row])


def test_parse_row_defaults() -> None:
    # A blank product is TRANCHED, a blank maturity one year, a blank cash flag N; codes in any case.
    record = {
        "id": "x",
        "portfolio": "nctp",
        "pool": "P",
        "tranche": "A",
        "bucket": "rmbs_europe",
        "product": "",
        "risk_weight": "0.2",
        "credit_quality": "",
        "market_value": "10",
        "maturity": "",
        "cash": "",
    }
    row = parse_row(record)
    assert (row.portfolio, row.product, row.bucket, row.maturity, row.cash) == (
        "NCTP",
        "TRANCHED",
        "RMBS_EUROPE",
        None,
        False,
    )


# --------------------------------------------------------------------------
# Command line and files
# --------------------------------------------------------------------------


def test_run_case_skips_rejected_and_writes_rows(tmp_path: Path) -> None:
    # W0: 1,000,000 x 0.08 x 0.2 = 16,000; W1 is rejected.
    case = tmp_path / "case"
    case.mkdir()
    (case / "drc_sec.csv").write_text(
        "id,portfolio,pool,tranche,bucket,product,risk_weight,credit_quality,market_value,maturity,cash\n"
        "W0,NCTP,POOL_OK,A,RMBS_EUROPE,TRANCHED,0.2,,1000000.0,1.0,N\n"
        "W1,NCTP,POOL_OK,A,RMBS_EUROPE,TRANCHED,0.2,,9000000.0,1.0,N\n",
        encoding="utf-8",
    )
    (case / "manifest.json").write_text(json.dumps({"rejected": {"drc_sec": ["W1"]}}), encoding="utf-8")
    assert read_rejected(case / "manifest.json") == {"W1"}
    out = tmp_path / "out.csv"
    assert main([str(case), str(out)]) == 0
    with out.open(newline="", encoding="utf-8") as handle:
        records = list(csv.DictReader(handle))
    summary = {r["measure"]: float(r["value"]) for r in records if r["level"] == "summary"}
    assert summary["DRC_SEC_NCTP"] == pytest.approx(16_000.0)
    assert summary["DRC_SEC_CTP"] == 0.0
    group = {r["measure"]: float(r["value"]) for r in records if r["level"] == "drc_sec_group"}
    assert group["risk_weight"] == pytest.approx(0.016)
    assert group["weighted"] == pytest.approx(16_000.0)
    assert {r["name"] for r in records if r["level"] == "drc_sec_group"} == {"NCTP|POOL_OK|A|TRANCHED"}


def test_empty_case_has_both_summaries(tmp_path: Path) -> None:
    result = run_case(tmp_path, tmp_path / "out.csv")
    assert (result.total_nctp, result.total_ctp) == (0.0, 0.0)
    text = (tmp_path / "out.csv").read_text(encoding="utf-8")
    assert "DRC_SEC_NCTP,0.0" in text and "DRC_SEC_CTP,0.0" in text


def test_main_usage() -> None:
    assert main([]) == 2
