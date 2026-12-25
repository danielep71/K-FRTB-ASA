# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical curvature calculation (tests/analytical_curvature.py).

Every expected value is worked out from the CRR text with literals:
K_b+ and K_b- of Article 325g(4) (Delegated Regulation (EU) 2021/424),
sqrt(max(0, sum max(CVR, 0)^2 + sum_{k != l} rho_kl CVR_k CVR_l psi)); the
choice of K_b and the tie rule of the same paragraph; the other-sector
buckets of paragraph 5; the risk class charge of paragraph 6 with S_b and
psi(S_b, S_c); the squared delta correlations of Article 325ay(5); the
scenarios of Article 325h(2) and the FX divisor of Article 325q(5) and (6).
CVR are positive for a loss.
"""

from __future__ import annotations

import csv
import json
from pathlib import Path

import pytest

from analytical_curvature import (
    CurvatureBucket,
    CurvatureClass,
    CurvatureRow,
    CurvatureSettings,
    compute,
    k_side,
    main,
    psi,
    read_curvature_settings,
    run_case,
    select_k,
    total_curvature,
)
from analytical_delta import Settings

DEFAULT = CurvatureSettings()


def _row(n: int, rc: str, bucket: str, qualifier: str, up: float, down: float, sub_type: str = "",
         ref: bool = False) -> CurvatureRow:
    return CurvatureRow(f"C{n}", rc, bucket, qualifier, sub_type, up, down, ref)


def _result(rows: list[CurvatureRow], rc: str, scenario: str = "MEDIUM",
            settings: CurvatureSettings = DEFAULT) -> CurvatureClass:
    for result in compute(rows, settings):
        if result.risk_class == rc and result.scenario == scenario:
            return result
    raise AssertionError("missing result")


def _capital(rows: list[CurvatureRow], rc: str, scenario: str = "MEDIUM",
             settings: CurvatureSettings = DEFAULT) -> float:
    return _result(rows, rc, scenario, settings).capital


def _bucket(rows: list[CurvatureRow], rc: str, label: str, scenario: str = "MEDIUM",
            settings: CurvatureSettings = DEFAULT) -> CurvatureBucket:
    for bucket in _result(rows, rc, scenario, settings).buckets:
        if bucket.label == label:
            return bucket
    raise AssertionError(f"missing bucket {label}")


# --------------------------------------------------------------------------
# psi, K_b+ / K_b- and the choice of K_b: Article 325g(4)
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("x", "y", "expected"),
    [(-1.0, -2.0, 0.0), (-1.0, 2.0, 1.0), (1.0, -2.0, 1.0), (0.0, -2.0, 1.0)],
)
def test_psi(x: float, y: float, expected: float) -> None:
    # psi = 0 only where both arguments are negative; zero is not negative.
    assert psi(x, y) == expected


def test_k_side_mixed_signs() -> None:
    # CVR = (100, -40, 30), rho = 25 %:
    # sum max(CVR, 0)^2 = 10000 + 900 = 10900;
    # pairs: 100 * -40 = -4000, 100 * 30 = 3000, -40 * 30 = -1200 (psi = 1),
    # sum = -2200, counted for (k, l) and (l, k): 2 * 0.25 * -2200 = -1100;
    # sqrt(9800) = 98.99494936611666.
    rho = [[1.0, 0.25, 0.25], [0.25, 1.0, 0.25], [0.25, 0.25, 1.0]]
    assert k_side([100.0, -40.0, 30.0], rho) == pytest.approx(98.99494936611666)


def test_k_side_psi_drops_two_negative_positions() -> None:
    # CVR = (-30, -40), rho = 50 %: no positive part, and psi(-30, -40) = 0, so
    # the cross term -30 * -40 = +1200 does not count: K = 0, not sqrt(1200).
    assert k_side([-30.0, -40.0], [[1.0, 0.5], [0.5, 1.0]]) == 0.0


def test_k_side_floor_at_zero() -> None:
    # CVR = (-50, -20, 10), rho = 50 %: 10^2 = 100; pairs -50 * -20 (psi 0),
    # -50 * 10 = -500, -20 * 10 = -200; 2 * 0.5 * -700 = -700;
    # max(0, 100 - 700) = 0.
    rho = [[1.0, 0.5, 0.5], [0.5, 1.0, 0.5], [0.5, 0.5, 1.0]]
    assert k_side([-50.0, -20.0, 10.0], rho) == 0.0


def test_select_k_upward_larger() -> None:
    assert select_k(5.0, 3.0, -100.0, 100.0) == (5.0, "UP", False)


def test_select_k_downward_larger() -> None:
    assert select_k(3.0, 5.0, 100.0, -100.0) == (5.0, "DOWN", False)


def test_select_k_tie_upward_sum_larger() -> None:
    # K+ = K- and sum CVR+ = -10 > sum CVR- = -20: K_b = K_b+.
    assert select_k(4.0, 4.0, -10.0, -20.0) == (4.0, "UP", True)


def test_select_k_tie_downward_sum_larger() -> None:
    assert select_k(4.0, 4.0, -20.0, -10.0) == (4.0, "DOWN", True)


def test_select_k_tie_equal_sums_is_downward() -> None:
    # "K_b-, otherwise": equal sums are not sum CVR+ > sum CVR-.
    assert select_k(0.0, 0.0, -5.0, -5.0) == (0.0, "DOWN", True)


# --------------------------------------------------------------------------
# K_b and S_b within a bucket
# --------------------------------------------------------------------------


def test_equity_within_bucket_downward() -> None:
    # Bucket 8: rho = 25 %^2 = 0.0625.
    # Up (-60000, 25000, -20000): 25000^2 = 6.25e8; pairs A-B -1.5e9, A-C psi 0,
    # B-C -5e8; 2 * 0.0625 * -2e9 = -2.5e8; K+ = sqrt(3.75e8) = 19364.9167.
    # Down (30000, -45000, -10000): 9e8; A-B -1.35e9, A-C -3e8, B-C psi 0;
    # 2 * 0.0625 * -1.65e9 = -2.0625e8; K- = sqrt(6.9375e8) = 26339.1344.
    # K_b = K-, S_b = 30000 - 45000 - 10000 = -25000.
    rows = [
        _row(1, "EQ", "8", "A", -60000.0, 30000.0),
        _row(2, "EQ", "8", "B", 25000.0, -45000.0),
        _row(3, "EQ", "8", "C", -20000.0, -10000.0),
    ]
    bucket = _bucket(rows, "EQ", "8")
    assert bucket.k_up == pytest.approx(19364.916731037083)
    assert bucket.k_down == pytest.approx(26339.134382131848)
    assert (bucket.k_b, bucket.side, bucket.s_b) == (bucket.k_down, "DOWN", -25000.0)
    assert _capital(rows, "EQ") == pytest.approx(26339.134382131848)


def test_equity_within_bucket_upward() -> None:
    # Bucket 5: rho = 0.0625. Up (300, 400): 90000 + 160000 + 2 * 0.0625 *
    # 120000 = 265000, K+ = 514.7815. Down (100, -50): 10000 + 2 * 0.0625 *
    # -5000 = 9375, K- = 96.8246. K_b = K+, S_b = 700.
    rows = [_row(1, "EQ", "5", "A", 300.0, 100.0), _row(2, "EQ", "5", "B", 400.0, -50.0)]
    bucket = _bucket(rows, "EQ", "5")
    assert bucket.k_down == pytest.approx(96.82458365518542)
    assert bucket.k_b == pytest.approx(514.78150704935)
    assert (bucket.side, bucket.s_b) == ("UP", 700.0)


def test_tie_in_a_bucket_follows_the_sums() -> None:
    # GIRR GBP: up -8000, down -10000: K+ = K- = 0; -8000 > -10000, so S_b
    # follows the upward side: -8000.
    bucket = _bucket([_row(1, "GIRR", "GBP", "", -8000.0, -10000.0)], "GIRR", "GBP")
    assert (bucket.k_b, bucket.side, bucket.tie, bucket.s_b) == (0.0, "UP", True, -8000.0)


def test_same_risk_factor_nets() -> None:
    # Two rows of issuer A in equity bucket 5 net: up 100 + 50 = 150.
    rows = [_row(1, "EQ", "5", "A", 100.0, 0.0), _row(2, "EQ", "5", "A", 50.0, 0.0)]
    assert _capital(rows, "EQ") == pytest.approx(150.0)


# --------------------------------------------------------------------------
# Intra-bucket correlations: squared delta correlations (Article 325ay(5))
# Two names with up = 100 each, down = 0: K = sqrt(20000 + 2 * rho * 10000).
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("bucket", "expected"),
    [
        ("2", 143.0034964607509),     # 325aq(2)(a): 15 %^2 = 0.0225 -> sqrt(20450)
        ("9", 141.81854603682834),    # 325aq(2)(c): 7,5 %^2 = 0.005625 -> sqrt(20112.5)
        ("10", 142.52192813739225),   # 325aq(2)(d): 12,5 %^2 = 0.015625 -> sqrt(20312.5)
        ("12", 181.10770276274835),   # 325aq(2)(e): 80 %^2 = 0.64 -> sqrt(32800)
    ],
)
def test_equity_name_correlation(bucket: str, expected: float) -> None:
    rows = [_row(1, "EQ", bucket, "A", 100.0, 0.0), _row(2, "EQ", bucket, "B", 100.0, 0.0)]
    assert _capital(rows, "EQ") == pytest.approx(expected)


def test_equity_repo_has_no_curvature() -> None:
    with pytest.raises(ValueError, match="325o"):
        compute([_row(1, "EQ", "5", "A", 1.0, 1.0, "REPO")], DEFAULT)


@pytest.mark.parametrize(
    ("bucket", "expected"),
    [
        ("4", 149.83324063771698),    # 325ai(1): 35 %^2 = 0.1225 -> sqrt(22450)
        ("19", 181.10770276274835),   # 325ai(1) (CRR3), index bucket: 80 %^2 -> sqrt(32800)
    ],
)
def test_csr_name_correlation(bucket: str, expected: float) -> None:
    rows = [_row(1, "CSR_NS", bucket, "X", 100.0, 0.0), _row(2, "CSR_NS", bucket, "Y", 100.0, 0.0)]
    assert _capital(rows, "CSR_NS") == pytest.approx(expected)


def test_csr_bond_and_cds_are_one_risk_factor() -> None:
    # Article 325m(4): bond and CDS curves of issuer X net: 100 + 50 = 150.
    rows = [_row(1, "CSR_NS", "4", "X", 100.0, 0.0, "BOND"), _row(2, "CSR_NS", "4", "X", 50.0, 0.0, "CDS")]
    assert _capital(rows, "CSR_NS") == pytest.approx(150.0)


def test_csr_bucket_10_sub_buckets_share_a_bucket() -> None:
    # 10A and 10B are bucket 10: two issuers at 35 %^2 -> sqrt(22450).
    rows = [_row(1, "CSR_NS", "10A", "X", 100.0, 0.0), _row(2, "CSR_NS", "10B", "Y", 100.0, 0.0)]
    result = _result(rows, "CSR_NS")
    assert [b.label for b in result.buckets] == ["10A+10B"]
    assert result.capital == pytest.approx(149.83324063771698)


def test_csr_one_issuer_under_two_labels_of_bucket_10_nets() -> None:
    # Article 325g(1) and (2): issuer X under 10 and 10A is one risk factor of bucket 10, so
    # 100 - 50 = 50 net upward, 0 downward: K_b = 50, the capital 50 (not 100 - 50 kept apart: 100).
    rows = [_row(1, "CSR_NS", "10", "X", 100.0, 0.0), _row(2, "CSR_NS", "10A", "X", -50.0, 0.0)]
    result = _result(rows, "CSR_NS")
    assert [b.label for b in result.buckets] == ["10+10A"]
    assert result.capital == pytest.approx(50.0)


def test_ctp_name_correlation() -> None:
    # Article 325al(1) -> 325ai(1): 35 %^2 -> sqrt(22450).
    rows = [_row(1, "CSR_SEC_CTP", "4", "U1", 100.0, 0.0), _row(2, "CSR_SEC_CTP", "4", "U2", 100.0, 0.0)]
    assert _capital(rows, "CSR_SEC_CTP") == pytest.approx(149.83324063771698)


def test_nctp_tranche_correlation() -> None:
    # Article 325an(1): 40 %^2 = 0.16 -> sqrt(20000 + 3200) = sqrt(23200).
    rows = [_row(1, "CSR_SEC_NCTP", "1", "T1", 100.0, 0.0), _row(2, "CSR_SEC_NCTP", "1", "T2", 100.0, 0.0)]
    assert _capital(rows, "CSR_SEC_NCTP") == pytest.approx(152.31546211727817)


def test_commodity_correlation() -> None:
    # Article 325at(3), Table 10, bucket 2: 95 %^2 = 0.9025 -> sqrt(38050).
    rows = [_row(1, "COM", "2", "BRENT", 100.0, 0.0), _row(2, "COM", "2", "WTI", 100.0, 0.0)]
    assert _capital(rows, "COM") == pytest.approx(195.0640920313116)


def test_commodity_delivery_locations_net() -> None:
    # Article 325p(4): no distinction by delivery location: 100 + 100 = 200.
    rows = [_row(1, "COM", "2", "BRENT", 100.0, 0.0, "ROTTERDAM"), _row(2, "COM", "2", "BRENT", 100.0, 0.0, "HOUSTON")]
    assert _capital(rows, "COM") == pytest.approx(200.0)


def test_commodity_bucket_11_is_not_an_other_bucket() -> None:
    # Bucket 11 is not listed in Article 325g(5): rho = 15 %^2 = 0.0225 ->
    # sqrt(20450), not the sum 200.
    rows = [_row(1, "COM", "11", "A", 100.0, 0.0), _row(2, "COM", "11", "B", 100.0, 0.0)]
    bucket = _bucket(rows, "COM", "11")
    assert not bucket.other
    assert bucket.k_b == pytest.approx(143.0034964607509)


def test_girr_one_risk_factor_per_currency() -> None:
    # Article 325l(9): the curves of a currency net into one position:
    # up 100 + 50 = 150, down -10 - 20 = -30; K = 150, S = 150.
    rows = [_row(1, "GIRR", "EUR", "ESTR", 100.0, -10.0), _row(2, "GIRR", "EUR", "EURIBOR", 50.0, -20.0)]
    bucket = _bucket(rows, "GIRR", "EUR")
    assert (bucket.k_b, bucket.s_b) == (150.0, 150.0)


def test_girr_inflation_has_no_curvature() -> None:
    with pytest.raises(ValueError, match="325l"):
        compute([_row(1, "GIRR", "EUR", "", 1.0, 1.0, "INFLATION")], DEFAULT)


def test_fx_reporting_currency_bucket_is_refused() -> None:
    with pytest.raises(ValueError, match="reporting currency"):
        compute([_row(1, "FX", "EUR", "", 1.0, 1.0)], DEFAULT)


def test_fx_offshore_currency_maps_to_onshore() -> None:
    # Article 325q(4): CNH and CNY are one bucket: 100 + 50 = 150.
    rows = [_row(1, "FX", "CNH", "", 100.0, 0.0), _row(2, "FX", "CNY", "", 50.0, 0.0)]
    result = _result(rows, "FX")
    assert [b.label for b in result.buckets] == ["CNY"]
    assert result.capital == pytest.approx(150.0)


# --------------------------------------------------------------------------
# Across buckets: squared gamma, psi(S_b, S_c), the floor (Article 325g(6))
# Two buckets with up = 100 and 200, down = 0: sqrt(50000 + 2 * g * 20000).
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("rc", "b", "c", "expected"),
    [
        ("GIRR", "EUR", "USD", 244.94897427831782),     # 325ag(1): 50 %^2 = 0.25 -> sqrt(60000)
        ("GIRR", "EUR", "DKK", 274.9545416973504),      # 325ag(2): 80 %^2 = 0.64 -> sqrt(75600)
        ("CSR_NS", "1", "4", 224.4994432064365),        # 325aj: 1 * 10 % -> 0.01 -> sqrt(50400)
        ("CSR_NS", "4", "13", 244.94897427831782),      # 325aj: 50 % * 1 -> 0.25 -> sqrt(60000)
        ("CSR_SEC_CTP", "4", "13", 244.94897427831782), # 325al(2) -> 325aj: as above
        ("CSR_SEC_NCTP", "1", "2", 223.60679774997897), # 325ao(1): 0 -> sqrt(50000)
        ("EQ", "1", "5", 225.61028345356956),           # 325ar(a): 15 %^2 -> sqrt(50900)
        ("EQ", "12", "13", 269.2582403567252),          # 325ar(c): 75 %^2 -> sqrt(72500)
        ("EQ", "5", "12", 241.039415863879),            # 325ar(d): 45 %^2 -> sqrt(58100)
        ("EQ", "5", "11", 223.60679774997897),          # 325ar(b): 0 -> sqrt(50000)
        ("COM", "1", "2", 227.15633383201094),          # 325au(a): 20 %^2 -> sqrt(51600)
        ("FX", "USD", "GBP", 253.7715508089904),        # 325aw: 60 %^2 -> sqrt(64400)
    ],
)
def test_cross_bucket_correlation(rc: str, b: str, c: str, expected: float) -> None:
    rows = [_row(1, rc, b, "N1", 100.0, 0.0), _row(2, rc, c, "N2", 200.0, 0.0)]
    assert _capital(rows, rc) == pytest.approx(expected)


def test_psi_drops_two_negative_s_b() -> None:
    # EUR: up -100, down -200 -> K = 0, S = -100 (tie, -100 > -200).
    # USD: up -300, down -400 -> K = 0, S = -300.
    # GBP: up 1000 -> K = 1000, S = 1000.
    # 1e6 + 2 * 0.25 * (-100 * 1000 - 300 * 1000) = 1e6 - 2e5 = 8e5; the pair
    # EUR-USD has psi = 0 (else +2 * 0.25 * 30000). sqrt(8e5) = 894.4272.
    rows = [
        _row(1, "GIRR", "EUR", "", -100.0, -200.0),
        _row(2, "GIRR", "USD", "", -300.0, -400.0),
        _row(3, "GIRR", "GBP", "", 1000.0, 0.0),
    ]
    assert _capital(rows, "GIRR") == pytest.approx(894.4271909999159)


def test_risk_class_floor_and_no_alternative_s_b() -> None:
    # EUR: K = S = 1000. USD: up -5000, down -6000 -> K = 0, S = -5000.
    # 1e6 + 2 * 0.25 * 1000 * -5000 = -1.5e6 -> floored at 0. Article 325g(6)
    # has no alternative S_b (which would clip S_USD to 0 and give 1000).
    rows = [_row(1, "GIRR", "EUR", "", 1000.0, 0.0), _row(2, "GIRR", "USD", "", -5000.0, -6000.0)]
    result = _result(rows, "GIRR")
    assert result.capital == 0.0
    assert result.floored
    assert [b.s_b for b in result.buckets] == [1000.0, -5000.0]


# --------------------------------------------------------------------------
# Scenarios: Article 325h(2) on the squared correlations
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("scenario", "expected"),
    [
        ("MEDIUM", 145.7737973711325),   # 0.0625 -> sqrt(20000 + 1250)
        ("HIGH", 146.84175155588414),    # 1.25 * 0.0625 = 0.078125 -> sqrt(21562.5)
        ("LOW", 144.6979612848778),      # max(2 * 0.0625 - 1, 0.75 * 0.0625) = 0.046875 -> sqrt(20937.5)
    ],
)
def test_scenario_on_squared_intra_bucket_correlation(scenario: str, expected: float) -> None:
    # Equity bucket 5, rho = 25 %^2. Squaring the HIGH delta correlation
    # instead would give (1.25 * 0.25)^2 = 0.0977, not 0.078125.
    rows = [_row(1, "EQ", "5", "A", 100.0, 0.0), _row(2, "EQ", "5", "B", 100.0, 0.0)]
    assert _capital(rows, "EQ", scenario) == pytest.approx(expected)


def test_scenario_high_cap_and_low_linear_branch() -> None:
    # Commodity bucket 2, rho = 0.9025: HIGH min(1.128125, 1) = 1 -> K = 200;
    # LOW max(2 * 0.9025 - 1, 0.75 * 0.9025) = max(0.805, 0.676875) = 0.805
    # -> sqrt(20000 + 16100) = sqrt(36100) = 190.
    rows = [_row(1, "COM", "2", "BRENT", 100.0, 0.0), _row(2, "COM", "2", "WTI", 100.0, 0.0)]
    assert _capital(rows, "COM", "HIGH") == pytest.approx(200.0)
    assert _capital(rows, "COM", "LOW") == pytest.approx(190.0)


def test_scenario_on_squared_cross_bucket_correlation() -> None:
    # GIRR EUR 100, USD 200, gamma = 0.25: HIGH 0.3125 -> sqrt(50000 + 12500)
    # = 250; LOW max(-0.5, 0.1875) = 0.1875 -> sqrt(57500).
    rows = [_row(1, "GIRR", "EUR", "", 100.0, 0.0), _row(2, "GIRR", "USD", "", 200.0, 0.0)]
    assert _capital(rows, "GIRR", "HIGH") == pytest.approx(250.0)
    assert _capital(rows, "GIRR", "LOW") == pytest.approx(239.79157616563597)


def test_scenario_high_cross_bucket_erm2() -> None:
    # EUR-DKK gamma 0.64, HIGH 0.8 -> sqrt(50000 + 32000) = sqrt(82000).
    rows = [_row(1, "GIRR", "EUR", "", 100.0, 0.0), _row(2, "GIRR", "DKK", "", 200.0, 0.0)]
    assert _capital(rows, "GIRR", "HIGH") == pytest.approx(286.35642126552705)


# --------------------------------------------------------------------------
# Other-sector buckets: Article 325g(5); bucket 25 outside (325ao(2))
# --------------------------------------------------------------------------


def test_csr_bucket_18_sums_positive_positions() -> None:
    # Up (100, -30, 20): positive sum 120; down (-50, 80, 10): 90.
    # K_b = 120 (UP), S_b = 100 - 30 + 20 = 90.
    rows = [
        _row(1, "CSR_NS", "18", "A", 100.0, -50.0),
        _row(2, "CSR_NS", "18", "B", -30.0, 80.0),
        _row(3, "CSR_NS", "18", "C", 20.0, 10.0),
    ]
    bucket = _bucket(rows, "CSR_NS", "18")
    assert bucket.other
    assert (bucket.k_b, bucket.side, bucket.s_b) == (120.0, "UP", 90.0)


def test_csr_bucket_18_has_no_correlation_and_zero_gamma() -> None:
    # Bucket 18: 100 + 100 = 200 (not sqrt(22450)); bucket 4: 100; gamma
    # (sector) = 0 -> sqrt(40000 + 10000) = sqrt(50000).
    rows = [
        _row(1, "CSR_NS", "18", "A", 100.0, 0.0),
        _row(2, "CSR_NS", "18", "B", 100.0, 0.0),
        _row(3, "CSR_NS", "4", "C", 100.0, 0.0),
    ]
    assert _bucket(rows, "CSR_NS", "18").k_b == 200.0
    assert _capital(rows, "CSR_NS") == pytest.approx(223.60679774997897)


def test_equity_bucket_11_downward() -> None:
    # Up (-10, 30): 30; down (40, 25): 65. K_b = 65 (DOWN), S_b = 65.
    rows = [_row(1, "EQ", "11", "A", -10.0, 40.0), _row(2, "EQ", "11", "B", 30.0, 25.0)]
    bucket = _bucket(rows, "EQ", "11")
    assert (bucket.other, bucket.k_b, bucket.side, bucket.s_b) == (True, 65.0, "DOWN", 65.0)


def test_ctp_bucket_18_tie() -> None:
    # Up (50, -20): 50; down (30, 20): 50: a tie; sum up 30 < sum down 50,
    # so the downward side: K_b = 50, S_b = 50.
    rows = [_row(1, "CSR_SEC_CTP", "18", "A", 50.0, 30.0), _row(2, "CSR_SEC_CTP", "18", "B", -20.0, 20.0)]
    bucket = _bucket(rows, "CSR_SEC_CTP", "18")
    assert (bucket.other, bucket.tie, bucket.side, bucket.k_b, bucket.s_b) == (True, True, "DOWN", 50.0, 50.0)


def test_nctp_bucket_25_outside_the_square_root() -> None:
    # Bucket 1: 300; bucket 25: 100 + 50 = 150, added outside: 450.
    rows = [
        _row(1, "CSR_SEC_NCTP", "1", "T1", 300.0, 0.0),
        _row(2, "CSR_SEC_NCTP", "25", "T2", 100.0, 0.0),
        _row(3, "CSR_SEC_NCTP", "25", "T3", 50.0, 0.0),
    ]
    assert _bucket(rows, "CSR_SEC_NCTP", "25").outside
    assert _capital(rows, "CSR_SEC_NCTP") == pytest.approx(450.0)
    # csr_sec_other_added FALSE: inside, gamma 0: sqrt(90000 + 22500).
    inside = CurvatureSettings(base=Settings(csr_sec_other_added=False))
    assert _capital(rows, "CSR_SEC_NCTP", settings=inside) == pytest.approx(335.4101966249685)


# --------------------------------------------------------------------------
# FX divisor: Article 325q(5) and (6)
# --------------------------------------------------------------------------


def _fx(settings: CurvatureSettings, ref: bool) -> float:
    return _capital([_row(1, "FX", "GBP", "GBP", 300.0, -60.0, ref=ref)], "FX", settings=settings)


def test_fx_divisor_off() -> None:
    assert _fx(DEFAULT, ref=False) == 300.0


def test_fx_divisor_on_cross_currency_underlying() -> None:
    # Article 325q(5): 300 / 1.5 = 200.
    assert _fx(CurvatureSettings(fx_divisor_on=True), ref=False) == pytest.approx(200.0)


def test_fx_divisor_on_skips_reporting_currency_underlying() -> None:
    assert _fx(CurvatureSettings(fx_divisor_on=True), ref=True) == 300.0


def test_fx_divisor_all_on_includes_reporting_currency() -> None:
    # Article 325q(6): every FX risk factor, 300 / 1.5 = 200, with or without
    # fx_curv_divisor_on.
    assert _fx(CurvatureSettings(fx_divisor_on=True, fx_divisor_all_on=True), ref=True) == pytest.approx(200.0)
    assert _fx(CurvatureSettings(fx_divisor_all_on=True), ref=False) == pytest.approx(200.0)


def test_fx_divisor_per_row_before_netting() -> None:
    # One bucket, a row referencing EUR (300) and a cross row (300 / 1.5 = 200):
    # net up 500. Three buckets of the case CURV-FX-DIVISOR shape:
    # USD 25000 (not divided), GBP 20000 / 1.5, JPY 10000 / 1.5 (up) ->
    # 6.25e8 + 1.7778e8 + 0.4444e8 + 2 * 0.36 * (3.3333e8 + 1.6667e8 + 0.8889e8)
    # = 12.7122e8 -> 35654.20.
    on = CurvatureSettings(fx_divisor_on=True)
    rows = [_row(1, "FX", "GBP", "", 300.0, 0.0, ref=True), _row(2, "FX", "GBP", "", 300.0, 0.0)]
    assert _capital(rows, "FX", settings=on) == pytest.approx(500.0)
    case = [
        _row(3, "FX", "USD", "USD", -40000.0, 25000.0, ref=True),
        _row(4, "FX", "GBP", "GBP", -30000.0, 20000.0),
        _row(5, "FX", "JPY", "JPY", 10000.0, -15000.0),
    ]
    assert _capital(case, "FX", settings=on) == pytest.approx(35654.20342992145)


# --------------------------------------------------------------------------
# Risk classes present, total, input and output
# --------------------------------------------------------------------------


def test_only_present_risk_classes_and_total() -> None:
    # Article 325g(7): EQ 100 and COM 50 only; total 150.
    rows = [_row(1, "EQ", "5", "A", 100.0, 0.0), _row(2, "COM", "1", "COAL", 50.0, 0.0)]
    results = compute(rows, DEFAULT)
    assert sorted({r.risk_class for r in results}) == ["COM", "EQ"]
    assert len(results) == 6
    assert total_curvature(results, "MEDIUM") == pytest.approx(150.0)


def _write_case(case: Path, other_added: str = "TRUE") -> None:
    case.mkdir()
    (case / "curvature.csv").write_text(
        "id,risk_class,bucket,qualifier,sub_type,cvr_up,cvr_down,references_reporting_ccy\n"
        "R1,EQ,5,LISTED_A,,100.0,-20.0,FALSE\n"
        "R2,EQ,5,LISTED_B,,500.0,0.0,FALSE\n"
        "R3,GIRR,EUR,,INFLATION,10.0,10.0,FALSE\n"
        "R4,FX,USD,USD,,300.0,0.0,TRUE\n",
        encoding="utf-8",
    )
    (case / "params.csv").write_text(
        "section,key,value\n"
        "settings,reporting_ccy,EUR\n"
        "settings,fx_curv_divisor_on,TRUE\n"
        "settings,fx_curv_divisor_all_on,FALSE\n"
        f"settings,csr_sec_other_added,{other_added}\n"
        "settings,high_mult,1.25\n"
        "settings,low_mult,0.75\n",
        encoding="utf-8",
    )
    (case / "manifest.json").write_text(json.dumps({"rejected": {"curvature": ["R2", "R3"]}}), encoding="utf-8")


def test_read_settings(tmp_path: Path) -> None:
    _write_case(tmp_path / "case", other_added="FALSE")
    settings = read_curvature_settings(tmp_path / "case" / "params.csv")
    assert settings.fx_divisor_on and not settings.fx_divisor_all_on
    assert not settings.base.csr_sec_other_added
    assert settings.base.reporting_ccy == "EUR"


def test_cli_skips_rejected_rows_and_writes_csv(tmp_path: Path) -> None:
    # R2 and R3 are rejected (R3 would fail: inflation has no curvature).
    # EQ: R1 alone, K_b = 100 (UP), S_b = 100. FX USD references EUR, so the
    # divisor does not apply: 300.
    case = tmp_path / "case"
    _write_case(case)
    out = tmp_path / "out" / "curvature.csv"
    assert main([str(case), str(out)]) == 0
    with out.open(newline="", encoding="utf-8") as handle:
        records = list(csv.reader(handle))
    assert records[0] == ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value",
                          "note"]
    body = records[1:]
    # 2 classes * 3 scenarios * (1 capital + K_b, S_b and risk_factors of one bucket) = 24.
    assert len(body) == 24
    assert {r[2] for r in body} == {"CURVATURE"}
    values = {(r[1], r[3], r[4], r[6]): float(r[7]) for r in body}
    assert values[("EQ", "MEDIUM", "", "capital")] == 100.0
    assert values[("EQ", "LOW", "5", "K_b")] == 100.0
    assert values[("EQ", "HIGH", "5", "S_b")] == 100.0
    assert values[("FX", "MEDIUM", "USD", "K_b")] == 300.0
    assert values[("EQ", "LOW", "5", "risk_factors")] == 1.0
    notes = {(r[1], r[3], r[4], r[6]): r[8] for r in body}
    assert notes[("EQ", "MEDIUM", "5", "K_b")] == "UP"


def test_run_case_returns_results(tmp_path: Path) -> None:
    case = tmp_path / "case"
    _write_case(case)
    results = run_case(case, tmp_path / "x.csv")
    assert [(r.risk_class, r.scenario) for r in results] == [
        ("EQ", "LOW"), ("EQ", "MEDIUM"), ("EQ", "HIGH"), ("FX", "LOW"), ("FX", "MEDIUM"), ("FX", "HIGH"),
    ]


def test_cli_usage() -> None:
    assert main(["only-one"]) == 2
