# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical vega calculation (tests/analytical_vega.py).

Every expected value is worked out from the CRR text with literals: the
vega risk weights of CRR3 Article 325ax(2), Table 1, against the former
formula min(55 % * sqrt(LH / 10); 100 %) with the liquidity horizons of
Table 11 (Delegated Regulation (EU) 2021/424); the correlations of Article
325ay, exp(-1 % * |T_k - T_l| / min(T_k; T_l)); WS = RW * s (Article
325f(6)), K_b (325f(7)), the risk class charge (325f(8)) and the scenarios
of Article 325h(2) with the low scenario of Delegated Regulation (EU)
2021/424.
"""

from __future__ import annotations

import csv
import json
import math
from pathlib import Path

import pytest

from analytical_delta import ClassResult, Settings
from analytical_vega import (
    GirrVega,
    VegaRow,
    VegaSettings,
    compute,
    liquidity_horizon_weight,
    main,
    maturity_correlation,
    read_vega_settings,
    run_case,
    vega_risk_weight,
    vega_risk_weights,
)

DEFAULT = VegaSettings()


def _row(n: int, rc: str, bucket: str, qualifier: str, sub_type: str, t: float | None, u: float | None,
         s: float) -> VegaRow:
    return VegaRow(f"V{n}", rc, bucket, qualifier, sub_type, t, u, s)


def _result(rows: list[VegaRow], rc: str, scenario: str = "MEDIUM", settings: VegaSettings = DEFAULT) -> ClassResult:
    for result in compute(rows, settings):
        if result.risk_class == rc and result.scenario == scenario:
            return result
    raise AssertionError("missing result")


def _capital(rows: list[VegaRow], rc: str, scenario: str = "MEDIUM", settings: VegaSettings = DEFAULT) -> float:
    return _result(rows, rc, scenario, settings).capital


def _two(a: float, b: float, rho: float) -> float:
    """sqrt(a^2 + b^2 + 2 rho a b), the K_b of two weighted sensitivities."""
    return math.sqrt(a * a + b * b + 2.0 * rho * a * b)


# --------------------------------------------------------------------------
# Risk weights: CRR3 Article 325ax(2), Table 1; LH of Table 11 (2021/424)
# --------------------------------------------------------------------------

# (risk class, bucket) -> (liquidity horizon in days, risk weight of Table 1)
TABLE: dict[tuple[str, str], tuple[float, float]] = {
    ("GIRR", "*"): (60.0, 1.00),
    ("CSR_NS", "*"): (120.0, 1.00),
    ("CSR_SEC_NCTP", "*"): (120.0, 1.00),
    ("CSR_SEC_CTP", "*"): (120.0, 1.00),
    ("COM", "*"): (120.0, 1.00),
    ("FX", "*"): (40.0, 1.00),
    **{("EQ", str(b)): (20.0, 0.7778) for b in range(1, 9)},
    ("EQ", "9"): (60.0, 1.00),
    ("EQ", "10"): (60.0, 1.00),
    ("EQ", "11"): (60.0, 1.00),
    ("EQ", "12"): (20.0, 0.7778),
    ("EQ", "13"): (20.0, 0.7778),
}


@pytest.mark.parametrize("key", sorted(TABLE))
def test_risk_weight_cell(key: tuple[str, str]) -> None:
    lh, expected = TABLE[key]
    # Former Article 325ax(3): min(0.55 * sqrt(LH) / sqrt(10), 1), rounded to
    # the two decimals of a percentage as Table 1 prints it.
    formula = min(0.55 * math.sqrt(lh) / math.sqrt(10.0), 1.0)
    assert round(formula, 4) == pytest.approx(expected)
    assert vega_risk_weights()[key] == pytest.approx(expected)


def test_risk_weight_table_is_complete() -> None:
    assert set(vega_risk_weights()) == set(TABLE)


def test_liquidity_horizon_formula_and_cap() -> None:
    # LH 20: 0.55 * sqrt(2) = 0.777817; LH 40: 0.55 * 2 = 1.10, capped at 1;
    # LH 60: 0.55 * sqrt(6) = 1.347, capped; LH 120: 1.905, capped.
    assert liquidity_horizon_weight(20.0) == pytest.approx(0.55 * 1.4142135623730951)
    assert liquidity_horizon_weight(40.0) == 1.0
    assert liquidity_horizon_weight(60.0) == 1.0
    assert liquidity_horizon_weight(120.0) == 1.0


# --------------------------------------------------------------------------
# Correlations: Article 325ay
# --------------------------------------------------------------------------


def test_option_maturity_correlation() -> None:
    # T = 1 and 5: exp(-0.01 * 4 / 1) = exp(-0.04) = 0.960789.
    # T = 0.5 and 10: exp(-0.01 * 9.5 / 0.5) = exp(-0.19) = 0.826959.
    assert maturity_correlation(1.0, 5.0) == pytest.approx(0.9607894391523232)
    assert maturity_correlation(10.0, 0.5) == pytest.approx(0.8269591339433623)
    assert maturity_correlation(3.0, 3.0) == 1.0


def test_girr_underlying_correlation() -> None:
    # Same option maturity 1, residual underlying maturities 3 and 10:
    # rho = 1 * exp(-0.01 * 7 / 3) = 0.976937.
    spec = GirrVega(DEFAULT)
    a = spec.factor(_row(1, "GIRR", "EUR", "", "", 1.0, 3.0, 1.0))
    b = spec.factor(_row(2, "GIRR", "EUR", "", "", 1.0, 10.0, 1.0))
    assert spec.rho(a, b) == pytest.approx(math.exp(-0.07 / 3.0))
    # Option 0.5 / underlying 1 against option 5 / underlying 10:
    # exp(-0.01 * 4.5 / 0.5) * exp(-0.01 * 9 / 1) = exp(-0.09) * exp(-0.09).
    c = spec.factor(_row(3, "GIRR", "EUR", "", "", 0.5, 1.0, 1.0))
    d = spec.factor(_row(4, "GIRR", "EUR", "", "", 5.0, 10.0, 1.0))
    assert spec.rho(c, d) == pytest.approx(math.exp(-0.18))


def test_correlation_cap_at_100_percent() -> None:
    # Within-bucket rho = exp(-0.01 * 2 / 3) = 0.993356 (same option maturity,
    # underlying 3 and 5). High scenario: min(1.25 * 0.993356, 1) = 1, so
    # K_b = |100 + 50| = 150. Medium: sqrt(100^2 + 50^2 + 2 * 0.993356 * 5000).
    rows = [_row(1, "GIRR", "USD", "", "", 1.0, 3.0, 100.0), _row(2, "GIRR", "USD", "", "", 1.0, 5.0, 50.0)]
    assert _capital(rows, "GIRR", "HIGH") == pytest.approx(150.0)
    assert _capital(rows, "GIRR") == pytest.approx(_two(100.0, 50.0, math.exp(-0.02 / 3.0)))
    spec = GirrVega(DEFAULT)
    a = spec.factor(rows[0])
    assert spec.rho(a, a) == 1.0


# --------------------------------------------------------------------------
# GIRR
# --------------------------------------------------------------------------


def test_girr_two_factor_bucket() -> None:
    # RW 100 %. (T 1, U 3, s 100) and (T 5, U 10, s -50):
    # rho = exp(-0.01 * 4 / 1) * exp(-0.01 * 7 / 3) = exp(-0.04 - 0.023333).
    rows = [_row(1, "GIRR", "EUR", "", "", 1.0, 3.0, 100.0), _row(2, "GIRR", "EUR", "", "", 5.0, 10.0, -50.0)]
    rho = math.exp(-0.04) * math.exp(-0.07 / 3.0)
    result = _result(rows, "GIRR")
    assert result.buckets[0].k_b == pytest.approx(_two(100.0, -50.0, rho))
    assert result.buckets[0].s_b == pytest.approx(50.0)
    assert result.capital == pytest.approx(_two(100.0, -50.0, rho))


def test_girr_curves_share_the_vega_risk_factor() -> None:
    # The qualifier of a yield row is not a vega dimension: 100 - 30 = 70.
    rows = [_row(1, "GIRR", "EUR", "ESTR", "", 1.0, 3.0, 100.0), _row(2, "GIRR", "EUR", "EURIBOR", "", 1.0, 3.0, -30.0)]
    assert _capital(rows, "GIRR") == pytest.approx(70.0)


def test_girr_inflation_vega() -> None:
    # Yield (T 1, U 1, 100) and inflation (T 1, 40): rho = 40 % * 1.
    rows = [_row(1, "GIRR", "EUR", "", "", 1.0, 1.0, 100.0), _row(2, "GIRR", "EUR", "HICP", "INFLATION", 1.0, None, 40.0)]
    assert _capital(rows, "GIRR") == pytest.approx(_two(100.0, 40.0, 0.40))
    # Inflation at T 3 against yield at T 1: 40 % * exp(-0.01 * 2 / 1).
    rows[1] = _row(2, "GIRR", "EUR", "HICP", "INFLATION", 3.0, None, 40.0)
    assert _capital(rows, "GIRR") == pytest.approx(_two(100.0, 40.0, 0.40 * math.exp(-0.02)))
    # Two inflation curves, one risk factor per currency (setting CURRENCY):
    # 40 - 15 = 25 at the same option maturity.
    rows = [_row(1, "GIRR", "EUR", "HICP", "INFLATION", 1.0, None, 40.0),
            _row(2, "GIRR", "EUR", "FRCPI", "INFLATION", 1.0, None, -15.0)]
    assert _capital(rows, "GIRR") == pytest.approx(25.0)


def test_girr_cross_currency_basis_vega() -> None:
    # XCCY against yield: 0 %, so sqrt(100^2 + 30^2).
    rows = [_row(1, "GIRR", "EUR", "", "", 1.0, 1.0, 100.0), _row(2, "GIRR", "EUR", "USD", "XCCY", 3.0, None, -30.0)]
    assert _capital(rows, "GIRR") == pytest.approx(math.sqrt(100.0**2 + 30.0**2))
    # Same basis (GBP over USD) at T 1 and T 3: exp(-0.01 * 2 / 1).
    rows = [_row(1, "GIRR", "GBP", "USD", "XCCY", 1.0, None, 60.0), _row(2, "GIRR", "GBP", "USD", "XCCY", 3.0, None, 20.0)]
    assert _capital(rows, "GIRR") == pytest.approx(_two(60.0, 20.0, math.exp(-0.02)))
    # Basis over EUR against basis over USD: 0 %.
    rows[1] = _row(2, "GIRR", "GBP", "EUR", "XCCY", 1.0, None, 20.0)
    assert _capital(rows, "GIRR") == pytest.approx(math.sqrt(60.0**2 + 20.0**2))


def test_girr_across_currencies() -> None:
    # EUR: 100, USD: -80 (one factor each). gamma 50 %:
    # sqrt(100^2 + 80^2 - 2 * 0.5 * 8000) = sqrt(8400). DKK/EUR: 80 %.
    rows = [_row(1, "GIRR", "EUR", "", "", 1.0, 1.0, 100.0), _row(2, "GIRR", "USD", "", "", 1.0, 1.0, -80.0)]
    assert _capital(rows, "GIRR") == pytest.approx(math.sqrt(8400.0))
    rows[1] = _row(2, "GIRR", "DKK", "", "", 1.0, 1.0, -80.0)
    assert _capital(rows, "GIRR") == pytest.approx(math.sqrt(100.0**2 + 80.0**2 - 2 * 0.8 * 8000.0))


def test_girr_total_underlying_reading() -> None:
    # TOTAL: T^U = U - T: (T 1, U 3) -> 2 and (T 1, U 5) -> 4:
    # rho = exp(-0.01 * 2 / 2) = exp(-0.01).
    settings = VegaSettings(underlying="TOTAL")
    rows = [_row(1, "GIRR", "USD", "", "", 1.0, 3.0, 100.0), _row(2, "GIRR", "USD", "", "", 1.0, 5.0, 50.0)]
    assert _capital(rows, "GIRR", settings=settings) == pytest.approx(_two(100.0, 50.0, math.exp(-0.01)))


# --------------------------------------------------------------------------
# Credit spread
# --------------------------------------------------------------------------


def test_csr_two_names() -> None:
    # Bucket 4, RW 100 %. Names A (T 1, 100) and B (T 3, -60):
    # rho = 35 % * exp(-0.01 * 2 / 1).
    rows = [_row(1, "CSR_NS", "4", "A", "", 1.0, None, 100.0), _row(2, "CSR_NS", "4", "B", "", 3.0, None, -60.0)]
    assert _capital(rows, "CSR_NS") == pytest.approx(_two(100.0, -60.0, 0.35 * math.exp(-0.02)))


def test_csr_bond_and_cds_net_and_index_names() -> None:
    # Article 325m(2): one risk factor per issuer and maturity: 100 - 30 = 70.
    rows = [_row(1, "CSR_NS", "5", "A", "BOND", 1.0, None, 100.0), _row(2, "CSR_NS", "5", "A", "CDS", 1.0, None, -30.0)]
    assert _capital(rows, "CSR_NS") == pytest.approx(70.0)
    # Index bucket 19: 80 % between names, same option maturity.
    rows = [_row(1, "CSR_NS", "19", "IDX1", "", 5.0, None, 50.0), _row(2, "CSR_NS", "19", "IDX2", "", 5.0, None, 50.0)]
    assert _capital(rows, "CSR_NS") == pytest.approx(_two(50.0, 50.0, 0.80))


def test_csr_bucket_10_is_one_bucket() -> None:
    # 10A and 10B both weigh 100 % for vega and aggregate as one bucket:
    # names X, Y, same maturity, rho 35 %.
    rows = [_row(1, "CSR_NS", "10A", "X", "", 1.0, None, 40.0), _row(2, "CSR_NS", "10B", "Y", "", 1.0, None, 30.0)]
    result = _result(rows, "CSR_NS")
    assert [b.label for b in result.buckets] == ["10A+10B"]
    assert result.capital == pytest.approx(_two(40.0, 30.0, 0.35))


def test_csr_other_sector_bucket() -> None:
    # Bucket 18: risk factors A@1 (100), B@3 (-60 + 20 = -40 after netting)
    # and A@3 (10), the same name at another maturity being another risk
    # factor: K_b = 100 + 40 + 10 = 150, S_b = 100 - 40 + 10 = 70.
    rows = [_row(1, "CSR_NS", "18", "A", "", 1.0, None, 100.0), _row(2, "CSR_NS", "18", "B", "", 3.0, None, -60.0),
            _row(3, "CSR_NS", "18", "B", "", 3.0, None, 20.0), _row(4, "CSR_NS", "18", "A", "", 3.0, None, 10.0)]
    result = _result(rows, "CSR_NS")
    assert result.buckets[0].other
    assert result.buckets[0].k_b == pytest.approx(150.0)
    assert result.buckets[0].s_b == pytest.approx(70.0)


def test_csr_ctp_two_names() -> None:
    # ACTP bucket 4: rho = 35 % * exp(-0.01 * 4 / 1) (T 1 and 5).
    rows = [_row(1, "CSR_SEC_CTP", "4", "A", "", 1.0, None, 40.0), _row(2, "CSR_SEC_CTP", "4", "B", "", 5.0, None, -25.0)]
    assert _capital(rows, "CSR_SEC_CTP") == pytest.approx(_two(40.0, -25.0, 0.35 * math.exp(-0.04)))


def test_csr_nctp_tranches_and_bucket_25_added() -> None:
    # Bucket 2: tranches A (T 1, 60) and B (T 3, -20): 40 % * exp(-0.02).
    # Bucket 25: 30, added outside the square root; gamma 0 elsewhere.
    k2 = _two(60.0, -20.0, 0.40 * math.exp(-0.02))
    rows = [_row(1, "CSR_SEC_NCTP", "2", "A", "", 1.0, None, 60.0),
            _row(2, "CSR_SEC_NCTP", "2", "B", "", 3.0, None, -20.0),
            _row(3, "CSR_SEC_NCTP", "25", "C", "", 1.0, None, 30.0)]
    result = _result(rows, "CSR_SEC_NCTP")
    assert result.capital == pytest.approx(k2 + 30.0)
    assert result.buckets[1].outside


def test_csr_alternative_sb() -> None:
    # Buckets 1 and 2 (sovereign, same quality): gamma = 1 * 1 = 1.
    # Bucket 1: names A, B at T 1, +100 each: K = sqrt(2 * 100^2 + 2 * 0.35 * 100^2)
    # = sqrt(27000), S = 200. Bucket 2: -100 each: K = sqrt(27000), S = -200.
    # 27000 + 27000 - 2 * 200 * 200 < 0, so S_b = +-sqrt(27000) and the
    # charge is sqrt(54000 - 2 * 27000) = 0.
    rows = [_row(1, "CSR_NS", "1", "A", "", 1.0, None, 100.0), _row(2, "CSR_NS", "1", "B", "", 1.0, None, 100.0),
            _row(3, "CSR_NS", "2", "C", "", 1.0, None, -100.0), _row(4, "CSR_NS", "2", "D", "", 1.0, None, -100.0)]
    result = _result(rows, "CSR_NS")
    assert result.alternative_sb
    assert result.capital == pytest.approx(0.0, abs=1e-6)
    assert result.buckets[0].s_b_used == pytest.approx(math.sqrt(27000.0))
    assert result.buckets[1].s_b_used == pytest.approx(-math.sqrt(27000.0))


# --------------------------------------------------------------------------
# Equity, commodity, FX
# --------------------------------------------------------------------------


def test_equity_large_cap_bucket() -> None:
    # Bucket 2, RW 77.78 %: names at T 1 (300) and T 3 (-100):
    # rho = 15 % * exp(-0.02); WS = 0.7778 * s.
    rows = [_row(1, "EQ", "2", "A", "", 1.0, None, 300.0), _row(2, "EQ", "2", "B", "SPOT", 3.0, None, -100.0)]
    expected = _two(0.7778 * 300.0, -0.7778 * 100.0, 0.15 * math.exp(-0.02))
    assert _capital(rows, "EQ") == pytest.approx(expected)


def test_equity_small_cap_and_index_buckets() -> None:
    # Bucket 9 (RW 100 %): 7.5 % between names, same maturity.
    rows = [_row(1, "EQ", "9", "A", "", 1.0, None, 100.0), _row(2, "EQ", "9", "B", "", 1.0, None, 50.0)]
    assert _capital(rows, "EQ") == pytest.approx(_two(100.0, 50.0, 0.075))
    # Bucket 12 (RW 77.78 %): 80 % between indices, T 0.5 and 1:
    # exp(-0.01 * 0.5 / 0.5) = exp(-0.01).
    rows = [_row(1, "EQ", "12", "SX5E", "", 0.5, None, 100.0), _row(2, "EQ", "12", "SPX", "", 1.0, None, 50.0)]
    assert _capital(rows, "EQ") == pytest.approx(_two(77.78, 38.89, 0.80 * math.exp(-0.01)))


def test_equity_other_sector_bucket() -> None:
    # Bucket 11 (RW 100 %): K_b = 80 + 20 = 100; gamma 0 with bucket 9
    # (single factor, K = 50), so the charge is sqrt(100^2 + 50^2).
    rows = [_row(1, "EQ", "11", "A", "", 3.0, None, 80.0), _row(2, "EQ", "11", "B", "", 1.0, None, -20.0),
            _row(3, "EQ", "9", "C", "", 1.0, None, 50.0)]
    result = _result(rows, "EQ")
    assert result.buckets[1].k_b == pytest.approx(100.0)
    assert result.capital == pytest.approx(math.sqrt(100.0**2 + 50.0**2))


def test_equity_repo_has_no_vega() -> None:
    with pytest.raises(ValueError):
        compute([_row(1, "EQ", "2", "A", "REPO", 1.0, None, 1.0)], DEFAULT)


def test_commodity_bucket() -> None:
    # Bucket 4 (freight), RW 100 %: commodities at T 0.5 (90) and T 1 (-40):
    # rho = 80 % * exp(-0.01). Same commodity at two locations nets.
    rows = [_row(1, "COM", "4", "ROUTE_A", "", 0.5, None, 90.0), _row(2, "COM", "4", "ROUTE_B", "", 1.0, None, -40.0)]
    assert _capital(rows, "COM") == pytest.approx(_two(90.0, -40.0, 0.80 * math.exp(-0.01)))
    rows = [_row(1, "COM", "9", "CATTLE", "CHICAGO", 1.0, None, 90.0),
            _row(2, "COM", "9", "CATTLE", "KANSAS", 1.0, None, -40.0)]
    assert _capital(rows, "COM") == pytest.approx(50.0)


def test_commodity_across_buckets() -> None:
    # Buckets 4 (90) and 9 (-40): gamma 20 %; bucket 11 (30): gamma 0.
    rows = [_row(1, "COM", "4", "X", "", 1.0, None, 90.0), _row(2, "COM", "9", "Y", "", 1.0, None, -40.0),
            _row(3, "COM", "11", "Z", "", 1.0, None, 30.0)]
    expected = math.sqrt(90.0**2 + 40.0**2 + 30.0**2 - 2 * 0.20 * 90.0 * 40.0)
    assert _capital(rows, "COM") == pytest.approx(expected)


def test_fx_bucket_and_gamma() -> None:
    # USD (most liquid pair with EUR) keeps RW 100 % for vega: no sqrt(2)
    # divisor. T 1 (120) and T 5 (-60): rho = exp(-0.04).
    k_usd = _two(120.0, -60.0, math.exp(-0.04))
    rows = [_row(1, "FX", "USD", "USD", "", 1.0, None, 120.0), _row(2, "FX", "USD", "USD", "", 5.0, None, -60.0)]
    assert _capital(rows, "FX") == pytest.approx(k_usd)
    # Add CHF -60: gamma 60 % with S_USD = 60.
    rows.append(_row(3, "FX", "CHF", "CHF", "", 5.0, None, -60.0))
    expected = math.sqrt(k_usd**2 + 60.0**2 + 2 * 0.60 * 60.0 * -60.0)
    assert _capital(rows, "FX") == pytest.approx(expected)


def test_fx_offshore_currency_maps_to_onshore() -> None:
    # Article 325q(4): CNH and CNY are one bucket: 80 - 30 = 50.
    rows = [_row(1, "FX", "CNH", "CNH", "", 1.0, None, 80.0), _row(2, "FX", "CNY", "CNY", "", 1.0, None, -30.0)]
    assert _capital(rows, "FX") == pytest.approx(50.0)


# --------------------------------------------------------------------------
# Scenarios: Article 325h(2) and Delegated Regulation (EU) 2021/424
# --------------------------------------------------------------------------


def test_cross_bucket_scenarios() -> None:
    # Equity buckets 1 (WS 0.7778 * 100) and 5 (WS 0.7778 * 50), gamma 15 %.
    # Medium 0.15; high 1.25 * 0.15 = 0.1875; low max(2 * 0.15 - 1, 0.75 * 0.15) = 0.1125.
    rows = [_row(1, "EQ", "1", "A", "", 1.0, None, 100.0), _row(2, "EQ", "5", "B", "", 1.0, None, 50.0)]
    a, b = 77.78, 38.89
    for scenario, gamma in (("MEDIUM", 0.15), ("HIGH", 0.1875), ("LOW", 0.1125)):
        assert _capital(rows, "EQ", scenario) == pytest.approx(_two(a, b, gamma))


def test_within_bucket_scenarios_apply_to_the_whole_correlation() -> None:
    # CSR bucket 4, rho = 0.35 * exp(-0.02) = 0.343070.
    # High: 1.25 * rho; low: max(2 * rho - 1, 0.75 * rho) = 0.75 * rho.
    rho = 0.35 * math.exp(-0.02)
    rows = [_row(1, "CSR_NS", "4", "A", "", 1.0, None, 100.0), _row(2, "CSR_NS", "4", "B", "", 3.0, None, 60.0)]
    assert _capital(rows, "CSR_NS", "HIGH") == pytest.approx(_two(100.0, 60.0, 1.25 * rho))
    assert _capital(rows, "CSR_NS", "LOW") == pytest.approx(_two(100.0, 60.0, 0.75 * rho))
    # GIRR rho = exp(-0.02 / 3) = 0.993356: low = max(0.986711, 0.745017).
    rho = math.exp(-0.02 / 3.0)
    rows = [_row(1, "GIRR", "USD", "", "", 1.0, 3.0, 100.0), _row(2, "GIRR", "USD", "", "", 1.0, 5.0, 50.0)]
    assert _capital(rows, "GIRR", "LOW") == pytest.approx(_two(100.0, 50.0, 2.0 * rho - 1.0))


# --------------------------------------------------------------------------
# Maturities, input and command line
# --------------------------------------------------------------------------


def test_off_vertex_maturity_is_refused_and_blank_takes_longest() -> None:
    with pytest.raises(ValueError):
        compute([_row(1, "EQ", "2", "A", "", 2.0, None, 1.0)], DEFAULT)
    with pytest.raises(ValueError):
        compute([_row(1, "GIRR", "EUR", "", "", 1.0, 4.0, 1.0)], DEFAULT)
    # Article 325s(2): no option maturity -> 10 years; nets with a 10-year row.
    rows = [_row(1, "FX", "USD", "", "", None, None, 100.0), _row(2, "FX", "USD", "", "", 10.0, None, -40.0)]
    assert _capital(rows, "FX") == pytest.approx(60.0)


def _write_case(case: Path, rejected: list[str]) -> None:
    case.mkdir()
    (case / "vega.csv").write_text(
        "id,risk_class,bucket,qualifier,sub_type,option_maturity,underlying_maturity,sensitivity\n"
        "A1,EQ,8,NAME_A,,1.0,,100.0\n"
        "A2,EQ,8,NAME_B,,1.0,,50.0\n"
        "A3,EQ,8,NAME_C,,1.0,,1000.0\n",
        encoding="utf-8",
    )
    (case / "params.csv").write_text("section,key,value\nsettings,reporting_ccy,EUR\nsettings,vega_alpha,0.01\n",
                                     encoding="utf-8")
    (case / "manifest.json").write_text(json.dumps({"rejected": {"delta": [], "vega": rejected}}), encoding="utf-8")


def test_rejected_row_is_skipped(tmp_path: Path) -> None:
    # A3 rejected: bucket 8 names A and B, rho 25 %, RW 0.7778.
    case = tmp_path / "case"
    _write_case(case, ["A3"])
    results = run_case(case, tmp_path / "out.csv")
    eq = next(r for r in results if r.risk_class == "EQ" and r.scenario == "MEDIUM")
    assert eq.capital == pytest.approx(_two(77.78, 38.89, 0.25))


def test_cli_writes_the_csv(tmp_path: Path) -> None:
    case = tmp_path / "case"
    _write_case(case, [])
    out = tmp_path / "out" / "result.csv"
    assert main([str(case), str(out)]) == 0
    with out.open(newline="", encoding="utf-8") as handle:
        rows = list(csv.reader(handle))
    assert rows[0] == ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]
    capital = [r for r in rows[1:] if r[0] == "risk_class"]
    assert len(capital) == 7 * 3
    assert all(r[2] == "VEGA" for r in rows[1:])
    # EQ bucket 8, three names, rho 25 %: K^2 = sum WS^2 + 2 * 0.25 * sum of pairs.
    ws = [77.78, 38.89, 777.8]
    k2 = sum(w * w for w in ws) + 2 * 0.25 * (ws[0] * ws[1] + ws[0] * ws[2] + ws[1] * ws[2])
    eq_medium = next(r for r in capital if r[1] == "EQ" and r[3] == "MEDIUM")
    assert float(eq_medium[7]) == pytest.approx(math.sqrt(k2))
    k_row = next(r for r in rows[1:] if r[0] == "bucket" and r[1] == "EQ" and r[3] == "MEDIUM" and r[6] == "K_b")
    assert k_row[4] == "8"
    assert main([str(case)]) == 2


def test_settings_read_vega_alpha(tmp_path: Path) -> None:
    params = tmp_path / "params.csv"
    params.write_text("section,key,value\nsettings,reporting_ccy,USD\nsettings,vega_alpha,0.02\n", encoding="utf-8")
    settings = read_vega_settings(params)
    assert settings.alpha == pytest.approx(0.02)
    assert settings.base == Settings(reporting_ccy="USD")
    # alpha 2 %: T 1 and 5 -> exp(-0.02 * 4) = exp(-0.08).
    rows = [_row(1, "FX", "EUR", "", "", 1.0, None, 10.0), _row(2, "FX", "EUR", "", "", 5.0, None, 10.0)]
    assert _capital(rows, "FX", settings=settings) == pytest.approx(_two(10.0, 10.0, math.exp(-0.08)))


def test_every_cell_of_the_delivered_vega_table_matches_the_crr_table() -> None:
    # Every row of VEGA_RW on P_General of the delivered template equals the weight typed from
    # Article 325ax(2), Table 1 (#651); a "*" row stands for every bucket without a row of its own
    openpyxl = pytest.importorskip("openpyxl")
    template = Path(__file__).resolve().parents[1] / "src" / "workbook" / "FRTB_Template.xlsx"
    sheet = openpyxl.load_workbook(template, data_only=True)["P_General"]
    rows = [[cell.value for cell in row[2:5]] for row in sheet.iter_rows()]
    start = next(i for i, row in enumerate(rows) if str(row[0]).startswith("[VEGA_RW]")) + 2
    delivered = {}
    for risk_class, bucket, weight in rows[start:]:
        if not risk_class or str(risk_class).startswith("["):
            break
        delivered[(str(risk_class), str(bucket))] = float(weight)
    crr = vega_risk_weights()
    assert len(delivered) == 10
    for (risk_class, bucket), weight in delivered.items():
        if bucket != "*" or (risk_class, "*") in crr:
            assert weight == pytest.approx(vega_risk_weight(risk_class, bucket), abs=1e-12), (risk_class, bucket)
    # and every bucket of the CRR table takes the delivered weight, the "*" rows included
    for (risk_class, bucket), weight in crr.items():
        row = delivered.get((risk_class, bucket), delivered.get((risk_class, "*")))
        assert row == pytest.approx(weight, abs=1e-12), (risk_class, bucket)
