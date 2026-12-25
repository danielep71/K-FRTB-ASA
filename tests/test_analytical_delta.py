# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Hand-calculated tests of the analytical delta calculation (tests/analytical_delta.py).

Every expected value is worked out in the comments from the CRR text: the
weighted sensitivity WS = RW * s (Article 325f(6)), K_b (325f(7)), the risk
class charge (325f(8)) and the scenarios of Article 325h(2) with the low
scenario of Delegated Regulation (EU) 2021/424.
"""

from __future__ import annotations

import csv
import json
import math
from pathlib import Path

import pytest

from analytical_delta import (
    ClassResult,
    CsrNonSecSpec,
    DeltaRow,
    EquitySpec,
    Settings,
    compute,
    run_case,
    scenario_correlation,
)

R2 = math.sqrt(2.0)
DEFAULT = Settings()


def _row(n: int, rc: str, bucket: str, qualifier: str, sub_type: str, tenor: float | None, s: float) -> DeltaRow:
    return DeltaRow(f"R{n}", rc, bucket, qualifier, sub_type, tenor, s)


def _result(rows: list[DeltaRow], rc: str, scenario: str = "MEDIUM", settings: Settings = DEFAULT) -> ClassResult:
    for result in compute(rows, settings):
        if result.risk_class == rc and result.scenario == scenario:
            return result
    raise AssertionError("missing result")


def _capital(rows: list[DeltaRow], rc: str, scenario: str = "MEDIUM", settings: Settings = DEFAULT) -> float:
    return _result(rows, rc, scenario, settings).capital


def test_scenario_correlations() -> None:
    # High: min(1.25 * rho, 1); low: max(2 * rho - 1, 0.75 * rho).
    # rho = 0.5: high 0.625, low max(0, 0.375) = 0.375.
    # rho = 0.9: high min(1.125, 1) = 1, low max(0.8, 0.675) = 0.8.
    assert scenario_correlation(0.5, "HIGH", DEFAULT) == pytest.approx(0.625)
    assert scenario_correlation(0.5, "LOW", DEFAULT) == pytest.approx(0.375)
    assert scenario_correlation(0.9, "HIGH", DEFAULT) == pytest.approx(1.0)
    assert scenario_correlation(0.9, "LOW", DEFAULT) == pytest.approx(0.8)
    assert scenario_correlation(0.9, "MEDIUM", DEFAULT) == pytest.approx(0.9)


def test_girr_sqrt2_reduction() -> None:
    # EUR is in Annex I and the reporting currency: RW(5y) = 1.1 % / sqrt(2);
    # WS = 1,000,000 * 0.011 / sqrt(2) = 11,000 / sqrt(2) = 7,778.1746.
    eur = [_row(1, "GIRR", "EUR", "ESTR", "YIELD", 5.0, 1_000_000.0)]
    assert _capital(eur, "GIRR") == pytest.approx(11_000.0 / R2, rel=1e-12)
    # PLN is not listed: WS = 11,000.
    pln = [_row(1, "GIRR", "PLN", "WIBOR", "YIELD", 5.0, 1_000_000.0)]
    assert _capital(pln, "GIRR") == pytest.approx(11_000.0, rel=1e-12)
    # With the reduction switched off, EUR also gets 11,000.
    off = Settings(girr_specified_on=False)
    assert _capital(eur, "GIRR", settings=off) == pytest.approx(11_000.0, rel=1e-12)


def test_girr_tenor_correlation_three_scenarios() -> None:
    # EUR curve: 2y +4,000,000 and 20y -3,500,000.
    # WS1 = 4e6 * 1.3 % / sqrt2 = 52,000 / sqrt2; WS2 = -3.5e6 * 1.1 % / sqrt2 = -38,500 / sqrt2.
    # rho = max(exp(-0.03 * |20 - 2| / 2), 40 %) = exp(-0.27) = 0.763379494.
    # K^2 = WS1^2 + WS2^2 + 2 rho WS1 WS2 = (2.704e9 + 1.48225e9 - 4.004e9 rho) / 2.
    # Medium: K = 23,766.347; low rho = max(0.526759, 0.572535) = 0.572535 -> K = 30,771.914;
    # high rho = 0.954224 -> K = 13,519.165. The low scenario is the largest.
    rows = [
        _row(1, "GIRR", "EUR", "ESTR", "YIELD", 2.0, 4_000_000.0),
        _row(2, "GIRR", "EUR", "ESTR", "YIELD", 20.0, -3_500_000.0),
    ]
    assert _capital(rows, "GIRR", "MEDIUM") == pytest.approx(23766.347054977123, rel=1e-12)
    assert _capital(rows, "GIRR", "LOW") == pytest.approx(30771.913967987348, rel=1e-12)
    assert _capital(rows, "GIRR", "HIGH") == pytest.approx(13519.164745723938, rel=1e-12)


def test_girr_netting_to_zero() -> None:
    # Two rows of one risk factor net to zero before weighting (325f(5)).
    rows = [
        _row(1, "GIRR", "EUR", "ESTR", "YIELD", 5.0, 3_000_000.0),
        _row(2, "GIRR", "EUR", "ESTR", "YIELD", 5.0, -3_000_000.0),
    ]
    assert _capital(rows, "GIRR") == 0.0


def test_girr_inflation_one_factor_per_currency() -> None:
    # Two EUR inflation curves: +600,000 and -200,000. One risk factor per
    # currency (325l(5)): net 400,000 * 1.6 % / sqrt2 = 6,400 / sqrt2.
    rows = [
        _row(1, "GIRR", "EUR", "HICP", "INFLATION", None, 600_000.0),
        _row(2, "GIRR", "EUR", "FR_CPI", "INFLATION", None, -200_000.0),
    ]
    assert _capital(rows, "GIRR") == pytest.approx(6_400.0 / R2, rel=1e-12)
    # One factor per curve: WS 9,600/sqrt2 and -3,200/sqrt2, rho 99.9 %:
    # K^2 = (9600^2 + 3200^2 - 2 * 0.999 * 9600 * 3200) / 2 = 41,021,440 / 2 -> K = 4,528.876.
    per_curve = Settings(girr_inflation_factor="CURVE")
    assert _capital(rows, "GIRR", settings=per_curve) == pytest.approx(4528.876240305093, rel=1e-12)


def test_girr_cross_currency_basis_zero_correlation() -> None:
    # USD SOFR 2y +1,500,000: WS = 19,500 / sqrt2; USD basis over EUR -250,000:
    # WS = -4,000 / sqrt2. Correlation 0 (325af(5)): K = sqrt(19500^2 + 4000^2) / sqrt2 = 14,075.688.
    rows = [
        _row(1, "GIRR", "USD", "SOFR", "YIELD", 2.0, 1_500_000.0),
        _row(2, "GIRR", "USD", "EUR", "XCCY", None, -250_000.0),
    ]
    assert _capital(rows, "GIRR") == pytest.approx(14075.688260259245, rel=1e-12)


def test_girr_erm2_correlation() -> None:
    # EUR 5y +2,000,000: WS = 22,000 / sqrt2; DKK 5y -1,800,000: WS = -19,800 / sqrt2
    # (DKK is in the most liquid sub-category through 325bd(5a)). gamma(EUR, DKK) = 80 % (325ag(2)):
    # C^2 = (22000^2 + 19800^2 - 2 * 0.8 * 22000 * 19800) / 2 = (484e6 + 392.04e6 - 696.96e6) / 2 = 89.54e6.
    rows = [
        _row(1, "GIRR", "EUR", "ESTR", "YIELD", 5.0, 2_000_000.0),
        _row(2, "GIRR", "DKK", "CIBOR", "YIELD", 5.0, -1_800_000.0),
    ]
    assert _capital(rows, "GIRR") == pytest.approx(math.sqrt(89.54e6), rel=1e-12)
    # High: gamma = min(1.25 * 0.8, 1) = 1 -> C = |22000 - 19800| / sqrt2 = 2,200 / sqrt2.
    assert _capital(rows, "GIRR", "HIGH") == pytest.approx(2_200.0 / R2, rel=1e-9)
    # A currency outside ERM II: gamma 50 %. PLN 5y -1,800,000: WS = -19,800.
    # C^2 = 22000^2 / 2 + 19800^2 - 2 * 0.5 * (22000 / sqrt2) * 19800.
    other = [rows[0], _row(3, "GIRR", "PLN", "WIBOR", "YIELD", 5.0, -1_800_000.0)]
    a, b = 22_000.0 / R2, -19_800.0
    assert _capital(other, "GIRR") == pytest.approx(math.sqrt(a * a + b * b + 2 * 0.5 * a * b), rel=1e-12)


def test_csr_alternative_sb() -> None:
    # Bucket 1 (RW 0.5 %): two sovereigns at 5y, s = 200,000 each -> WS = 1,000 each.
    # Bucket 3 (RW 1.0 %): two regions at 5y, s = -100,000 each -> WS = -1,000 each.
    # rho = 35 % (names) -> K_b^2 = 1e6 + 1e6 + 2 * 0.35 * 1e6 = 2.7e6 in both buckets.
    # gamma(1, 3) = rating 1 * sector 75 % = 0.75. S_1 = 2,000, S_3 = -2,000.
    # Medium: 2.7e6 + 2.7e6 - 2 * 0.75 * 4e6 = -0.6e6 < 0, so S_b = max(min(S_b, K_b), -K_b) = +/-sqrt(2.7e6):
    # 5.4e6 - 2 * 0.75 * 2.7e6 = 1.35e6 -> C = 1,161.895.
    rows = [
        _row(1, "CSR_NS", "1", "SOV_A", "BOND", 5.0, 200_000.0),
        _row(2, "CSR_NS", "1", "SOV_B", "BOND", 5.0, 200_000.0),
        _row(3, "CSR_NS", "3", "REG_A", "BOND", 5.0, -100_000.0),
        _row(4, "CSR_NS", "3", "REG_B", "BOND", 5.0, -100_000.0),
    ]
    medium = _result(rows, "CSR_NS", "MEDIUM")
    assert medium.alternative_sb
    assert medium.capital == pytest.approx(math.sqrt(1.35e6), rel=1e-12)
    assert medium.buckets[0].s_b == pytest.approx(2_000.0)
    assert medium.buckets[0].s_b_used == pytest.approx(math.sqrt(2.7e6), rel=1e-12)
    # High: rho 0.4375, gamma 0.9375: K^2 = 2.875e6; 5.75e6 - 2 * 0.9375 * 4e6 < 0;
    # alternative: 5.75e6 - 2 * 0.9375 * 2.875e6 = 0.359375e6.
    assert _capital(rows, "CSR_NS", "HIGH") == pytest.approx(math.sqrt(0.359375e6), rel=1e-12)
    # Low: rho max(-0.3, 0.2625) = 0.2625, gamma max(0.5, 0.5625) = 0.5625: K^2 = 2.525e6;
    # 5.05e6 - 2 * 0.5625 * 4e6 = 0.55e6 >= 0: no alternative.
    low = _result(rows, "CSR_NS", "LOW")
    assert not low.alternative_sb
    assert low.capital == pytest.approx(math.sqrt(0.55e6), rel=1e-12)


def test_csr_bucket_10_is_one_bucket_with_two_weights() -> None:
    # 10A (step 1, 1.5 %) issuer X 5y 1e6 -> 15,000; 10B (steps 2-3, 2.5 %) issuer Y 5y 1e6 -> 25,000.
    # One bucket, rho = 35 %: K^2 = 225e6 + 625e6 + 2 * 0.35 * 375e6 = 1,112.5e6 -> K = 33,354.16.
    rows = [
        _row(1, "CSR_NS", "10A", "X", "BOND", 5.0, 1_000_000.0),
        _row(2, "CSR_NS", "10B", "Y", "BOND", 5.0, 1_000_000.0),
    ]
    result = _result(rows, "CSR_NS")
    assert [b.label for b in result.buckets] == ["10A+10B"]
    assert result.capital == pytest.approx(33354.160160315834, rel=1e-12)


def test_csr_tenor_and_basis() -> None:
    # Bucket 4 (5 %): issuer A bond 3y 1e6 -> 50,000; A CDS 3y -700,000 -> -35,000.
    # rho = 1 * 1 * 99.9 % -> K^2 = 2.5e9 + 1.225e9 - 2 * 0.999 * 1.75e9 = 0.2285e9.
    rows = [
        _row(1, "CSR_NS", "4", "A", "BOND", 3.0, 1_000_000.0),
        _row(2, "CSR_NS", "4", "A", "CDS", 3.0, -700_000.0),
    ]
    assert _capital(rows, "CSR_NS") == pytest.approx(math.sqrt(0.2285e9), rel=1e-12)
    # A bond 10y +400,000 -> 20,000 with A bond 3y 50,000: rho = 65 % (tenor):
    # K^2 = 2.5e9 + 0.4e9 + 2 * 0.65 * 1e9 = 4.2e9.
    rows2 = [rows[0], _row(3, "CSR_NS", "4", "A", "BOND", 10.0, 400_000.0)]
    assert _capital(rows2, "CSR_NS") == pytest.approx(math.sqrt(4.2e9), rel=1e-12)


def test_csr_other_sector_bucket_18() -> None:
    # Bucket 18 (12 %): WS 30,000 and -21,600: K = |30,000| + |-21,600| = 51,600; S = 8,400.
    rows = [
        _row(1, "CSR_NS", "18", "N1", "BOND", 5.0, 250_000.0),
        _row(2, "CSR_NS", "18", "N2", "BOND", 5.0, -180_000.0),
    ]
    result = _result(rows, "CSR_NS")
    assert result.buckets[0].k_b == pytest.approx(51_600.0)
    assert result.buckets[0].s_b == pytest.approx(8_400.0)
    assert result.capital == pytest.approx(51_600.0)
    assert _capital(rows, "CSR_NS", "LOW") == pytest.approx(51_600.0)


def test_csr_index_name_correlation_and_gamma() -> None:
    # Bucket 19 (1.5 %): two indices at 5y, 1e6 each -> 15,000 each; rho(name) = 80 % (CRR3):
    # K^2 = 2 * 225e6 * 1.8 = 810e6.
    rows = [
        _row(1, "CSR_NS", "19", "IDX_A", "CDS", 5.0, 1_000_000.0),
        _row(2, "CSR_NS", "19", "IDX_B", "CDS", 5.0, 1_000_000.0),
    ]
    assert _capital(rows, "CSR_NS") == pytest.approx(28460.498941515412, rel=1e-12)
    spec = CsrNonSecSpec(DEFAULT)
    # gamma(19, 20) = rating 50 % * sector 75 % = 37.5 %.
    assert spec.gamma("19", "20") == pytest.approx(0.375)
    # gamma(1, 11) = rating 50 % * same sector 1 = 50 %.
    assert spec.gamma("1", "11") == pytest.approx(0.5)
    # gamma(9, 10) = same quality, same sector = 1.
    assert spec.gamma("9", "10") == pytest.approx(1.0)
    # gamma(20, 13) = rating 1 (13 is steps 4-6) * sector 45 % = 45 %; gamma(19, 13) = 50 % * 45 %.
    assert spec.gamma("20", "13") == pytest.approx(0.45)
    assert spec.gamma("19", "13") == pytest.approx(0.225)
    # gamma(18, 5) = rating 1 * sector 0 % = 0.
    assert spec.gamma("18", "5") == 0.0


def test_ctp_basis_correlation() -> None:
    # ACTP bucket 4 (8 %): A bond 5y 1e6 -> 80,000; A CDS 5y -500,000 -> -40,000.
    # rho(basis) = 99 % (325al(1)): K^2 = 6.4e9 + 1.6e9 - 2 * 0.99 * 3.2e9 = 1.664e9.
    rows = [
        _row(1, "CSR_SEC_CTP", "4", "A", "BOND", 5.0, 1_000_000.0),
        _row(2, "CSR_SEC_CTP", "4", "A", "CDS", 5.0, -500_000.0),
    ]
    assert _capital(rows, "CSR_SEC_CTP") == pytest.approx(40792.15610874228, rel=1e-12)


def test_securitisation_other_bucket_outside_square_root() -> None:
    # Non-ACTP: bucket 1 (0.9 %) 1e6 -> 9,000; bucket 2 (1.5 %) 1e6 -> 15,000; gamma = 0.
    # Bucket 25 (3.5 %): 100,000 -> 3,500 and -200,000 -> -7,000: K_25 = 10,500.
    # Added outside: sqrt(9000^2 + 15000^2) + 10,500 = sqrt(306e6) + 10,500 = 27,992.856.
    rows = [
        _row(1, "CSR_SEC_NCTP", "1", "T1", "BOND", 3.0, 1_000_000.0),
        _row(2, "CSR_SEC_NCTP", "2", "T2", "BOND", 3.0, 1_000_000.0),
        _row(3, "CSR_SEC_NCTP", "25", "T3", "BOND", 3.0, 100_000.0),
        _row(4, "CSR_SEC_NCTP", "25", "T4", "BOND", 5.0, -200_000.0),
    ]
    assert _capital(rows, "CSR_SEC_NCTP") == pytest.approx(27992.8556845359, rel=1e-12)
    # Inside: sqrt(306e6 + 10500^2) = sqrt(416.25e6) = 20,402.206.
    inside = Settings(csr_sec_other_added=False)
    assert _capital(rows, "CSR_SEC_NCTP", settings=inside) == pytest.approx(20402.205763103164, rel=1e-12)


def test_securitisation_within_bucket() -> None:
    # Non-ACTP bucket 1 (0.9 %): tranche 1 bond 5y 1e6 -> 9,000; tranche 2 bond 3y 1e6 -> 9,000.
    # rho = 40 % (tranche) * 80 % (tenor) = 0.32: K^2 = 2 * 81e6 * 1.32 = 213.84e6.
    rows = [
        _row(1, "CSR_SEC_NCTP", "1", "T1", "BOND", 5.0, 1_000_000.0),
        _row(2, "CSR_SEC_NCTP", "1", "T2", "BOND", 3.0, 1_000_000.0),
    ]
    assert _capital(rows, "CSR_SEC_NCTP") == pytest.approx(math.sqrt(213.84e6), rel=1e-12)


def test_equity_spot_repo_and_names() -> None:
    # Bucket 8: A spot 1.5e6 * 50 % = 750,000; A repo 60,000 * 0.5 % = 300; B spot -900,000 * 50 % = -450,000.
    # rho(A spot, A repo) = 99.9 %; rho(A, B spot) = 25 %; rho(A repo, B spot) = 25 % * 99.9 % = 24.975 %.
    # K^2 = 750000^2 + 300^2 + 450000^2 + 2 * 0.999 * 750000 * 300 - 2 * 0.25 * 750000 * 450000
    #       - 2 * 0.24975 * 300 * 450000 = 596,632,207,500.
    rows = [
        _row(1, "EQ", "8", "A", "SPOT", None, 1_500_000.0),
        _row(2, "EQ", "8", "A", "REPO", None, 60_000.0),
        _row(3, "EQ", "8", "B", "SPOT", None, -900_000.0),
    ]
    assert _capital(rows, "EQ") == pytest.approx(math.sqrt(596_632_207_500.0), rel=1e-12)


def test_equity_other_bucket_and_gamma() -> None:
    # Bucket 11 (70 %): 100,000 -> 70,000 and -50,000 -> -35,000: K = 105,000, S = 35,000.
    # Bucket 5 (30 %): 100,000 -> 30,000. gamma(5, 11) = 0: C = sqrt(105000^2 + 30000^2).
    rows = [
        _row(1, "EQ", "11", "A", "SPOT", None, 100_000.0),
        _row(2, "EQ", "11", "B", "SPOT", None, -50_000.0),
        _row(3, "EQ", "5", "C", "SPOT", None, 100_000.0),
    ]
    assert _capital(rows, "EQ") == pytest.approx(math.sqrt(105_000.0**2 + 30_000.0**2), rel=1e-12)
    spec = EquitySpec(DEFAULT)
    assert spec.gamma("1", "6") == pytest.approx(0.15)
    assert spec.gamma("12", "13") == pytest.approx(0.75)
    assert spec.gamma("5", "12") == pytest.approx(0.45)
    assert spec.gamma("11", "12") == 0.0
    # High: two all-long buckets 1 (55 %) and 6 (35 %), 100,000 each -> 55,000 and 35,000;
    # gamma high = 0.1875: C^2 = 55000^2 + 35000^2 + 2 * 0.1875 * 55000 * 35000.
    long_rows = [_row(4, "EQ", "1", "D", "SPOT", None, 100_000.0), _row(5, "EQ", "6", "E", "SPOT", None, 100_000.0)]
    expected = math.sqrt(55_000.0**2 + 35_000.0**2 + 2 * 0.1875 * 55_000.0 * 35_000.0)
    assert _capital(long_rows, "EQ", "HIGH") == pytest.approx(expected, rel=1e-12)


def test_commodity_within_bucket() -> None:
    # Bucket 2 (35 %): Brent at Sullom Voe 0.5y 1e6 -> 350,000; WTI at Cushing 1y -1e6 -> -350,000.
    # rho = 95 % (commodity) * 99 % (tenor) * 99.9 % (location) = 0.9395595:
    # K^2 = 2 * 350000^2 * (1 - 0.9395595).
    rows = [
        _row(1, "COM", "2", "BRENT", "SULLOM_VOE", 0.5, 1_000_000.0),
        _row(2, "COM", "2", "WTI", "CUSHING", 1.0, -1_000_000.0),
    ]
    assert _capital(rows, "COM") == pytest.approx(121687.80752400793, rel=1e-12)


def test_commodity_ets_tenor_correlation() -> None:
    # Bucket 3a (40 %): EUA 1y 800,000 -> 320,000; EUA 3y -600,000 -> -240,000.
    # Article 495r: tenor correlation 99 % / 99.1 % = 0.99899092.
    # K^2 = 320000^2 + 240000^2 - 2 * 0.99899092 * 320000 * 240000 = 1.6e11 - 1.536e11 * 0.99899092.
    rows = [
        _row(1, "COM", "3A", "EUA", "ICE", 1.0, 800_000.0),
        _row(2, "COM", "3A", "EUA", "ICE", 3.0, -600_000.0),
    ]
    assert _capital(rows, "COM") == pytest.approx(80962.92333279048, rel=1e-12)
    # High: rho = min(1.25 * 0.99899, 1) = 1 -> K = 320,000 - 240,000.
    assert _capital(rows, "COM", "HIGH") == pytest.approx(80_000.0, rel=1e-9)


def test_commodity_spot_nets_at_shortest_vertex() -> None:
    # Spot (tenor 0) maps to the 0.25y vertex of 325p(2): 500,000 - 200,000 = 300,000 * 35 % = 105,000.
    rows = [
        _row(1, "COM", "8", "WHEAT", "CHICAGO", 0.0, 500_000.0),
        _row(2, "COM", "8", "WHEAT", "CHICAGO", 0.25, -200_000.0),
    ]
    assert _capital(rows, "COM") == pytest.approx(105_000.0, rel=1e-12)


def test_commodity_blank_tenor_is_spot(tmp_path: Path) -> None:
    # A blank tenor is a spot sensitivity, as a tenor of 0: the same 105,000 as above, read from a case file.
    case = tmp_path / "case"
    case.mkdir()
    (case / "delta.csv").write_text(
        "id,risk_class,bucket,qualifier,sub_type,tenor,sensitivity\n"
        "C1,COM,8,WHEAT,CHICAGO,,500000.0\n"
        "C2,COM,8,WHEAT,CHICAGO,0.25,-200000.0\n",
        encoding="utf-8",
    )
    (case / "params.csv").write_text("table,key,value\nsettings,com_spot_tenor,CRR\n", encoding="utf-8")
    (case / "manifest.json").write_text(json.dumps({"rejected": {"delta": []}}), encoding="utf-8")
    out = tmp_path / "out.csv"
    run_case(case, out)
    with out.open(newline="", encoding="utf-8") as handle:
        records = list(csv.DictReader(handle))
    capital = {r["scenario"]: float(r["value"]) for r in records
               if r["level"] == "risk_class" and r["risk_class"] == "COM"}
    assert capital["MEDIUM"] == pytest.approx(105_000.0, rel=1e-12)


def test_commodity_gamma_and_other_bucket() -> None:
    # Bucket 1 (30 %) 100,000 -> 30,000; bucket 11 (50 %) 100,000 -> 50,000; gamma(1, 11) = 0.
    # Bucket 3b (60 %) 100,000 -> 60,000; gamma(1, 3b) = 20 %.
    rows = [
        _row(1, "COM", "1", "COAL", "X", 1.0, 100_000.0),
        _row(2, "COM", "11", "OTHER", "X", 1.0, 100_000.0),
        _row(3, "COM", "3B", "CARBON", "X", 1.0, 100_000.0),
    ]
    expected = math.sqrt(30_000.0**2 + 50_000.0**2 + 60_000.0**2 + 2 * 0.2 * 30_000.0 * 60_000.0)
    assert _capital(rows, "COM") == pytest.approx(expected, rel=1e-12)


def test_fx_weights_and_scenarios() -> None:
    # EUR reporting. GBP: EUR/GBP in Annex II -> 15 % / sqrt2: 1e6 -> 106,066.017.
    # PLN: not listed -> 15 %: -600,000 -> -90,000. gamma = 60 %.
    # C^2 = 106066.017^2 + 90000^2 - 2 * 0.6 * 106066.017 * 90000 -> 88,853.082.
    # Low gamma = max(0.2, 0.45) = 0.45 -> 103,723.925; high gamma = 0.75 -> 70,930.161.
    rows = [
        _row(1, "FX", "GBP", "GBP", "", None, 1_000_000.0),
        _row(2, "FX", "PLN", "PLN", "", None, -600_000.0),
    ]
    assert _capital(rows, "FX") == pytest.approx(88853.08179673867, rel=1e-12)
    assert _capital(rows, "FX", "LOW") == pytest.approx(103723.9249574728, rel=1e-12)
    assert _capital(rows, "FX", "HIGH") == pytest.approx(70930.16058752732, rel=1e-12)
    # Without the reduction GBP gets 150,000.
    off = Settings(fx_specified_on=False)
    expected = math.sqrt(150_000.0**2 + 90_000.0**2 - 2 * 0.6 * 150_000.0 * 90_000.0)
    assert _capital(rows, "FX", settings=off) == pytest.approx(expected, rel=1e-12)


def test_fx_erm2_and_offshore_yuan() -> None:
    # EUR/DKK: ERM II with a +/-2.25 % band (325av(3)): 2e6 * 2.25 % = 45,000.
    dkk = [_row(1, "FX", "DKK", "DKK", "", None, 2_000_000.0)]
    assert _capital(dkk, "FX") == pytest.approx(45_000.0, rel=1e-12)
    # CNH reads as CNY (325q(4)): 900,000 - 300,000 = 600,000; EUR/CNY listed: 600,000 * 15 % / sqrt2.
    cny = [_row(1, "FX", "CNH", "CNH", "", None, 900_000.0), _row(2, "FX", "CNY", "CNY", "", None, -300_000.0)]
    result = _result(cny, "FX")
    assert [b.label for b in result.buckets] == ["CNY"]
    assert result.capital == pytest.approx(90_000.0 / R2, rel=1e-12)


def test_cli_writes_every_class_and_skips_rejected(tmp_path: Path) -> None:
    case = tmp_path / "case"
    case.mkdir()
    (case / "delta.csv").write_text(
        "id,risk_class,bucket,qualifier,sub_type,tenor,sensitivity\n"
        "A1,GIRR,EUR,ESTR,YIELD,5.0,1000000.0\n"
        "A2,GIRR,EUR,ESTR,YIELD,5.0,5000000.0\n",
        encoding="utf-8",
    )
    (case / "params.csv").write_text(
        "table,key,value\nsettings,reporting_ccy,EUR\nsettings,girr_specified_on,TRUE\n", encoding="utf-8"
    )
    (case / "manifest.json").write_text(json.dumps({"rejected": {"delta": ["A2"]}}), encoding="utf-8")
    out = tmp_path / "out.csv"
    run_case(case, out)
    with out.open(newline="", encoding="utf-8") as handle:
        records = list(csv.DictReader(handle))
    capital = {(r["risk_class"], r["scenario"]): float(r["value"]) for r in records if r["level"] == "risk_class"}
    assert len(capital) == 21
    # A2 is rejected: only A1 remains, WS = 11,000 / sqrt2 in every scenario.
    assert capital[("GIRR", "LOW")] == pytest.approx(11_000.0 / R2, rel=1e-12)
    assert capital[("FX", "HIGH")] == 0.0
    buckets = [r for r in records if r["level"] == "bucket"]
    assert {r["measure"] for r in buckets} == {"K_b", "S_b", "risk_factors"}
    assert {r["bucket"] for r in buckets} == {"EUR"}
