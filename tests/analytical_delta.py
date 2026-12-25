# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the FRTB delta capital charge (EU CRR3).

The module reads a benchmark case (``delta.csv``, the ``settings`` rows of
``params.csv`` and the rejected row IDs of ``manifest.json``) and computes,
for every risk class and correlation scenario, the weighted sensitivities,
K_b and S_b per bucket and the risk class delta charge.

Every parameter below is typed from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) Articles 325f, 325h, 325l-325q and
  325ae-325aw, as inserted by Regulation (EU) 2019/876, amended by
  Delegated Regulation (EU) 2021/424 (risk weights, Tables 4-9, the low
  correlation scenario) and by Regulation (EU) 2024/1623 (CRR3: Article
  325ae(3), 325ah, 325ai, 325aj, 325ak, 325am, 325as, 325bd(5a));
* Delegated Regulation (EU) 2022/2058, Annex I (most liquid currencies) and
  Annex II (most liquid currency pairs);
* Delegated Regulation (EU) 2026/1221, Article 495r (EU ETS tenor
  correlation).

Usage: ``python tests/analytical_delta.py CASE_DIR OUT_CSV``.
"""

from __future__ import annotations

import csv
import json
import math
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

RISK_CLASSES: tuple[str, ...] = ("GIRR", "CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM", "FX")
SCENARIOS: tuple[str, ...] = ("LOW", "MEDIUM", "HIGH")
SQRT2 = math.sqrt(2.0)

# --------------------------------------------------------------------------
# Parameters typed from the regulatory text
# --------------------------------------------------------------------------

# Article 325ae(1), Table 3 (Delegated Regulation (EU) 2021/424): GIRR risk
# weights per vertex, in years.
GIRR_RW: dict[float, float] = {
    0.25: 0.017,
    0.5: 0.017,
    1.0: 0.016,
    2.0: 0.013,
    3.0: 0.012,
    5.0: 0.011,
    10.0: 0.011,
    15.0: 0.011,
    20.0: 0.011,
    30.0: 0.011,
}
# Article 325ae(2): inflation and cross-currency basis risk weight.
GIRR_INFLATION_XCCY_RW = 0.016
# Article 325af(2): theta of the tenor correlation and its floor.
GIRR_THETA = 0.03
GIRR_TENOR_FLOOR = 0.40
# Article 325af(1) and (3): different curves.
GIRR_CURVE_CORR = 0.999
# Article 325af(4): risk-free rate against inflation.
GIRR_INFLATION_CORR = 0.40
# Article 325ag(1) and (2).
GIRR_GAMMA = 0.50
GIRR_GAMMA_ERM2 = 0.80

# Delegated Regulation (EU) 2022/2058, Annex I.
MOST_LIQUID_CURRENCIES: frozenset[str] = frozenset({"EUR", "USD", "GBP", "JPY", "AUD", "SEK", "CAD"})

# Member States in ERM II with a formally agreed band narrower than the
# standard +/-15 %, with the maximum fluctuation of that band (Article
# 325av(3)). Denmark: +/-2.25 %. Bulgaria adopted the euro on 1 January 2026
# and is therefore no longer listed.
ERM2_NARROW_BAND: dict[str, float] = {"DKK": 0.0225}

# Delegated Regulation (EU) 2022/2058, Annex II, as published.
_ANNEX_II = """
EUR/USD EUR/JPY EUR/GBP EUR/CHF EUR/CAD EUR/MXN EUR/CNY EUR/NZD EUR/RUB EUR/HKD EUR/SGD EUR/TRY EUR/KRW EUR/SEK
EUR/ZAR EUR/INR EUR/NOK EUR/BRL EUR/AUD
USD/JPY USD/GBP USD/AUD USD/CAD USD/CHF USD/MXN USD/CNY USD/NZD USD/RUB USD/HKD USD/SGD USD/TRY USD/KRW USD/SEK
USD/ZAR USD/INR USD/NOK USD/BRL USD/DKK USD/BGN USD/HRK
JPY/GBP JPY/CAD JPY/CHF JPY/MXN JPY/CNY JPY/NZD JPY/RUB JPY/HKD JPY/SGD JPY/TRY JPY/KRW JPY/SEK JPY/ZAR JPY/INR
JPY/NOK JPY/BRL JPY/DKK JPY/AUD JPY/BGN JPY/HRK
GBP/AUD GBP/CAD GBP/CHF GBP/MXN GBP/CNY GBP/NZD GBP/RUB GBP/HKD GBP/SGD GBP/TRY GBP/KRW GBP/SEK GBP/ZAR GBP/INR
GBP/NOK GBP/BRL GBP/DKK GBP/BGN GBP/HRK
AUD/CAD AUD/CHF AUD/MXN AUD/CNY AUD/NZD AUD/RUB AUD/HKD AUD/SGD AUD/TRY AUD/KRW AUD/SEK AUD/ZAR AUD/INR AUD/NOK
AUD/BRL
CAD/CHF CAD/MXN CAD/CNY CAD/NZD CAD/RUB CAD/HKD CAD/SGD CAD/TRY CAD/KRW CAD/SEK CAD/ZAR CAD/INR CAD/NOK CAD/BRL
CHF/MXN CHF/CNY CHF/NZD CHF/RUB CHF/HKD CHF/SGD CHF/TRY CHF/KRW CHF/SEK CHF/ZAR CHF/INR CHF/NOK CHF/BRL CHF/DKK
CHF/BGN CHF/HRK
MXN/CNY MXN/NZD MXN/RUB MXN/HKD MXN/SGD MXN/TRY MXN/KRW MXN/SEK MXN/ZAR MXN/INR MXN/NOK MXN/BRL
CNY/NZD CNY/RUB CNY/HKD CNY/SGD CNY/TRY CNY/KRW CNY/SEK CNY/ZAR CNY/INR CNY/NOK CNY/BRL
NZD/RUB NZD/HKD NZD/SGD NZD/TRY NZD/KRW NZD/SEK NZD/ZAR NZD/INR NZD/NOK NZD/BRL
RUB/HKD RUB/SGD RUB/TRY RUB/KRW RUB/SEK RUB/ZAR RUB/INR RUB/NOK RUB/BRL
HKD/SGD HKD/TRY HKD/KRW HKD/SEK HKD/ZAR HKD/INR HKD/NOK HKD/BRL
SGD/TRY SGD/KRW SGD/SEK SGD/ZAR SGD/INR SGD/NOK SGD/BRL
TRY/KRW TRY/SEK TRY/ZAR TRY/INR TRY/NOK TRY/BRL
KRW/SEK KRW/ZAR KRW/INR KRW/NOK KRW/BRL
SEK/ZAR SEK/INR SEK/NOK SEK/BRL
ZAR/INR ZAR/NOK ZAR/BRL
INR/NOK INR/BRL
NOK/BRL
"""
MOST_LIQUID_PAIRS: frozenset[frozenset[str]] = frozenset(
    frozenset(pair.split("/")) for pair in _ANNEX_II.split()
)

# Article 325q(4): onshore and offshore variants need not be distinguished.
OFFSHORE_MAP: dict[str, str] = {"CNH": "CNY"}

# Article 325av(1) (Delegated Regulation (EU) 2021/424) and 325aw.
FX_RW = 0.15
FX_GAMMA = 0.60

# Article 325ah(1), Table 4 (Delegated Regulation (EU) 2021/424; CRR3 only
# renames the sector of bucket 13). Bucket 10 has two weights by credit
# quality step: 10A (step 1) and 10B (steps 2 to 3).
CSR_NS_RW: dict[str, float] = {
    "1": 0.005, "2": 0.005, "3": 0.010, "4": 0.050, "5": 0.030, "6": 0.030, "7": 0.020,
    "8": 0.015, "9": 0.010, "10A": 0.015, "10B": 0.025, "11": 0.020, "12": 0.040,
    "13": 0.120, "14": 0.070, "15": 0.085, "16": 0.055, "17": 0.050, "18": 0.120,
    "19": 0.015, "20": 0.050,
}
# Article 325ai(1) as amended by CRR3.
CSR_NAME_CORR = 0.35
CSR_INDEX_NAME_CORR = 0.80
CSR_TENOR_CORR = 0.65
CSR_NS_BASIS_CORR = 0.999
# Article 325al(1): basis correlation of the ACTP.
CSR_CTP_BASIS_CORR = 0.99
CSR_TENORS: frozenset[float] = frozenset({0.5, 1.0, 3.0, 5.0, 10.0})

# Article 325ak, Table 6 (Delegated Regulation (EU) 2021/424).
CSR_CTP_RW: dict[str, float] = {
    "1": 0.04, "2": 0.04, "3": 0.04, "4": 0.08, "5": 0.05, "6": 0.04, "7": 0.03, "8": 0.02,
    "9": 0.03, "10": 0.06, "11": 0.13, "12": 0.13, "13": 0.16, "14": 0.10, "15": 0.12,
    "16": 0.12, "17": 0.12, "18": 0.13,
}

# Article 325aj, Table 5: sector groups and the sector correlation between
# two different groups (the upper triangle of the table, row by row).
CSR_SECTOR: dict[int, str] = {
    1: "SOV", 2: "SOV", 11: "SOV", 3: "LOC", 12: "LOC", 4: "FIN", 13: "FIN", 5: "BAS", 14: "BAS",
    6: "CON", 15: "CON", 7: "TEC", 16: "TEC", 8: "HEA", 17: "HEA", 9: "COV", 10: "COV",
    18: "OTH", 19: "IGI", 20: "HYI",
}
_SECTOR_ORDER = ("SOV", "LOC", "FIN", "BAS", "CON", "TEC", "HEA", "COV", "OTH", "IGI", "HYI")
_SECTOR_ROWS: tuple[tuple[float, ...], ...] = (
    (0.75, 0.10, 0.20, 0.25, 0.20, 0.15, 0.10, 0.00, 0.45, 0.45),
    (0.05, 0.15, 0.20, 0.15, 0.10, 0.10, 0.00, 0.45, 0.45),
    (0.05, 0.15, 0.20, 0.05, 0.20, 0.00, 0.45, 0.45),
    (0.20, 0.25, 0.05, 0.05, 0.00, 0.45, 0.45),
    (0.25, 0.05, 0.15, 0.00, 0.45, 0.45),
    (0.05, 0.20, 0.00, 0.45, 0.45),
    (0.05, 0.00, 0.45, 0.45),
    (0.00, 0.45, 0.45),
    (0.00, 0.00),
    (0.75,),
)
CSR_SECTOR_CORR: dict[frozenset[str], float] = {
    frozenset({_SECTOR_ORDER[i], _SECTOR_ORDER[i + 1 + j]}): value
    for i, row in enumerate(_SECTOR_ROWS)
    for j, value in enumerate(row)
}
# Article 325aj, gamma(rating), as amended by CRR3.
CSR_RATING_CORR_DIFFERENT = 0.50

# Article 325am(1), Table 7 (Delegated Regulation (EU) 2021/424).
CSR_NCTP_RW: dict[str, float] = {
    "1": 0.009, "2": 0.015, "3": 0.020, "4": 0.020, "5": 0.008, "6": 0.012, "7": 0.012,
    "8": 0.014, "9": 0.01125, "10": 0.01875, "11": 0.025, "12": 0.025, "13": 0.010,
    "14": 0.015, "15": 0.015, "16": 0.0175, "17": 0.01575, "18": 0.02625, "19": 0.035,
    "20": 0.035, "21": 0.014, "22": 0.021, "23": 0.021, "24": 0.0245, "25": 0.035,
}
# Article 325an(1) and 325ao(1).
NCTP_TRANCHE_CORR = 0.40
NCTP_TENOR_CORR = 0.80
NCTP_BASIS_CORR = 0.999
NCTP_GAMMA = 0.0

# Article 325ap(1), Table 8 (Delegated Regulation (EU) 2021/424): spot and
# repo risk weights.
EQ_SPOT_RW: dict[str, float] = {
    "1": 0.55, "2": 0.60, "3": 0.45, "4": 0.55, "5": 0.30, "6": 0.35, "7": 0.40, "8": 0.50,
    "9": 0.70, "10": 0.50, "11": 0.70, "12": 0.15, "13": 0.25,
}
EQ_REPO_RW: dict[str, float] = {
    "1": 0.0055, "2": 0.0060, "3": 0.0045, "4": 0.0055, "5": 0.0030, "6": 0.0035, "7": 0.0040,
    "8": 0.0050, "9": 0.0070, "10": 0.0050, "11": 0.0070, "12": 0.0015, "13": 0.0025,
}
# Article 325aq(1), (2) and (4).
EQ_SPOT_REPO_CORR = 0.999


def _equity_base_corr(bucket: int) -> float:
    """Article 325aq(2): correlation of two names within one bucket."""
    if 1 <= bucket <= 4:
        return 0.15
    if 5 <= bucket <= 8:
        return 0.25
    if bucket == 9:
        return 0.075
    if bucket == 10:
        return 0.125
    if bucket in (12, 13):
        return 0.80
    raise ValueError(f"no intra-bucket equity correlation for bucket {bucket}")


# Article 325as, Table 9 (Delegated Regulation (EU) 2021/424, amended by
# CRR3: bucket 3 electricity, 3a EU ETS and 3b non-EU ETS carbon trading).
COM_RW: dict[str, float] = {
    "1": 0.30, "2": 0.35, "3": 0.60, "3A": 0.40, "3B": 0.60, "4": 0.80, "5": 0.40,
    "6": 0.45, "7": 0.20, "8": 0.35, "9": 0.25, "10": 0.35, "11": 0.50,
}
# Article 325at(3), Table 10. Buckets 3a and 3b keep the 40 % of bucket 3
# ("electricity and carbon trading"), which CRR3 did not amend.
COM_COMMODITY_CORR: dict[str, float] = {
    "1": 0.55, "2": 0.95, "3": 0.40, "3A": 0.40, "3B": 0.40, "4": 0.80, "5": 0.60,
    "6": 0.65, "7": 0.55, "8": 0.45, "9": 0.15, "10": 0.40, "11": 0.15,
}
# Article 325at(2).
COM_TENOR_CORR = 0.99
COM_BASIS_CORR = 0.999
# Delegated Regulation (EU) 2026/1221, Article 495r: the tenor correlation of
# EU ETS carbon trading is divided by 99.1 %.
COM_ETS_TENOR_DIVISOR = 0.991
COM_ETS_BUCKET = "3A"
# Article 325p(2).
COM_TENORS: frozenset[float] = frozenset({0.25, 0.5, 1.0, 2.0, 3.0, 5.0, 10.0, 15.0, 20.0, 30.0})
# Article 325au.
COM_GAMMA = 0.20


# --------------------------------------------------------------------------
# Data structures
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class Settings:
    """The settings of a case that change the delta calculation."""

    reporting_ccy: str = "EUR"
    girr_specified_on: bool = True
    fx_specified_on: bool = True
    girr_inflation_factor: str = "CURRENCY"
    csr_sec_other_added: bool = True
    com_spot_tenor: str = "CRR"
    offshore_ccy_map: bool = True
    fx_first_order_crosses: bool = False
    high_mult: float = 1.25
    low_mult: float = 0.75


@dataclass(frozen=True)
class DeltaRow:
    """One row of delta.csv."""

    id: str
    risk_class: str
    bucket: str
    qualifier: str
    sub_type: str
    tenor: float | None
    sensitivity: float


@dataclass(frozen=True)
class Factor:
    """A delta risk factor: the identity under which sensitivities net."""

    bucket: str
    label: str
    kind: str
    name: str
    curve: str
    tenor: float | None
    rw: float


@dataclass(frozen=True)
class WeightedFactor:
    """A risk factor with its net sensitivity and weighted sensitivity."""

    factor: Factor
    net: float
    ws: float


@dataclass(frozen=True)
class BucketResult:
    """K_b and S_b of one bucket in one scenario."""

    bucket: str
    label: str
    k_b: float
    s_b: float
    s_b_used: float
    other: bool
    outside: bool
    factors: int = 0  # the net risk factors of the bucket


@dataclass(frozen=True)
class ClassResult:
    """The delta charge of one risk class in one scenario."""

    risk_class: str
    scenario: str
    capital: float
    alternative_sb: bool
    buckets: tuple[BucketResult, ...]


# --------------------------------------------------------------------------
# Correlation scenarios (Article 325h(2); Delegated Regulation (EU) 2021/424)
# --------------------------------------------------------------------------


def scenario_correlation(value: float, scenario: str, settings: Settings) -> float:
    """Apply a correlation scenario to a medium correlation."""
    if scenario == "MEDIUM":
        return value
    if scenario == "HIGH":
        return min(settings.high_mult * value, 1.0)
    if scenario == "LOW":
        return max(2.0 * value - 1.0, settings.low_mult * value)
    raise ValueError(f"unknown scenario {scenario}")


# --------------------------------------------------------------------------
# Risk class specifications
# --------------------------------------------------------------------------


def _bucket_number(bucket: str) -> int:
    digits = "".join(ch for ch in bucket if ch.isdigit())
    return int(digits) if digits else -1


def _vertex(tenor: float | None, allowed: frozenset[float], row: DeltaRow) -> float:
    if tenor is None or not any(math.isclose(tenor, v) for v in allowed):
        raise ValueError(f"row {row.id}: tenor {tenor} is not a vertex of {row.risk_class}")
    return min(allowed, key=lambda v: abs(v - tenor))


class RiskClassSpec:
    """The risk factors, weights and correlations of one risk class."""

    def __init__(self, settings: Settings) -> None:
        self.settings = settings

    def factor(self, row: DeltaRow) -> Factor:
        """Map a row to its risk factor, with its bucket and risk weight."""
        raise NotImplementedError

    def rho(self, a: Factor, b: Factor) -> float:
        """Medium correlation of two different risk factors of one bucket."""
        raise NotImplementedError

    def gamma(self, b: str, c: str) -> float:
        """Medium correlation of two different buckets."""
        raise NotImplementedError

    def is_other(self, bucket: str) -> bool:
        """Whether K_b is the sum of absolute weighted sensitivities."""
        return False

    def is_outside(self, bucket: str) -> bool:
        """Whether K_b is added outside the square root of the risk class."""
        return False

    def sort_key(self, bucket: str) -> tuple[int, str]:
        """Order of the buckets in the output."""
        return (_bucket_number(bucket), bucket)


def map_currency(code: str, settings: Settings) -> str:
    """Map an offshore currency code to its currency (Article 325q(4))."""
    return OFFSHORE_MAP.get(code, code) if settings.offshore_ccy_map else code


class GirrSpec(RiskClassSpec):
    """General interest rate risk: Articles 325l, 325ae, 325af and 325ag."""

    def specified(self, ccy: str) -> bool:
        """Whether the divisor of Article 325ae(3) applies to a currency.

        The most liquid currencies of Annex I, the domestic currency (read as
        the reporting currency) and the ERM II currencies, which Article
        325bd(5a) adds to that sub-category.
        """
        if not self.settings.girr_specified_on:
            return False
        return ccy in MOST_LIQUID_CURRENCIES or ccy == self.settings.reporting_ccy or ccy in ERM2_NARROW_BAND

    def factor(self, row: DeltaRow) -> Factor:
        ccy = map_currency(row.bucket, self.settings)
        divisor = SQRT2 if self.specified(ccy) else 1.0
        kind = row.sub_type or "YIELD"
        if kind == "YIELD":
            tenor = _vertex(row.tenor, frozenset(GIRR_RW), row)
            return Factor(ccy, ccy, kind, row.qualifier, "", tenor, GIRR_RW[tenor] / divisor)
        if kind == "INFLATION":
            per_currency = self.settings.girr_inflation_factor.upper() == "CURRENCY"
            name = "INFLATION" if per_currency else row.qualifier
            return Factor(ccy, ccy, kind, name, "", None, GIRR_INFLATION_XCCY_RW / divisor)
        if kind == "XCCY":
            other = map_currency(row.qualifier, self.settings)
            return Factor(ccy, ccy, kind, other, "", None, GIRR_INFLATION_XCCY_RW / divisor)
        raise ValueError(f"row {row.id}: unknown GIRR sub_type {kind}")

    def rho(self, a: Factor, b: Factor) -> float:
        if a.kind == "XCCY" or b.kind == "XCCY":
            return 0.0
        if a.kind != b.kind:
            return GIRR_INFLATION_CORR
        if a.kind == "INFLATION":
            # Only reached with one inflation risk factor per curve.
            return GIRR_CURVE_CORR
        assert a.tenor is not None and b.tenor is not None
        tenor = 1.0
        if not math.isclose(a.tenor, b.tenor):
            gap = abs(a.tenor - b.tenor) / min(a.tenor, b.tenor)
            tenor = max(math.exp(-GIRR_THETA * gap), GIRR_TENOR_FLOOR)
        curve = 1.0 if a.name == b.name else GIRR_CURVE_CORR
        return tenor * curve

    def gamma(self, b: str, c: str) -> float:
        pair = {b, c}
        if "EUR" in pair and pair & set(ERM2_NARROW_BAND):
            return GIRR_GAMMA_ERM2
        return GIRR_GAMMA

    def sort_key(self, bucket: str) -> tuple[int, str]:
        return (0, bucket)


def csr_quality(bucket: int) -> str:
    """Credit quality category of a CSR bucket for gamma(rating).

    Bucket 1 is treated as credit quality steps 1 to 3 (Article 325aj, point
    (a)); buckets 2 to 10 are steps 1 to 3; 11 to 17 are steps 4 to 6 and
    unrated.
    """
    if 1 <= bucket <= 10:
        return "IG"
    if 11 <= bucket <= 17:
        return "HY"
    return {18: "OTHER", 19: "IG_INDEX", 20: "HY_INDEX"}.get(bucket, "UNKNOWN")


def csr_rating_corr(b: int, c: int) -> float:
    """gamma(rating) of Article 325aj as amended by CRR3."""
    if b == 18 or c == 18:
        return 1.0
    for index, other in ((b, c), (c, b)):
        if index == 19:
            return 1.0 if csr_quality(other) == "IG" else CSR_RATING_CORR_DIFFERENT
        if index == 20:
            return 1.0 if csr_quality(other) == "HY" else CSR_RATING_CORR_DIFFERENT
    return 1.0 if csr_quality(b) == csr_quality(c) else CSR_RATING_CORR_DIFFERENT


def csr_sector_corr(b: int, c: int) -> float:
    """gamma(sector) of Article 325aj, Table 5."""
    sb, sc = CSR_SECTOR[b], CSR_SECTOR[c]
    if sb == sc:
        return 1.0
    return CSR_SECTOR_CORR[frozenset({sb, sc})]


class CsrNonSecSpec(RiskClassSpec):
    """CSR non-securitisation: Articles 325m, 325ah, 325ai and 325aj."""

    weights: Mapping[str, float] = CSR_NS_RW
    basis_corr: float = CSR_NS_BASIS_CORR

    def aggregation_bucket(self, label: str) -> str:
        """Bucket 10 is one bucket with two weights (10A and 10B)."""
        return "10" if label in ("10A", "10B") else label

    def factor(self, row: DeltaRow) -> Factor:
        if row.bucket not in self.weights:
            raise ValueError(f"row {row.id}: unknown {row.risk_class} bucket {row.bucket}")
        tenor = _vertex(row.tenor, CSR_TENORS, row)
        curve = row.sub_type or "BOND"
        bucket = self.aggregation_bucket(row.bucket)
        return Factor(bucket, row.bucket, "CS", row.qualifier, curve, tenor, self.weights[row.bucket])

    def rho(self, a: Factor, b: Factor) -> float:
        if a.name == b.name:
            name = 1.0
        else:
            name = CSR_NAME_CORR if 1 <= _bucket_number(a.bucket) <= 18 else CSR_INDEX_NAME_CORR
        tenor = 1.0 if a.tenor == b.tenor else CSR_TENOR_CORR
        basis = 1.0 if a.curve == b.curve else self.basis_corr
        return name * tenor * basis

    def gamma(self, b: str, c: str) -> float:
        nb, nc = _bucket_number(b), _bucket_number(c)
        return csr_rating_corr(nb, nc) * csr_sector_corr(nb, nc)

    def is_other(self, bucket: str) -> bool:
        return bucket == "18"


class CsrCtpSpec(CsrNonSecSpec):
    """CSR securitisation in the ACTP: Articles 325n, 325ak and 325al."""

    weights: Mapping[str, float] = CSR_CTP_RW
    basis_corr: float = CSR_CTP_BASIS_CORR

    def aggregation_bucket(self, label: str) -> str:
        return label


class CsrNctpSpec(RiskClassSpec):
    """CSR securitisation not in the ACTP: Articles 325am, 325an and 325ao."""

    def factor(self, row: DeltaRow) -> Factor:
        if row.bucket not in CSR_NCTP_RW:
            raise ValueError(f"row {row.id}: unknown CSR_SEC_NCTP bucket {row.bucket}")
        tenor = _vertex(row.tenor, CSR_TENORS, row)
        curve = row.sub_type or "BOND"
        return Factor(row.bucket, row.bucket, "CS", row.qualifier, curve, tenor, CSR_NCTP_RW[row.bucket])

    def rho(self, a: Factor, b: Factor) -> float:
        tranche = 1.0 if a.name == b.name else NCTP_TRANCHE_CORR
        tenor = 1.0 if a.tenor == b.tenor else NCTP_TENOR_CORR
        basis = 1.0 if a.curve == b.curve else NCTP_BASIS_CORR
        return tranche * tenor * basis

    def gamma(self, b: str, c: str) -> float:
        return NCTP_GAMMA

    def is_other(self, bucket: str) -> bool:
        return bucket == "25"

    def is_outside(self, bucket: str) -> bool:
        return bucket == "25" and self.settings.csr_sec_other_added


class EquitySpec(RiskClassSpec):
    """Equity: Articles 325o, 325ap, 325aq and 325ar."""

    def factor(self, row: DeltaRow) -> Factor:
        if row.bucket not in EQ_SPOT_RW:
            raise ValueError(f"row {row.id}: unknown EQ bucket {row.bucket}")
        kind = row.sub_type or "SPOT"
        if kind == "SPOT":
            rw = EQ_SPOT_RW[row.bucket]
        elif kind == "REPO":
            rw = EQ_REPO_RW[row.bucket]
        else:
            raise ValueError(f"row {row.id}: unknown EQ sub_type {kind}")
        return Factor(row.bucket, row.bucket, kind, row.qualifier, "", None, rw)

    def rho(self, a: Factor, b: Factor) -> float:
        if a.name == b.name:
            return EQ_SPOT_REPO_CORR
        base = _equity_base_corr(_bucket_number(a.bucket))
        return base if a.kind == b.kind else base * EQ_SPOT_REPO_CORR

    def gamma(self, b: str, c: str) -> float:
        nb, nc = _bucket_number(b), _bucket_number(c)
        if nb == 11 or nc == 11:
            return 0.0
        if nb <= 10 and nc <= 10:
            return 0.15
        if nb >= 12 and nc >= 12:
            return 0.75
        return 0.45

    def is_other(self, bucket: str) -> bool:
        return bucket == "11"


class CommoditySpec(RiskClassSpec):
    """Commodity: Articles 325p, 325as, 325at, 325au and Article 495r."""

    def factor(self, row: DeltaRow) -> Factor:
        if row.bucket not in COM_RW:
            raise ValueError(f"row {row.id}: unknown COM bucket {row.bucket}")
        # a spot sensitivity has a tenor of 0 or blank (docs/contracts.md, In_Delta)
        tenor = 0.0 if row.tenor is None else row.tenor
        allowed = COM_TENORS
        if tenor == 0.0:
            if self.settings.com_spot_tenor.upper() == "CRR":
                tenor = min(COM_TENORS)
            else:
                allowed = COM_TENORS | {0.0}
        vertex = _vertex(tenor, allowed, row)
        return Factor(row.bucket, row.bucket, "COM", row.qualifier, row.sub_type, vertex, COM_RW[row.bucket])

    def rho(self, a: Factor, b: Factor) -> float:
        commodity = 1.0 if a.name == b.name else COM_COMMODITY_CORR[a.bucket]
        tenor = 1.0
        if a.tenor != b.tenor:
            tenor = COM_TENOR_CORR
            if a.bucket == COM_ETS_BUCKET:
                tenor = min(COM_TENOR_CORR / COM_ETS_TENOR_DIVISOR, 1.0)
        basis = 1.0 if a.curve == b.curve else COM_BASIS_CORR
        return commodity * tenor * basis

    def gamma(self, b: str, c: str) -> float:
        if b == "11" or c == "11":
            return 0.0
        return COM_GAMMA

    def is_other(self, bucket: str) -> bool:
        # Bucket 11 has an intra-bucket correlation (Table 10) and no
        # absolute-value rule in Article 325at.
        return False


def most_liquid_pair(a: str, b: str, first_order_crosses: bool) -> bool:
    """Whether a pair is in Annex II, or a first-order cross of listed pairs."""
    if frozenset({a, b}) in MOST_LIQUID_PAIRS:
        return True
    if not first_order_crosses:
        return False
    return any(
        frozenset({a, c}) in MOST_LIQUID_PAIRS and frozenset({c, b}) in MOST_LIQUID_PAIRS
        for pair in MOST_LIQUID_PAIRS
        for c in pair
        if c not in (a, b)
    )


class FxSpec(RiskClassSpec):
    """Foreign exchange: Articles 325q, 325av and 325aw."""

    def risk_weight(self, ccy: str) -> float:
        """Risk weight of the pair of a currency and the reporting currency."""
        reporting = self.settings.reporting_ccy
        if ccy == reporting:
            return 0.0
        pair = {ccy, reporting}
        if "EUR" in pair:
            for erm2, band in ERM2_NARROW_BAND.items():
                if erm2 in pair:
                    return band
        if self.settings.fx_specified_on and most_liquid_pair(ccy, reporting, self.settings.fx_first_order_crosses):
            return FX_RW / SQRT2
        return FX_RW

    def factor(self, row: DeltaRow) -> Factor:
        ccy = map_currency(row.bucket, self.settings)
        return Factor(ccy, ccy, "FX", ccy, "", None, self.risk_weight(ccy))

    def rho(self, a: Factor, b: Factor) -> float:
        raise ValueError("an FX bucket holds a single risk factor")

    def gamma(self, b: str, c: str) -> float:
        return FX_GAMMA

    def sort_key(self, bucket: str) -> tuple[int, str]:
        return (0, bucket)


SPECS: dict[str, type[RiskClassSpec]] = {
    "GIRR": GirrSpec,
    "CSR_NS": CsrNonSecSpec,
    "CSR_SEC_NCTP": CsrNctpSpec,
    "CSR_SEC_CTP": CsrCtpSpec,
    "EQ": EquitySpec,
    "COM": CommoditySpec,
    "FX": FxSpec,
}


# --------------------------------------------------------------------------
# Aggregation (Article 325f)
# --------------------------------------------------------------------------


def weighted_sensitivities(spec: RiskClassSpec, rows: Iterable[DeltaRow]) -> dict[str, list[WeightedFactor]]:
    """Net the sensitivities per risk factor and weight them (325f(5) and (6))."""
    net: dict[Factor, float] = {}
    for row in rows:
        factor = spec.factor(row)
        net[factor] = net.get(factor, 0.0) + row.sensitivity
    buckets: dict[str, list[WeightedFactor]] = {}
    for factor, value in net.items():
        buckets.setdefault(factor.bucket, []).append(WeightedFactor(factor, value, factor.rw * value))
    return buckets


def bucket_k(spec: RiskClassSpec, bucket: str, factors: Sequence[WeightedFactor], scenario: str) -> float:
    """K_b of Article 325f(7), or the sum of absolute values of an other bucket."""
    if spec.is_other(bucket):
        return sum(abs(f.ws) for f in factors)
    total = sum(f.ws * f.ws for f in factors)
    for i, fi in enumerate(factors):
        for fj in factors[i + 1:]:
            corr = scenario_correlation(spec.rho(fi.factor, fj.factor), scenario, spec.settings)
            total += 2.0 * corr * fi.ws * fj.ws
    return math.sqrt(max(total, 0.0))


def _across(spec: RiskClassSpec, keys: Sequence[str], k: Mapping[str, float], s: Mapping[str, float],
            scenario: str) -> float:
    total = sum(k[b] * k[b] for b in keys)
    for i, b in enumerate(keys):
        for c in keys[i + 1:]:
            gamma = scenario_correlation(spec.gamma(b, c), scenario, spec.settings)
            total += 2.0 * gamma * s[b] * s[c]
    return total


def aggregate(spec: RiskClassSpec, risk_class: str, buckets: Mapping[str, Sequence[WeightedFactor]],
              scenario: str) -> ClassResult:
    """The risk class charge of Article 325f(8) in one scenario."""
    keys = sorted(buckets, key=spec.sort_key)
    inside = [b for b in keys if not spec.is_outside(b)]
    k = {b: bucket_k(spec, b, buckets[b], scenario) for b in keys}
    s = {b: sum(f.ws for f in buckets[b]) for b in keys}
    total = _across(spec, inside, k, s, scenario)
    used = dict(s)
    alternative = total < 0.0
    if alternative:
        used = {b: max(min(s[b], k[b]), -k[b]) for b in keys}
        total = _across(spec, inside, k, used, scenario)
    capital = math.sqrt(max(total, 0.0)) + sum(k[b] for b in keys if spec.is_outside(b))
    results = tuple(
        BucketResult(
            bucket=b,
            label="+".join(sorted({f.factor.label for f in buckets[b]})),
            k_b=k[b],
            s_b=s[b],
            s_b_used=used[b],
            other=spec.is_other(b),
            outside=spec.is_outside(b),
            factors=len(buckets[b]),
        )
        for b in keys
    )
    return ClassResult(risk_class, scenario, capital, alternative, results)


def compute(rows: Iterable[DeltaRow], settings: Settings) -> list[ClassResult]:
    """Delta charge of every risk class in every scenario."""
    by_class: dict[str, list[DeltaRow]] = {rc: [] for rc in RISK_CLASSES}
    for row in rows:
        if row.risk_class not in by_class:
            raise ValueError(f"row {row.id}: unknown risk class {row.risk_class}")
        by_class[row.risk_class].append(row)
    results: list[ClassResult] = []
    for risk_class in RISK_CLASSES:
        spec = SPECS[risk_class](settings)
        buckets = weighted_sensitivities(spec, by_class[risk_class])
        for scenario in SCENARIOS:
            results.append(aggregate(spec, risk_class, buckets, scenario))
    return results


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def _bool(value: str) -> bool:
    return value.strip().upper() in ("TRUE", "1", "YES")


def read_settings(params_csv: Path) -> Settings:
    """Read the settings rows of params.csv."""
    values: dict[str, str] = {}
    with params_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.reader(handle):
            if len(record) >= 3 and record[0] == "settings":
                values[record[1]] = record[2]
    default = Settings()
    return Settings(
        reporting_ccy=values.get("reporting_ccy", default.reporting_ccy).strip().upper(),
        girr_specified_on=_bool(values.get("girr_specified_on", "TRUE")),
        fx_specified_on=_bool(values.get("fx_specified_on", "TRUE")),
        girr_inflation_factor=values.get("girr_inflation_factor", default.girr_inflation_factor),
        csr_sec_other_added=_bool(values.get("csr_sec_other_added", "TRUE")),
        com_spot_tenor=values.get("com_spot_tenor", default.com_spot_tenor),
        offshore_ccy_map=_bool(values.get("offshore_ccy_map", "TRUE")),
        fx_first_order_crosses=_bool(values.get("fx_first_order_crosses", "FALSE")),
        high_mult=float(values.get("high_mult", default.high_mult)),
        low_mult=float(values.get("low_mult", default.low_mult)),
    )


def read_rejected(manifest_json: Path) -> set[str]:
    """The delta row IDs the manifest lists as rejected."""
    if not manifest_json.exists():
        return set()
    manifest = json.loads(manifest_json.read_text(encoding="utf-8"))
    rejected = manifest.get("rejected", {})
    if isinstance(rejected, dict):
        return {str(item) for item in rejected.get("delta", [])}
    return set()


def read_delta(delta_csv: Path, rejected: set[str]) -> list[DeltaRow]:
    """Read delta.csv, skipping the rejected rows."""
    rows: list[DeltaRow] = []
    with delta_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.DictReader(handle):
            if record["id"] in rejected:
                continue
            tenor_text = (record.get("tenor") or "").strip()
            rows.append(
                DeltaRow(
                    id=record["id"],
                    risk_class=record["risk_class"].strip().upper(),
                    bucket=record["bucket"].strip().upper(),
                    qualifier=record["qualifier"].strip().upper(),
                    sub_type=(record.get("sub_type") or "").strip().upper(),
                    tenor=float(tenor_text) if tenor_text else None,
                    sensitivity=float(record["sensitivity"]),
                )
            )
    return rows


def result_rows(results: Iterable[ClassResult]) -> list[list[str]]:
    """The output rows in the results format of the benchmark."""
    out: list[list[str]] = []
    for result in results:
        note = "ALT_SB" if result.alternative_sb else ""
        out.append(["risk_class", result.risk_class, "DELTA", result.scenario, "", "", "capital",
                    repr(result.capital), note])
        for bucket in result.buckets:
            notes = [n for n, flag in (("OTHER", bucket.other), ("OUTSIDE", bucket.outside)) if flag]
            k_note = ";".join(notes)
            s_note = ";".join(notes + (["ALT_SB"] if result.alternative_sb else []))
            prefix = ["bucket", result.risk_class, "DELTA", result.scenario, bucket.label, ""]
            out.append(prefix + ["K_b", repr(bucket.k_b), k_note])
            out.append(prefix + ["S_b", repr(bucket.s_b_used), s_note])
            out.append(prefix + ["risk_factors", str(bucket.factors), ""])
    return out


def run_case(case_dir: Path, out_csv: Path) -> list[ClassResult]:
    """Compute a case folder and write its results."""
    settings = read_settings(case_dir / "params.csv")
    rejected = read_rejected(case_dir / "manifest.json")
    rows = read_delta(case_dir / "delta.csv", rejected)
    results = compute(rows, settings)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"])
        writer.writerows(result_rows(results))
    return results


def main(argv: Sequence[str]) -> int:
    """Command line entry point."""
    if len(argv) != 2:
        print("usage: analytical_delta.py CASE_DIR OUT_CSV", file=sys.stderr)
        return 2
    run_case(Path(argv[0]), Path(argv[1]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
