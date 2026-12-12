"""Regulatory default parameters typed independently of src/modules/M_Setup.bas.

Used to spot-check the parameter sheets the VBA setup writes and to build
self-contained parameter sets for hand-calculated tests. Values follow the
Basel Framework MAR21-MAR23 (in force 1 January 2023), checked against the
BIS text on 2026-10-17; review them against the regulation that applies.
The CSR non-securitization values follow CRR Articles 325ah-325aj
(consolidated text 02013R0575-20270101, read on 2026-12-12): the rest moves
to the CRR area by area (docs/crr3-differences.md).
"""

from __future__ import annotations

import math

from frtb_reference import Params

GIRR_RW = {0.25: 0.017, 0.5: 0.017, 1: 0.016, 2: 0.013, 3: 0.012, 5: 0.011, 10: 0.011, 15: 0.011, 20: 0.011, 30: 0.011}

# CRR Article 325ah, Table 4. label: (rating group, sector group, type, rw).
# Bucket 10 has a risk weight per credit quality step: sub-buckets 10A (step 1)
# and 10B (steps 2 to 3). A sector group is named by its lowest bucket (Table 5).
CSR_BUCKETS = {
    "1": ("ANY", "1", "NAME", 0.005), "2": ("CQS1_3", "1", "NAME", 0.005), "3": ("CQS1_3", "3", "NAME", 0.01),
    "4": ("CQS1_3", "4", "NAME", 0.05), "5": ("CQS1_3", "5", "NAME", 0.03), "6": ("CQS1_3", "6", "NAME", 0.03),
    "7": ("CQS1_3", "7", "NAME", 0.02), "8": ("CQS1_3", "8", "NAME", 0.015), "9": ("CQS1_3", "9", "NAME", 0.01),
    "10A": ("CQS1_3", "9", "NAME", 0.015), "10B": ("CQS1_3", "9", "NAME", 0.025),
    "11": ("CQS4_6", "1", "NAME", 0.02), "12": ("CQS4_6", "3", "NAME", 0.04), "13": ("CQS4_6", "4", "NAME", 0.12),
    "14": ("CQS4_6", "5", "NAME", 0.07), "15": ("CQS4_6", "6", "NAME", 0.085), "16": ("CQS4_6", "7", "NAME", 0.055),
    "17": ("CQS4_6", "8", "NAME", 0.05), "18": ("OTHER", "18", "OTHER", 0.12),
    "19": ("IDX_IG", "19", "INDEX", 0.015), "20": ("IDX_HY", "20", "INDEX", 0.05),
}

# Upper triangle of CRR Article 325aj, Table 5: buckets 1, 2 and 11; 3 and 12; 4 and 13;
# 5 and 14; 6 and 15; 7 and 16; 8 and 17; 9 and 10; 18; 19; 20
CSR_SECTOR_GROUPS = ["1", "3", "4", "5", "6", "7", "8", "9", "18", "19", "20"]
CSR_SECTOR_UPPER: list[list[float]] = [
    [1, 0.75, 0.10, 0.20, 0.25, 0.20, 0.15, 0.10, 0, 0.45, 0.45],
    [1, 0.05, 0.15, 0.20, 0.15, 0.10, 0.10, 0, 0.45, 0.45],
    [1, 0.05, 0.15, 0.20, 0.05, 0.20, 0, 0.45, 0.45],
    [1, 0.20, 0.25, 0.05, 0.05, 0, 0.45, 0.45],
    [1, 0.25, 0.05, 0.15, 0, 0.45, 0.45],
    [1, 0.05, 0.20, 0, 0.45, 0.45],
    [1, 0.05, 0, 0.45, 0.45],
    [1, 0, 0.45, 0.45],
    [1, 0, 0],
    [1, 0.75],
    [1],
]

# Upper triangle of the rating factor of CRR Article 325aj by rating group: 50% between
# groups of different credit quality, 1 with the other sector (point (b)). Bucket 1 (ANY)
# has steps 1 to 3 against a named bucket (point (a)) and neither category against an
# index (points (c) and (d), decision O3).
CSR_RATING_GROUPS = ["ANY", "CQS1_3", "CQS4_6", "OTHER", "IDX_IG", "IDX_HY"]
CSR_RATING_UPPER: list[list[float]] = [
    [1, 1, 0.5, 1, 0.5, 0.5],
    [1, 0.5, 1, 1, 0.5],
    [1, 1, 0.5, 1],
    [1, 1, 1],
    [1, 0.5],
    [1],
]


def csr_rating_325aj(b: int, c: int) -> float:
    """gamma(rating) of CRR Article 325aj by bucket number, read from the text.

    Buckets 2-10 have credit quality steps 1 to 3 and 11-17 steps 4 to 6 (or
    unrated); bucket 1 has any credit quality. (a) and (b) as written; (c) and
    (d) literally: bucket 1 is in neither category there, and 19 against 20
    is 50% (decision O3).
    """
    def high(x):
        return 2 <= x <= 10

    def low(x):
        return 11 <= x <= 17

    if 18 in (b, c):
        return 1.0
    if b <= 17 and c <= 17:
        same = (high(b) or b == 1) == (high(c) or c == 1)
        return 1.0 if same else 0.5
    index, other = (b, c) if b >= 19 else (c, b)
    if index == 19:
        return 1.0 if high(other) else 0.5
    return 1.0 if low(other) else 0.5


# bucket: (type, spot rw, rho between names)
EQ_BUCKETS = {
    1: ("NAME", 0.55, 0.15), 2: ("NAME", 0.60, 0.15), 3: ("NAME", 0.45, 0.15), 4: ("NAME", 0.55, 0.15),
    5: ("NAME", 0.30, 0.25), 6: ("NAME", 0.35, 0.25), 7: ("NAME", 0.40, 0.25), 8: ("NAME", 0.50, 0.25),
    9: ("NAME", 0.70, 0.075), 10: ("NAME", 0.50, 0.125), 11: ("OTHER", 0.70, 0.0),
    12: ("INDEX", 0.15, 0.80), 13: ("INDEX", 0.25, 0.80),
}

# bucket: (rw, rho between commodities)
COM_BUCKETS = {
    1: (0.30, 0.55), 2: (0.35, 0.95), 3: (0.60, 0.40), 4: (0.80, 0.80), 5: (0.40, 0.60), 6: (0.45, 0.65),
    7: (0.20, 0.55), 8: (0.35, 0.45), 9: (0.25, 0.15), 10: (0.35, 0.40), 11: (0.50, 0.15),
}

DRC_RW = {"AAA": 0.005, "AA": 0.02, "A": 0.03, "BBB": 0.06, "BB": 0.15, "B": 0.30, "CCC": 0.50,
          "UNRATED": 0.15, "DEFAULTED": 1.0}
DRC_SENIORITY = {"EQUITY": (1, 1.0), "NON_SENIOR": (2, 1.0), "SENIOR": (3, 0.75), "COVERED": (4, 0.25)}


def eq_gamma(b: int, c: int) -> float:
    if b == c:
        return 1.0
    if 11 in (b, c):
        return 0.0
    if b >= 12 and c >= 12:
        return 0.75
    if b >= 12 or c >= 12:
        return 0.45
    return 0.15


def com_gamma(b: int, c: int) -> float:
    if b == c:
        return 1.0
    return 0.0 if 11 in (b, c) else 0.20


def csr_rating() -> dict[tuple[str, str], float]:
    out: dict[tuple[str, str], float] = {}
    for i, row in enumerate(CSR_RATING_UPPER):
        for k, v in enumerate(row):
            j = i + k
            out[(CSR_RATING_GROUPS[i], CSR_RATING_GROUPS[j])] = float(v)
            out[(CSR_RATING_GROUPS[j], CSR_RATING_GROUPS[i])] = float(v)
    return out


def csr_sector() -> dict[tuple[str, str], float]:
    out: dict[tuple[str, str], float] = {}
    for i, row in enumerate(CSR_SECTOR_UPPER):
        for k, v in enumerate(row):
            j = i + k
            out[(CSR_SECTOR_GROUPS[i], CSR_SECTOR_GROUPS[j])] = float(v)
            out[(CSR_SECTOR_GROUPS[j], CSR_SECTOR_GROUPS[i])] = float(v)
    return out


def build_params() -> Params:
    p = Params()
    # Equity large cap and indices (1-8, 12, 13): 20 days; small cap and other (9-11): 60 days
    p.vega_lh = [("GIRR", "*", 60), ("CSR_NS", "*", 120), ("EQ", "*", 20), ("EQ", "9", 60), ("EQ", "10", 60),
                 ("EQ", "11", 60), ("COM", "*", 120), ("FX", "*", 40)]
    p.vertices = {
        "GIRR_TENORS": [0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30],
        "CSR_TENORS": [0.5, 1, 3, 5, 10],
        "COM_TENORS": [0, 0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30],
        "VEGA_MATURITIES": [0.5, 1, 3, 5, 10],
    }
    p.girr_rw = {float(k): v for k, v in GIRR_RW.items()}
    p.girr = {"THETA": 0.03, "RHO_FLOOR": 0.40, "RHO_DIFF_CURVE": 0.999, "RHO_INFLATION": 0.40, "RHO_XCCY": 0.0,
              "RW_INFLATION": 0.016, "RW_XCCY": 0.016, "GAMMA": 0.50, "SPECIFIED_DIVISOR": math.sqrt(2)}
    p.girr_specified = {"EUR", "USD", "GBP", "AUD", "JPY", "SEK", "CAD"}
    p.csr_buckets = {b: {"rating": q, "group": g, "type": t, "rw": rw} for b, (q, g, t, rw) in CSR_BUCKETS.items()}
    p.csr = {"RHO_NAME": 0.35, "RHO_NAME_INDEX": 0.80, "RHO_TENOR": 0.65, "RHO_BASIS": 0.999}
    p.csr_sector = csr_sector()
    p.csr_rating = csr_rating()
    p.eq_buckets = {str(b): {"type": t, "rw_spot": rw, "rw_repo": rw / 100, "rho": rho} for b, (t, rw, rho) in EQ_BUCKETS.items()}
    p.eq = {"RHO_SPOT_REPO": 0.999}
    p.eq_gamma = {(str(b), str(c)): eq_gamma(b, c) for b in range(1, 14) for c in range(1, 14)}
    p.com_buckets = {str(b): {"rw": rw, "rho": rho} for b, (rw, rho) in COM_BUCKETS.items()}
    p.com = {"RHO_TENOR": 0.99, "RHO_BASIS": 0.999}
    p.com_gamma = {(str(b), str(c)): com_gamma(b, c) for b in range(1, 12) for c in range(1, 12)}
    p.fx = {"RW": 0.15, "GAMMA": 0.60, "SPECIFIED_DIVISOR": math.sqrt(2), "CURVATURE_DIVISOR": 1.5}
    p.fx_pairs = {"USD/EUR", "USD/JPY", "USD/GBP", "USD/AUD", "USD/CAD", "USD/CHF", "USD/MXN", "USD/CNY",
                  "USD/NZD", "USD/RUB", "USD/HKD", "USD/SGD", "USD/TRY", "USD/KRW", "USD/SEK", "USD/ZAR",
                  "USD/INR", "USD/NOK", "USD/BRL", "EUR/JPY", "EUR/GBP", "EUR/CHF", "JPY/AUD"}
    p.drc_rw = dict(DRC_RW)
    p.drc_seniority = dict(DRC_SENIORITY)
    p.drc = {"MIN_MATURITY": 0.25, "MAX_MATURITY": 1.0}
    p.drc_buckets = ["CORP", "SOV", "LGM"]
    p.rrao_rw = {"EXOTIC": 0.01, "OTHER": 0.001}
    return p
