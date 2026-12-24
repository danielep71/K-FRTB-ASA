"""Regulatory default parameters typed independently of src/modules/M_Setup.bas.

Used to spot-check the parameter sheets the VBA setup writes and to build
self-contained parameter sets for hand-calculated tests. Values follow the
CRR, Articles 325c to 325ay (consolidated text 02013R0575-20270101), with
Delegated Regulations (EU) 2022/2058 and 2026/1221, read on 2026-12-12
(docs/crr3-differences.md); review them against the regulation that applies.
"""

from __future__ import annotations

import math

from frtb_reference import Params

# CRR Article 325ae(1), Table 3.
GIRR_RW = {0.25: 0.017, 0.5: 0.017, 1: 0.016, 2: 0.013, 3: 0.012, 5: 0.011, 10: 0.011, 15: 0.011, 20: 0.011, 30: 0.011}

# Delegated Regulation (EU) 2022/2058, Annex I: the most liquid currencies (CRR Article 325ae(3)).
MOST_LIQUID_CURRENCIES = {"EUR", "USD", "GBP", "JPY", "AUD", "SEK", "CAD"}

# Delegated Regulation (EU) 2022/2058, Annex II: the 202 most liquid currency
# pairs (CRR Article 325av(4)), in the order of the annex.
MOST_LIQUID_PAIRS = """
    EUR/USD, EUR/JPY, EUR/GBP, EUR/CHF, EUR/CAD, EUR/MXN, EUR/CNY, EUR/NZD, EUR/RUB, EUR/HKD, EUR/SGD, EUR/TRY,
    EUR/KRW, EUR/SEK, EUR/ZAR, EUR/INR, EUR/NOK, EUR/BRL, EUR/AUD, USD/JPY, USD/GBP, USD/AUD, USD/CAD, USD/CHF,
    USD/MXN, USD/CNY, USD/NZD, USD/RUB, USD/HKD, USD/SGD, USD/TRY, USD/KRW, USD/SEK, USD/ZAR, USD/INR, USD/NOK,
    USD/BRL, USD/DKK, USD/BGN, USD/HRK, JPY/GBP, JPY/CAD, JPY/CHF, JPY/MXN, JPY/CNY, JPY/NZD, JPY/RUB, JPY/HKD,
    JPY/SGD, JPY/TRY, JPY/KRW, JPY/SEK, JPY/ZAR, JPY/INR, JPY/NOK, JPY/BRL, JPY/DKK, JPY/AUD, JPY/BGN, JPY/HRK,
    GBP/AUD, GBP/CAD, GBP/CHF, GBP/MXN, GBP/CNY, GBP/NZD, GBP/RUB, GBP/HKD, GBP/SGD, GBP/TRY, GBP/KRW, GBP/SEK,
    GBP/ZAR, GBP/INR, GBP/NOK, GBP/BRL, GBP/DKK, GBP/BGN, GBP/HRK, AUD/CAD, AUD/CHF, AUD/MXN, AUD/CNY, AUD/NZD,
    AUD/RUB, AUD/HKD, AUD/SGD, AUD/TRY, AUD/KRW, AUD/SEK, AUD/ZAR, AUD/INR, AUD/NOK, AUD/BRL, CAD/CHF, CAD/MXN,
    CAD/CNY, CAD/NZD, CAD/RUB, CAD/HKD, CAD/SGD, CAD/TRY, CAD/KRW, CAD/SEK, CAD/ZAR, CAD/INR, CAD/NOK, CAD/BRL,
    CHF/MXN, CHF/CNY, CHF/NZD, CHF/RUB, CHF/HKD, CHF/SGD, CHF/TRY, CHF/KRW, CHF/SEK, CHF/ZAR, CHF/INR, CHF/NOK,
    CHF/BRL, CHF/DKK, CHF/BGN, CHF/HRK, MXN/CNY, MXN/NZD, MXN/RUB, MXN/HKD, MXN/SGD, MXN/TRY, MXN/KRW, MXN/SEK,
    MXN/ZAR, MXN/INR, MXN/NOK, MXN/BRL, CNY/NZD, CNY/RUB, CNY/HKD, CNY/SGD, CNY/TRY, CNY/KRW, CNY/SEK, CNY/ZAR,
    CNY/INR, CNY/NOK, CNY/BRL, NZD/RUB, NZD/HKD, NZD/SGD, NZD/TRY, NZD/KRW, NZD/SEK, NZD/ZAR, NZD/INR, NZD/NOK,
    NZD/BRL, RUB/HKD, RUB/SGD, RUB/TRY, RUB/KRW, RUB/SEK, RUB/ZAR, RUB/INR, RUB/NOK, RUB/BRL, HKD/SGD, HKD/TRY,
    HKD/KRW, HKD/SEK, HKD/ZAR, HKD/INR, HKD/NOK, HKD/BRL, SGD/TRY, SGD/KRW, SGD/SEK, SGD/ZAR, SGD/INR, SGD/NOK,
    SGD/BRL, TRY/KRW, TRY/SEK, TRY/ZAR, TRY/INR, TRY/NOK, TRY/BRL, KRW/SEK, KRW/ZAR, KRW/INR, KRW/NOK, KRW/BRL,
    SEK/ZAR, SEK/INR, SEK/NOK, SEK/BRL, ZAR/INR, ZAR/NOK, ZAR/BRL, INR/NOK, INR/BRL, NOK/BRL
"""

# ERM II currencies and their fluctuation band against the euro, on 2026-12-12:
# the Danish krone, +/-2.25% (docs/crr3-differences.md, decision O8). The band
# is narrower than the standard +/-15%, so it is the FX risk weight (CRR Article
# 325av(3)) and the GIRR gamma with the euro is 80% (Article 325ag(2)).
ERM2_BANDS = {"DKK": 0.0225}
ERM2_STANDARD_BAND = 0.15

# The currencies a GIRR or FX bucket may name (CURRENCIES on P_General, #532): the active
# currencies of ISO 4217, List One published on 2026-09-17, without fund codes, precious
# metals, units of account and test codes, and BGN and HRK, which Annex II above still names.
CURRENCIES = set("""
    AED AFN ALL AMD AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BRL BSD BTN
    BWP BYN BZD CAD CDF CHF CLP CNY COP CRC CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB
    EUR FJD FKP GBP GEL GHS GIP GMD GNF GTQ GYD HKD HNL HRK HTG HUF IDR ILS INR IQD
    IRR ISK JMD JOD JPY KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR LRD LSL LYD
    MAD MDL MGA MKD MMK MNT MOP MRU MUR MVR MWK MXN MYR MZN NAD NGN NIO NOK NPR NZD
    OMR PAB PEN PGK PHP PKR PLN PYG QAR RON RSD RUB RWF SAR SBD SCR SDG SEK SGD SHP
    SLE SOS SRD SSP STN SVC SYP SZL THB TJS TMT TND TOP TRY TTD TWD TZS UAH UGX USD
    UYU UZS VED VES VND VUV WST XAF XCD XCG XOF XPF YER ZAR ZMW ZWG
""".split())

# CURRENCY_MAP on P_General (#640): an offshore code read as its onshore currency, CRR Article
# 325q(4), and the precious metals of ISO 4217 in commodity bucket 7, CRR Article 325as, Table 9.
CURRENCY_MAP = {"CNH": "CNY"}
CURRENCY_MAP_COM = {"XAU": "7", "XAG": "7", "XPT": "7", "XPD": "7"}


def most_liquid_pairs() -> set[str]:
    return {pair.strip() for pair in MOST_LIQUID_PAIRS.split(",")}


def _pair(a: str, b: str) -> tuple[str, str]:
    return (a, b) if a <= b else (b, a)


def erm2_fx_rw() -> dict[tuple[str, str], tuple[str, float]]:
    """CRR Article 325av(2) and (3): the band when it is narrower than the standard
    one, otherwise the general risk weight divided by 3."""
    out: dict[tuple[str, str], tuple[str, float]] = {}
    for ccy, band in ERM2_BANDS.items():
        out[_pair("EUR", ccy)] = ("RW", band) if band < ERM2_STANDARD_BAND else ("DIVISOR", 3.0)
    return out


def erm2_girr_gamma() -> dict[tuple[str, str], float]:
    """CRR Article 325ag(2): 80% between the euro and a currency of Article 325av(3)."""
    return {_pair("EUR", ccy): 0.80 for ccy, band in ERM2_BANDS.items() if band < ERM2_STANDARD_BAND}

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

# CRR Article 325am, Table 7: securitization positions not included in the ACTP. One risk
# weight per bucket, for every tenor. Buckets 1-8 senior with credit quality step 1 to 10,
# 9-16 non-senior with step 1 to 10, 17-24 step 11 to 17 and unrated, each over RMBS prime,
# mid-prime and sub-prime, CMBS, ABS student loans, credit cards and auto, CLO non-ACTP;
# bucket 25 is the other sector.
CSR_SEC_NCTP_RW = {
    1: 0.009, 2: 0.015, 3: 0.02, 4: 0.02, 5: 0.008, 6: 0.012, 7: 0.012, 8: 0.014,
    9: 0.01125, 10: 0.01875, 11: 0.025, 12: 0.025, 13: 0.01, 14: 0.015, 15: 0.015, 16: 0.0175,
    17: 0.01575, 18: 0.02625, 19: 0.035, 20: 0.035, 21: 0.014, 22: 0.021, 23: 0.021, 24: 0.0245,
    25: 0.035,
}

# CRR Article 325ak, Table 6: securitization positions included in the ACTP. Bucket ->
# (rating group, sector group of Table 5, type, risk weight), one weight for every tenor. Bucket 1
# any credit quality, 2-10 credit quality step 1 to 10, 11-17 step 11 to 17, 18 other sector.
CSR_SEC_CTP_BUCKETS = {
    1: ("ANY", "1", 0.04), 2: ("CQS1_10", "1", 0.04), 3: ("CQS1_10", "3", 0.04), 4: ("CQS1_10", "4", 0.08),
    5: ("CQS1_10", "5", 0.05), 6: ("CQS1_10", "6", 0.04), 7: ("CQS1_10", "7", 0.03), 8: ("CQS1_10", "8", 0.02),
    9: ("CQS1_10", "9", 0.03), 10: ("CQS1_10", "9", 0.06), 11: ("CQS11_17", "1", 0.13), 12: ("CQS11_17", "3", 0.13),
    13: ("CQS11_17", "4", 0.16), 14: ("CQS11_17", "5", 0.10), 15: ("CQS11_17", "6", 0.12),
    16: ("CQS11_17", "7", 0.12), 17: ("CQS11_17", "8", 0.12), 18: ("OTHER", "18", 0.13),
}


def csr_ctp_rating() -> dict[tuple[str, str], float]:
    """Article 325al(2), which takes Article 325aj, points (a) and (b): 1 within a credit
    quality category of Table 6 (bucket 1 with steps 1 to 10), 50% across them, 1 with
    the other sector."""
    high = {"ANY", "CQS1_10"}
    out = {}
    for a in ("ANY", "CQS1_10", "CQS11_17", "OTHER"):
        for b in ("ANY", "CQS1_10", "CQS11_17", "OTHER"):
            same = "OTHER" in (a, b) or (a in high) == (b in high)
            out[(a, b)] = 1.0 if same else 0.5
    return out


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

# CRR Article 325as, Table 9, and Article 325at(3), Table 10: bucket: (rw, rho between commodities).
# Table 10 has one row 3, "electricity and carbon trading", for buckets 3, 3A and 3B (decision O5).
COM_BUCKETS = {
    "1": (0.30, 0.55), "2": (0.35, 0.95), "3": (0.60, 0.40), "3A": (0.40, 0.40), "3B": (0.60, 0.40),
    "4": (0.80, 0.80), "5": (0.40, 0.60), "6": (0.45, 0.65), "7": (0.20, 0.55), "8": (0.35, 0.45),
    "9": (0.25, 0.15), "10": (0.35, 0.40), "11": (0.50, 0.15),
}
# Delegated Regulation (EU) 2026/1221, Article 495r: until December 31, 2029 the tenor correlation
# is divided by 99.1% for EU ETS carbon trading
COM_TENOR_DIVISOR = {"3A": 0.991}

# CRR Article 325y(1), Table 2, by credit quality step; ZERO_RW is the 0% of Article 325y(2)
DRC_RW = {"CQS1": 0.005, "CQS2": 0.03, "CQS3": 0.06, "CQS4": 0.15, "CQS5": 0.30, "CQS6": 0.50,
          "UNRATED": 0.15, "DEFAULTED": 1.0, "ZERO_RW": 0.0}
# CRR Article 325u(3): 1.0% exotic underlyings, 0.1% other residual risks. A multiplier of 0:
# the instruments of Delegated Regulation (EU) 2026/1221, Article 495p (future realized
# volatility is an exotic underlying, Delegated Regulation (EU) 2022/2328), until December 31,
# 2029, and the hedges of CRR Article 325u(4a), until December 31, 2032.
RRAO = {"EXOTIC": (0.01, 1.0), "OTHER": (0.001, 1.0), "REALIZED_VOL": (0.01, 0.0), "BERMUDAN": (0.001, 0.0),
        "CMS_SPREAD": (0.001, 0.0), "EXOTIC_HEDGE": (0.01, 0.0), "OTHER_HEDGE": (0.001, 0.0)}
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


def com_gamma(b: str, c: str) -> float:
    """CRR Article 325au: 20% within bucket numbers 1 to 10, 3A and 3B included; 0% with 11."""
    if b == c:
        return 1.0
    return 0.0 if "11" in (b, c) else 0.20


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


# CRR Article 325aa(4): one bucket for corporates and one per region for each of the 11 asset
# classes, named as DRC_SEC_BUCKETS on P_DRC
DRC_SEC_ASSET_CLASSES = ("ABCP", "AUTO", "RMBS", "CREDIT_CARDS", "CMBS", "CLO", "CDO_SQUARED", "SME",
                         "STUDENT_LOANS", "OTHER_RETAIL", "OTHER_WHOLESALE")
DRC_SEC_REGIONS = ("ASIA", "EUROPE", "NORTH_AMERICA", "REST_OF_WORLD")
DRC_SEC_BUCKETS = ["CORPORATE"] + [f"{a}_{r}" for a in DRC_SEC_ASSET_CLASSES for r in DRC_SEC_REGIONS]


def build_params() -> Params:
    p = Params()
    # CRR Articles 325ae(3) and 325av(4): the division by sqrt(2) is not a discretion
    p.girr_specified_on = True
    p.fx_specified_on = True
    p.currencies = set(CURRENCIES)
    p.currency_map = dict(CURRENCY_MAP)
    p.currency_map_com = dict(CURRENCY_MAP_COM)
    # Delegated Regulation (EU) 2026/1221: Article 495s(1), 0.9 on the SBM until December 31, 2029;
    # Article 495v, the optional bank-specific multiplier, is 1 unless the institution applies it
    p.sbm_multiplier = 0.9
    p.market_risk_multiplier = 1.0
    # Article 325ax(2), Table 1: 100%, and 77.78% for equity large cap and indices (1-8, 12, 13);
    # equity small cap and other sector (9-11) 100%
    p.vega_weights = [("GIRR", "*", 1.0), ("CSR_NS", "*", 1.0), ("CSR_SEC_NCTP", "*", 1.0), ("CSR_SEC_CTP", "*", 1.0),
                      ("EQ", "*", 0.7778), ("EQ", "9", 1.0), ("EQ", "10", 1.0), ("EQ", "11", 1.0), ("COM", "*", 1.0),
                      ("FX", "*", 1.0)]
    p.vertices = {
        "GIRR_TENORS": [0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30],
        "CSR_TENORS": [0.5, 1, 3, 5, 10],
        "COM_TENORS": [0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30],       # Article 325p(2): no 0-year vertex
        "VEGA_MATURITIES": [0.5, 1, 3, 5, 10],
    }
    p.girr_rw = {float(k): v for k, v in GIRR_RW.items()}
    p.girr = {"THETA": 0.03, "RHO_FLOOR": 0.40, "RHO_DIFF_CURVE": 0.999, "RHO_INFLATION": 0.40, "RHO_XCCY": 0.0,
              "RW_INFLATION": 0.016, "RW_XCCY": 0.016, "GAMMA": 0.50, "SPECIFIED_DIVISOR": math.sqrt(2)}
    # Article 325ae(3): the most liquid currencies, and the ERM II currencies Article 325bd(5a) adds to them
    p.girr_specified = set(MOST_LIQUID_CURRENCIES) | set(ERM2_BANDS)
    p.girr_inflation_factor = "CURRENCY"  # CRR Article 325l(5): one inflation risk factor per currency
    p.girr_xccy_bases = {"EUR", "USD"}  # CRR Article 325l(6): basis over euro and over US dollar
    p.girr_gamma_pairs = erm2_girr_gamma()
    p.csr_buckets = {b: {"rating": q, "group": g, "type": t, "rw": rw} for b, (q, g, t, rw) in CSR_BUCKETS.items()}
    p.csr = {"RHO_NAME": 0.35, "RHO_NAME_INDEX": 0.80, "RHO_TENOR": 0.65, "RHO_BASIS": 0.999}
    p.csr_sector = csr_sector()
    p.csr_rating = csr_rating()
    p.csr_sec_buckets = {str(b): {"type": "OTHER" if b == 25 else "TRANCHE", "rw": rw}
                         for b, rw in CSR_SEC_NCTP_RW.items()}
    # Article 325an(1): tranche 40%, tenor 80%, basis 99.90%; Article 325ao: gamma 0, bucket 25 added
    p.csr_sec = {"RHO_TRANCHE": 0.40, "RHO_TENOR": 0.80, "RHO_BASIS": 0.999, "GAMMA": 0.0}
    p.csr_sec_other_added = True
    p.csr_ctp_buckets = {str(b): {"rating": r, "group": g, "type": "OTHER" if b == 18 else "NAME", "rw": rw}
                         for b, (r, g, rw) in CSR_SEC_CTP_BUCKETS.items()}
    # Article 325al(1): name 35% and tenor 65% as Article 325ai, basis 99.00%
    p.csr_ctp = {"RHO_NAME": 0.35, "RHO_TENOR": 0.65, "RHO_BASIS": 0.99}
    p.csr_ctp_rating = csr_ctp_rating()
    p.eq_buckets = {str(b): {"type": t, "rw_spot": rw, "rw_repo": rw / 100, "rho": rho} for b, (t, rw, rho) in EQ_BUCKETS.items()}
    p.eq = {"RHO_SPOT_REPO": 0.999}
    p.eq_gamma = {(str(b), str(c)): eq_gamma(b, c) for b in range(1, 14) for c in range(1, 14)}
    p.com_buckets = {b: {"rw": rw, "rho": rho, "div": COM_TENOR_DIVISOR.get(b, 1.0)}
                     for b, (rw, rho) in COM_BUCKETS.items()}
    p.com = {"RHO_TENOR": 0.99, "RHO_BASIS": 0.999, "SPOT_VERTEX": 0.25}    # decision O6
    p.com_gamma = {(b, c): com_gamma(b, c) for b in COM_BUCKETS for c in COM_BUCKETS}
    p.fx = {"RW": 0.15, "GAMMA": 0.60, "SPECIFIED_DIVISOR": math.sqrt(2), "CURVATURE_DIVISOR": 1.5}
    p.fx_pairs = most_liquid_pairs()
    p.fx_first_order_crosses = False  # CRR Article 325av(4): the annex lists every pair
    p.fx_rw_pairs = erm2_fx_rw()
    p.drc_rw = dict(DRC_RW)
    p.drc_seniority = dict(DRC_SENIORITY)
    p.drc = {"MIN_MATURITY": 0.25, "MAX_MATURITY": 1.0}
    p.drc_equity_any_maturity = False  # CRR Article 325x(4); Article 495q(a) is a discretion
    p.drc_buckets = ["CORP", "SOV", "LGM"]
    # CRR Article 325aa(1): 8% of the non-trading book risk weight; Article 325ad(4): 0.5 x a
    # negative bucket of the ACTP
    p.drc_sec = {"RW_FACTOR": 0.08, "ACTP_NEGATIVE_FACTOR": 0.5}
    p.drc_sec_buckets = DRC_SEC_BUCKETS
    p.rrao_rw = {k: v[0] for k, v in RRAO.items()}
    p.rrao_multiplier = {k: v[1] for k, v in RRAO.items()}
    return p
