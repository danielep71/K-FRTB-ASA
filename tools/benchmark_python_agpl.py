# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Run a benchmark case through the AGPL-licensed Python implementation (#648).

The implementation is a Python project under the GNU AGPL v3 or later,
qualified as the third benchmark in #646. It is cloned at a pinned commit into
a folder named FRTB and installed in its own virtual environment; this
repository never imports it, vendors it or copies its code, configuration or
data. I wrote this adapter from its documented input format and from reading
its interfaces. It:

1. translates the neutral case of tools/export_benchmark_case.py into one
   input file in the implementation's documented JSON format (format version
   3.3), with one table per risk class and measure;
2. loads that file through the implementation's own loader, runs its
   calculators under its EU configuration and writes their results in the
   levels of the case's results.csv, so tools/compare_benchmark.py can
   compare the two.

Run it with the Python of the implementation's environment:

    python -s -E tools/benchmark_python_agpl.py CASE_DIR IMPL_DIR OUT_DIR [--diagnostic]

IMPL_DIR is the checkout (its folder must be named FRTB: the implementation
finds its configuration through that name). OUT_DIR receives inputs/case.json,
results.csv and run.json: the commit of IMPL_DIR, the settings, every case row
the input cannot carry with its reason, and the checks of the run.

--diagnostic passes my values where #647 found its configuration different and
configurable: the CSR γ between buckets (its buckets 1 and 19), the ERM II
currencies of GIRR and FX, and the GIRR γ of an ERM II currency with the euro.
It changes the configuration only in the memory of the run, never on disk. The
default run uses the configuration as published.

These translations need a word:

- GIRR: the case has one inflation and one cross-currency basis risk factor
  per currency (CRR Article 325l(5) and (6)), with no tenor. The
  implementation keys a factor by its curve and tenor, so an inflation row
  goes in with the currency as its curve and no tenor, and a cross-currency
  basis row with the other currency as its curve and no tenor.
- Sub-buckets: the case's CSR buckets 10A and 10B and commodity buckets 3A and
  3B are the implementation's sub-buckets of buckets 10 and 3, which it
  aggregates as one bucket. Its result for such a bucket is named after all
  the case buckets it holds (for example 3+3A+3B), so it is never compared
  with one of mine.
- Curvature: the case gives the CVR of each risk factor, which the
  implementation takes as its input.
- DRC: the implementation takes the gross JTD. The adapter computes it from
  the case's notional, market value and the LGD of the seniority, or the
  position's LGD override (Article 325w). The maturity becomes a date from a
  fixed close-of-business date in whole days of a 365-day year, the
  implementation's convention; when the rounding to whole days changes its
  maturity weight, the JTD makes up the difference.
- Securitizations: the case's weight of a tranche times the factor of Article
  325aa(1) is the implementation's risk weight; the market value is the JTD.
  A position of the correlation trading portfolio without a tranche is an
  index with the weight of its credit quality.
- RRAO: a category with the exotic weight is exotic, the others are non-exotic.
  The implementation has no multiplier, so the positions of a category with a
  multiplier of 0 (Delegated Regulation (EU) 2026/1221, Article 495p) are
  left out and listed.
- Totals: the implementation has no SBM or overall total; the adapter
  reports the charges it computes (DRC_NONSEC, DRC_SEC_NCTP, DRC_SEC_CTP,
  RRAO) and adds none of its own.

The translation uses only the standard library and is tested in
tests/test_benchmark_adapter_agpl.py without the implementation.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import importlib
import json
import subprocess
import sys
from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

FORMAT_VERSION = "3.3"
REGULATOR = "EU-EBA"
COB = dt.date(2026, 1, 2)
DAYS_PER_YEAR = 365
RISK_GROUP, RISK_SUB_GROUP = "Case", "Main"

# The case's risk classes and the implementation's prefixes (risk type M, method S).
SBM_CLASS = {"GIRR": "MS_IR", "CSR_NS": "MS_CR", "CSR_SEC_NCTP": "MS_CS",
             "CSR_SEC_CTP": "MS_CC", "EQ": "MS_EQ", "COM": "MS_CM", "FX": "MS_FX"}
SBM_CLASS_BACK = {theirs: mine for mine, theirs in SBM_CLASS.items()}
MEASURE = {"DELTA": "Delta", "VEGA": "Vega", "CURVATURE": "Curvature"}
MEASURE_BACK = {theirs: mine for mine, theirs in MEASURE.items()}
SCENARIO_BACK = {"Low": "LOW", "Medium": "MEDIUM", "High": "HIGH"}
DRC_NONSEC, DRC_NCTP, DRC_CTP, RRAO = "MD_CR_DRC", "MD_CS_DRC", "MD_CC_DRC", "MR_RRAO"

# The columns of each table, after the common Sensitivity ID, RiskGroup, RiskSubGroup and
# RiskClass, with their types (str unless listed).
FLOAT = "float64"
COMMON = ["Sensitivity ID", "RiskGroup", "RiskSubGroup", "RiskClass"]
FIELDS: dict[str, list[str]] = {
    "MS_IRDelta": ["Bucket", "CurveType", "Curve", "Tenor", "Sensitivity"],
    "MS_IRVega": ["Bucket", "CurveType", "Curve", "OptionMaturity",
                  "UnderlyingResidualMaturity", "Sensitivity"],
    "MS_IRCurvature": ["Bucket", "CVR+", "CVR-"],
    "MS_CRDelta": ["Bucket", "SubBucket", "CreditName", "CurveType", "Rating", "Tenor",
                   "Sensitivity"],
    "MS_CRVega": ["Bucket", "SubBucket", "CreditName", "Rating", "OptionMaturity", "Sensitivity"],
    "MS_CRCurvature": ["Bucket", "SubBucket", "CreditName", "Rating", "CVR+", "CVR-"],
    "MS_CSDelta": ["Bucket", "SubBucket", "Underlier", "CurveType", "Tenor", "Sensitivity"],
    "MS_CSVega": ["Bucket", "SubBucket", "Underlier", "OptionMaturity", "Sensitivity"],
    "MS_CSCurvature": ["Bucket", "SubBucket", "Underlier", "CVR+", "CVR-"],
    "MS_CCDelta": ["Bucket", "SubBucket", "Underlier", "CurveType", "Tenor", "Sensitivity"],
    "MS_CCVega": ["Bucket", "SubBucket", "Underlier", "OptionMaturity", "Sensitivity"],
    "MS_CCCurvature": ["Bucket", "SubBucket", "Underlier", "CVR+", "CVR-"],
    "MS_EQDelta": ["Bucket", "SubBucket", "EquityName", "SpotRepo", "Sensitivity"],
    "MS_EQVega": ["Bucket", "SubBucket", "EquityName", "OptionMaturity", "Sensitivity"],
    "MS_EQCurvature": ["Bucket", "SubBucket", "EquityName", "CVR+", "CVR-"],
    "MS_CMDelta": ["Bucket", "SubBucket", "CommodityName", "DeliveryLocation", "Tenor",
                   "Sensitivity"],
    "MS_CMVega": ["Bucket", "SubBucket", "CommodityName", "OptionMaturity", "Sensitivity"],
    "MS_CMCurvature": ["Bucket", "SubBucket", "CommodityName", "CVR+", "CVR-"],
    "MS_FXDelta": ["Bucket", "Sensitivity"],
    "MS_FXVega": ["Bucket", "OptionMaturity", "Sensitivity"],
    "MS_FXCurvature": ["Bucket", "CVR+", "CVR-"],
    DRC_NONSEC: ["Bucket", "SubBucket", "Name", "Seniority", "Rating", "MaturityDate", "JTD"],
    DRC_CTP: ["Bucket", "ExposureType", "Series", "Tranche", "MaturityDate", "Rating",
              "RiskWeight", "JTD"],
    DRC_NCTP: ["Bucket", "Issuer/Tranche", "MaturityDate", "Rating", "RiskWeight", "JTD"],
    RRAO: ["Bucket", "SubBucket", "NotionalAmount"],
}
FLOAT_FIELDS = {"Sensitivity", "CVR+", "CVR-", "JTD", "RiskWeight", "NotionalAmount"}
OBJECT_FIELDS = {(DRC_CTP, "Rating"), (DRC_NCTP, "Rating")}

# The vertices its format documents for each kind of tenor, as it writes them.
IR_TENORS = ("0.25", "0.5", "1", "2", "3", "5", "10", "15", "20", "30")
CREDIT_TENORS = ("0.5", "1", "3", "5", "10")
COM_TENORS = ("0", "0.25", "0.5", "1", "2", "3", "5", "10", "15", "20", "30")
VEGA_TENORS = ("0.5", "1", "3", "5", "10")
DELTA_TENORS = {"GIRR": IR_TENORS, "CSR_NS": CREDIT_TENORS, "CSR_SEC_NCTP": CREDIT_TENORS,
                "CSR_SEC_CTP": CREDIT_TENORS, "COM": COM_TENORS}

# The values its code accepts (#646: a different value gets no weight, without an error).
IR_CURVE_TYPE = {"YIELD": "IR", "INFLATION": "INFL", "XCCY": "XCCY"}
SPOT_REPO = {"SPOT": "Spot", "REPO": "Repo"}
DRC_BUCKET = {"CORP": "Corporate", "SOV": "Sovereign", "LGM": "Municipal"}
DRC_BUCKET_BACK = {theirs: mine for mine, theirs in DRC_BUCKET.items()}
SENIORITY = {"SENIOR": "SENIOR", "NON_SENIOR": "NON-SENIOR", "EQUITY": "EQUITY",
             "COVERED": "COVERED"}
CREDIT_QUALITY = ("CQS1", "CQS2", "CQS3", "CQS4", "CQS5", "CQS6", "UNRATED", "DEFAULTED",
                  "ZERO_RW")
RRAO_BUCKET = {True: "Exotic", False: "Non-Exotic"}
RRAO_SUB_BUCKET = "Other"
CTP_EXPOSURE = {"TRANCHED": "CDSIndexTranche", "NON_TRANCHED": "CDSIndex"}
# Case buckets that are its sub-buckets of one bucket.
SUB_BUCKET = {("CSR_NS", "10A"): ("10", "a"), ("CSR_NS", "10B"): ("10", "b"),
              ("COM", "3A"): ("3", "a"), ("COM", "3B"): ("3", "b")}

RESULT_COLUMNS = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure",
                  "value", "note"]

Row = dict[str, str]


def read_csv(path: Path) -> list[Row]:
    with path.open(newline="", encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


def write_csv(path: Path, columns: Sequence[str], rows: Iterable[Mapping[str, object]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(columns), lineterminator="\n")
        writer.writeheader()
        for row in rows:
            writer.writerow({column: row.get(column, "") for column in columns})


def read_params(case_dir: Path) -> dict[str, dict[str, str]]:
    """params.csv as {table: {key: value}}."""
    tables: dict[str, dict[str, str]] = {}
    for row in read_csv(case_dir / "params.csv"):
        tables.setdefault(row["table"], {})[row["key"]] = row["value"]
    return tables


def _flag(settings: Mapping[str, str], key: str) -> bool:
    return settings.get(key, "FALSE").upper() == "TRUE"


def unsupported_settings(settings: Mapping[str, str]) -> list[str]:
    """Case settings the implementation cannot follow; the run still goes ahead."""
    out = []
    if not _flag(settings, "girr_specified_on"):
        out.append("girr_specified_on is FALSE: the implementation always divides the weights "
                   "of its listed currencies by the square root of 2")
    if not _flag(settings, "fx_specified_on"):
        out.append("fx_specified_on is FALSE: the implementation always divides the weight of "
                   "its listed currencies by the square root of 2")
    if _flag(settings, "fx_curv_divisor_on") or _flag(settings, "fx_curv_divisor_all_on"):
        out.append("FX curvature divisor on: the implementation has no divisor (Article "
                   "325q(5) and (6))")
    return out


# --------------------------------------------------------------------------
# The case into the implementation's tables
# --------------------------------------------------------------------------


class Translation:
    """The tables of the input file, the case rows left out and where each case bucket went."""

    def __init__(self) -> None:
        self.tables: dict[str, list[dict[str, object]]] = {}
        self.not_carried: list[str] = []
        # (their table, their bucket) -> the case buckets it holds, per risk class and measure
        self.buckets: dict[tuple[str, str], set[str]] = {}

    def add(self, table: str, row: dict[str, object], case_class: str = "",
            case_bucket: str = "") -> None:
        self.tables.setdefault(table, []).append(row)
        if case_class:
            key = (table, str(row["Bucket"]))
            self.buckets.setdefault(key, set()).add(case_bucket)

    def skip(self, row_id: str, reason: str) -> None:
        self.not_carried.append(f"{row_id}: {reason}")


def vertex(years: str, allowed: Sequence[str]) -> str:
    """A tenor in years as the implementation writes it (0.25, 1, 10), or KeyError."""
    value = float(years)
    for text in allowed:
        if abs(float(text) - value) < 1e-9:
            return text
    raise KeyError(f"{years} years is not one of its vertices {', '.join(allowed)}")


def _base(table: str, row: Row) -> dict[str, object]:
    return {"Sensitivity ID": row["id"], "RiskGroup": RISK_GROUP, "RiskSubGroup": RISK_SUB_GROUP,
            "RiskClass": table}


def _bucket(case_class: str, bucket: str) -> tuple[str, str]:
    """The implementation's bucket and sub-bucket of a case bucket."""
    return SUB_BUCKET.get((case_class, bucket), (bucket, ""))


def sbm_row(row: Row, measure: str, reporting_ccy: str) -> tuple[str, dict[str, object]]:
    """One delta, vega or curvature row of the case as (table, row); KeyError when the
    row has no place in the implementation's input."""
    case_class = row["risk_class"]
    table = f"{SBM_CLASS[case_class]}{MEASURE[measure]}"
    out = _base(table, row)
    bucket, sub_bucket = _bucket(case_class, row["bucket"])
    out["Bucket"] = bucket
    if "SubBucket" in FIELDS[table]:
        out["SubBucket"] = sub_bucket
    if measure == "CURVATURE":
        out["CVR+"], out["CVR-"] = float(row["cvr_up"]), float(row["cvr_down"])
    else:
        out["Sensitivity"] = float(row["sensitivity"])
    if measure == "VEGA":
        out["OptionMaturity"] = vertex(row["option_maturity"], VEGA_TENORS)
    if case_class == "FX" and measure == "VEGA":
        out["Bucket"] = f"{row['bucket']}{reporting_ccy}"  # a vega bucket is a currency pair
    CLASS_FIELDS.get(case_class, _no_fields)(row, measure, out)
    return table, out


def _girr_fields(row: Row, measure: str, out: dict[str, object]) -> None:
    curve_type = IR_CURVE_TYPE[row.get("sub_type", "") or "YIELD"]
    if measure == "VEGA":
        out["CurveType"], out["Curve"] = curve_type, row["qualifier"]
        underlying = row["underlying_maturity"].strip()
        out["UnderlyingResidualMaturity"] = vertex(underlying, VEGA_TENORS) if underlying else ""
    elif measure == "DELTA":
        out["CurveType"] = curve_type
        if curve_type == "IR":
            out["Curve"], out["Tenor"] = row["qualifier"], vertex(row["tenor"], IR_TENORS)
        elif curve_type == "INFL":  # one inflation factor per currency (Article 325l(5))
            out["Curve"], out["Tenor"] = row["bucket"], ""
        else:  # one basis factor per pair of currencies (Article 325l(6))
            out["Curve"], out["Tenor"] = row["qualifier"], ""


def _credit_fields(row: Row, measure: str, out: dict[str, object]) -> None:
    if row["risk_class"] == "CSR_NS":
        out["CreditName"], out["Rating"] = row["qualifier"], ""
    else:
        out["Underlier"] = row["qualifier"]
    if measure == "DELTA":
        out["CurveType"], out["Tenor"] = row["sub_type"], vertex(row["tenor"], CREDIT_TENORS)


def _equity_fields(row: Row, measure: str, out: dict[str, object]) -> None:
    out["EquityName"] = row["qualifier"]
    if measure == "DELTA":
        out["SpotRepo"] = SPOT_REPO[row["sub_type"]]


def _commodity_fields(row: Row, measure: str, out: dict[str, object]) -> None:
    out["CommodityName"] = row["qualifier"]
    if measure == "DELTA":
        out["DeliveryLocation"], out["Tenor"] = row["sub_type"], vertex(row["tenor"], COM_TENORS)


def _no_fields(row: Row, measure: str, out: dict[str, object]) -> None:
    """FX: the bucket is the currency (or the pair, for vega) and there is no other field."""


CLASS_FIELDS = {"GIRR": _girr_fields, "CSR_NS": _credit_fields, "CSR_SEC_NCTP": _credit_fields,
                "CSR_SEC_CTP": _credit_fields, "EQ": _equity_fields, "COM": _commodity_fields}


def sensitivity_rows(case_dir: Path, reporting_ccy: str, out: Translation) -> None:
    for name, measure in (("delta.csv", "DELTA"), ("vega.csv", "VEGA"),
                          ("curvature.csv", "CURVATURE")):
        for row in read_csv(case_dir / name):
            if row["risk_class"] not in SBM_CLASS:
                out.skip(row["id"], f"risk class {row['risk_class']} (not mapped)")
                continue
            try:
                table, item = sbm_row(row, measure, reporting_ccy)
            except (KeyError, ValueError) as error:
                out.skip(row["id"], f"{measure.lower()} row has no place in its input ({error})")
                continue
            out.add(table, item, row["risk_class"], row["bucket"])


def gross_jtd(notional: float, market_value: float, lgd: float) -> float:
    """Article 325w(1) and (2): LGD x notional + P&L, floored at zero for a long, capped for a
    short."""
    jtd = lgd * notional + (market_value - notional)
    return max(jtd, 0.0) if notional >= 0 else min(jtd, 0.0)


def maturity_weight(years: float, low: float, high: float) -> float:
    """Article 325x(2) and (3): the maturity, floored and capped, over one year."""
    return min(max(years, low), high) / high


def maturity_date(years: float) -> tuple[str, float]:
    """The date the implementation reads as the maturity, and its year fraction."""
    days = round(years * DAYS_PER_YEAR)
    if years > 0:
        days = max(days, 1)
    return (COB + dt.timedelta(days=days)).isoformat(), days / DAYS_PER_YEAR


def dated_jtd(jtd: float, years: float, low: float, high: float) -> tuple[str, float]:
    """The maturity date and the JTD whose maturity-weighted amount is the case's."""
    date, their_years = maturity_date(years)
    mine, theirs = maturity_weight(years, low, high), maturity_weight(their_years, low, high)
    return date, jtd if mine == theirs else jtd * mine / theirs


def drc_rows(case_dir: Path, params: Mapping[str, Mapping[str, str]], out: Translation) -> None:
    """Non-securitization DRC positions with the gross JTD the implementation takes."""
    seniority = params["drc_seniority"]
    low, high = float(params["drc"]["MIN_MATURITY"]), float(params["drc"]["MAX_MATURITY"])
    for row in read_csv(case_dir / "drc.csv"):
        if (row["bucket"] not in DRC_BUCKET or row["seniority"] not in SENIORITY
                or row["credit_quality"] not in CREDIT_QUALITY):
            out.skip(row["id"], "DRC bucket, seniority or credit quality outside its input")
            continue
        lgd = float(row["lgd"]) if row["lgd"].strip() else float(seniority[f"{row['seniority']}.1"])
        jtd = gross_jtd(float(row["notional"]), float(row["market_value"]), lgd)
        # A blank maturity means one year, as in the run (docs/methodology.md).
        years = float(row["maturity"]) if row["maturity"].strip() else high
        date, amount = dated_jtd(jtd, years, low, high)
        out.add(DRC_NONSEC, {**_base(DRC_NONSEC, row), "Bucket": DRC_BUCKET[row["bucket"]],
                             "SubBucket": "", "Name": row["obligor"],
                             "Seniority": SENIORITY[row["seniority"]],
                             "Rating": row["credit_quality"], "MaturityDate": date,
                             "JTD": amount})


def drc_sec_rows(case_dir: Path, params: Mapping[str, Mapping[str, str]],
                 out: Translation) -> None:
    """Securitization DRC positions: outside the ACTP and in it (Articles 325z to 325ad)."""
    path = case_dir / "drc_sec.csv"
    if not path.exists():
        return
    factor = float(params["drc_sec"]["RW_FACTOR"])
    low, high = float(params["drc"]["MIN_MATURITY"]), float(params["drc"]["MAX_MATURITY"])
    for row in read_csv(path):
        product = row["product"] or "TRANCHED"
        years = float(row["maturity"]) if row["maturity"].strip() else high
        date, jtd = dated_jtd(float(row["market_value"]), years, low, high)
        tranched = product == "TRANCHED"
        weight: object = factor * float(row["risk_weight"]) if tranched else None
        if row["portfolio"] == "NCTP" and tranched:
            out.add(DRC_NCTP, {**_base(DRC_NCTP, row), "Bucket": row["bucket"],
                               "Issuer/Tranche": f"{row['pool']}|{row['tranche']}",
                               "MaturityDate": date, "Rating": None, "RiskWeight": weight,
                               "JTD": jtd})
        elif row["portfolio"] == "CTP" and product in CTP_EXPOSURE:
            if not tranched and row["credit_quality"] not in CREDIT_QUALITY:
                out.skip(row["id"], "index without a credit quality it knows")
                continue
            out.add(DRC_CTP, {**_base(DRC_CTP, row), "Bucket": row["bucket"],
                              "ExposureType": CTP_EXPOSURE[product], "Series": row["pool"],
                              "Tranche": row["tranche"], "MaturityDate": date,
                              "Rating": None if tranched else row["credit_quality"],
                              "RiskWeight": weight, "JTD": jtd})
        else:
            out.skip(row["id"], f"securitization {row['portfolio']} {product} outside its input")


def rrao_rows(case_dir: Path, params: Mapping[str, Mapping[str, str]], out: Translation) -> None:
    """RRAO positions; a category with a multiplier of 0 is left out (Article 495p)."""
    weight, multiplier = params["rrao_rw"], params.get("rrao_multiplier", {})
    for row in read_csv(case_dir / "rrao.csv"):
        if float(multiplier.get(row["category"], 1)) == 0.0:
            out.skip(row["id"], f"RRAO category {row['category']} has a multiplier of 0")
            continue
        exotic = weight[row["category"]] == weight["EXOTIC"]
        out.add(RRAO, {**_base(RRAO, row), "Bucket": RRAO_BUCKET[exotic],
                       "SubBucket": RRAO_SUB_BUCKET, "NotionalAmount": float(row["gross_notional"])})


def input_document(tables: Mapping[str, list[dict[str, object]]],
                   reporting_ccy: str) -> dict[str, Any]:
    """The input file in the implementation's documented JSON format."""
    sensitivities = {}
    for table, rows in tables.items():
        columns = COMMON + FIELDS[table]
        dtypes = {column: (FLOAT if column in FLOAT_FIELDS
                           else "object" if (table, column) in OBJECT_FIELDS else "str")
                  for column in columns}
        sensitivities[table] = {"columns": columns, "dtypes": dtypes,
                                "data": [[row.get(column, "") for column in columns]
                                         for row in rows]}
    return {"_parameters": {"FNetFormatVersion": FORMAT_VERSION, "COB Date": COB.isoformat(),
                            "Regulator": REGULATOR, "ReportingCcy": reporting_ccy,
                            "CalculationCcy": reporting_ccy},
            "_sensitivities": sensitivities}


def write_inputs(case_dir: Path, out_dir: Path) -> dict[str, Any]:
    """Write the implementation's input file; return what the run needs."""
    params = read_params(case_dir)
    settings = params["settings"]
    out = Translation()
    sensitivity_rows(case_dir, settings["reporting_ccy"], out)
    drc_rows(case_dir, params, out)
    drc_sec_rows(case_dir, params, out)
    rrao_rows(case_dir, params, out)
    path = out_dir / "inputs" / "case.json"
    path.parent.mkdir(parents=True, exist_ok=True)
    document = input_document(out.tables, settings["reporting_ccy"])
    path.write_text(json.dumps(document, indent=1) + "\n", encoding="utf-8")
    return {"reporting_ccy": settings["reporting_ccy"], "regulator": REGULATOR,
            "cob": COB.isoformat(), "rows": {table: len(rows) for table, rows in out.tables.items()},
            "unsupported_settings": unsupported_settings(settings),
            "not_carried": out.not_carried,
            "buckets": {f"{key[0]}|{key[1]}": sorted(value) for key, value in out.buckets.items()}}


# --------------------------------------------------------------------------
# My parameters where its configuration differs (#647), for --diagnostic
# --------------------------------------------------------------------------


def csr_gamma(params: Mapping[str, Mapping[str, str]]) -> dict[str, dict[str, float]]:
    """My CSR γ between the implementation's buckets 1 to 20 (Article 325aj, decision O3): the
    rating factor of the two buckets' rating groups times the sector correlation of their
    groups. Its bucket 10 holds the case's 10A and 10B, which must share group and rating."""
    buckets, rating, sector = params["csr_buckets"], params["csr_rating"], params["csr_sector"]
    if buckets["10A.group"] != buckets["10B.group"] or buckets["10A.rating"] != buckets["10B.rating"]:
        raise ValueError("buckets 10A and 10B differ in group or rating; its bucket 10 is one")
    case = {str(b): ("10A" if b == 10 else str(b)) for b in range(1, 21)}
    matrix: dict[str, dict[str, float]] = {}
    for b, mine_b in case.items():
        matrix[b] = {}
        for c, mine_c in case.items():
            if b == c:
                matrix[b][c] = 0.0
                continue
            factor = float(rating[f"{buckets[f'{mine_b}.rating']}|{buckets[f'{mine_c}.rating']}"])
            group = float(sector[f"{buckets[f'{mine_b}.group']}|{buckets[f'{mine_c}.group']}"])
            matrix[b][c] = factor * group
    return matrix


def erm2(params: Mapping[str, Mapping[str, str]], reporting_ccy: str) -> dict[str, Any]:
    """My ERM II currencies: the GIRR γ with the euro (Article 325ag(2)), which holds between
    bucket currencies whatever the reporting currency, and the FX weights (Article 325av(2) and
    (3)) of the pairs with the reporting currency."""
    girr = {}
    for key, value in params.get("girr_gamma_pairs", {}).items():
        first, second = key.split("|")
        if "EUR" in (first, second) and first != second:
            girr[second if first == "EUR" else first] = float(value)
    pairs = params.get("fx_rw_pairs", {})
    fx = {key.split("|")[0]: float(pairs[f"{key[:-2]}.1"]) for key, value in pairs.items()
          if key.endswith(".0") and value == "RW" and key[:-2].split("|")[1] == reporting_ccy}
    if len(set(girr.values())) > 1:
        raise ValueError("ERM II currencies with different GIRR γ; it has one value")
    return {"girr_currencies": sorted(girr), "girr_gamma": next(iter(girr.values()), None),
            "fx_weights": fx}


def diagnostic_overrides(params: Mapping[str, Mapping[str, str]],
                         reporting_ccy: str) -> dict[str, Any]:
    """The configuration items --diagnostic replaces, by their names."""
    return {"MS_CR.Gamma": csr_gamma(params), "ERM II": erm2(params, reporting_ccy)}


# --------------------------------------------------------------------------
# Results back into the levels of the case
# --------------------------------------------------------------------------


def _row(level: str, measure: str, value: Any, **keys: object) -> dict[str, object]:
    row: dict[str, object] = {"level": level, "measure": measure, "value": repr(float(value))}
    row.update(keys)
    return row


def case_bucket(case_class: str, component: str, bucket: str,
                held: Mapping[str, Sequence[str]], reporting_ccy: str) -> str:
    """The case's name for one of its buckets in one measure: the one case bucket it holds,
    or all of them joined with + when it holds several (its sub-buckets)."""
    table = f"{SBM_CLASS[case_class]}{MEASURE[component]}"
    names = held.get(f"{table}|{bucket}")
    if names:
        return "+".join(sorted(names, key=lambda name: (len(name), name)))
    if case_class == "FX" and bucket.endswith(reporting_ccy) and len(bucket) > len(reporting_ccy):
        return bucket[: -len(reporting_ccy)]
    return bucket


def sbm_results(case_class: str, component: str, capitals: Sequence[Mapping[str, Any]],
                buckets: Sequence[Mapping[str, Any]], factors: Mapping[str, int],
                held: Mapping[str, Sequence[str]], reporting_ccy: str) -> list[dict[str, object]]:
    """risk_class and bucket levels of one risk class and measure."""
    rows = [_row("risk_class", "capital", item["Capital"], risk_class=case_class,
                 component=component, scenario=SCENARIO_BACK[item["Correlation"]])
            for item in capitals]
    for item in buckets:
        bucket = case_bucket(case_class, component, str(item["Bucket"]), held, reporting_ccy)
        direction = item.get("Direction")
        keys: dict[str, object] = {"risk_class": case_class, "component": component,
                                   "scenario": SCENARIO_BACK[item["Correlation"]],
                                   "bucket": bucket,
                                   "note": str(direction).upper() if direction else ""}
        rows.append(_row("bucket", "K_b", item["Kb"], **keys))
        rows.append(_row("bucket", "S_b", item["Sb"], **keys))
        rows.append(_row("bucket", "risk_factors", factors[str(item["Bucket"])], **keys))
    return rows


def drc_results(obligors: Sequence[Mapping[str, Any]],
                buckets: Sequence[Mapping[str, Any]]) -> list[dict[str, object]]:
    """drc_obligor and drc_bucket levels; short amounts positive, as in the case."""
    rows = []
    seen: set[tuple[str, str]] = set()
    for item in obligors:
        bucket = DRC_BUCKET_BACK.get(str(item["Bucket"]), str(item["Bucket"]))
        name = str(item["Name"])
        if (bucket, name) in seen:  # one obligor under two ratings: keep both apart
            name = f"{name}|{item['Rating']}"
        seen.add((bucket, name))
        keys: dict[str, object] = {"bucket": bucket, "name": name}
        rows.append(_row("drc_obligor", "net_long_jtd", item["NetJTDLong"], **keys))
        rows.append(_row("drc_obligor", "net_short_jtd", -float(item["NetJTDShort"]), **keys))
        rows.append(_row("drc_obligor", "risk_weight", item["RiskWeight"], **keys))
    for item in buckets:
        bucket = DRC_BUCKET_BACK.get(str(item["Bucket"]), str(item["Bucket"]))
        rows.append(_row("drc_bucket", "net_long_jtd", item["NetJTDLong"], bucket=bucket))
        rows.append(_row("drc_bucket", "net_short_jtd", -float(item["NetJTDShort"]), bucket=bucket))
        rows.append(_row("drc_bucket", "hbr", item["HedgeBenefitRatio"], bucket=bucket))
        rows.append(_row("drc_bucket", "weighted_long", item["WeightedNetJTDLong"], bucket=bucket))
        rows.append(_row("drc_bucket", "weighted_short", -float(item["WeightedNetJTDShort"]),
                         bucket=bucket))
        rows.append(_row("drc_bucket", "charge", item["Capital"], bucket=bucket))
    return rows


SUMMARY = {DRC_NONSEC: "DRC_NONSEC", DRC_NCTP: "DRC_SEC_NCTP", DRC_CTP: "DRC_SEC_CTP",
           RRAO: "RRAO"}


def summary_results(capitals: Mapping[str, float]) -> list[dict[str, object]]:
    """The charges it computes; a class without positions is not run and not reported."""
    return [_row("summary", SUMMARY[table], value) for table, value in capitals.items()]


# --------------------------------------------------------------------------
# Running the implementation (only in its own environment)
# --------------------------------------------------------------------------


class Observed:
    """What its calculators compute on the way to a risk-class charge: the result of each
    bucket, the number of risk factors in it and the weighted rows. The adapter wraps two of
    a calculator's own methods to read them; it changes nothing they compute."""

    def __init__(self, calculator: Any) -> None:
        self.buckets: list[dict[str, Any]] = []
        self.factors: dict[str, int] = {}
        self.weighted: list[dict[str, Any]] = []
        pick, weigh = calculator.getBucketCalculator, calculator.applyRiskWeights

        def get_bucket_calculator(risk_class: str, bucket: Any) -> Any:
            compute = pick(risk_class, bucket)

            def run(name: str, label: Any, frame: Any) -> Any:
                result = compute(name, label, frame)
                self.buckets.extend(dict(item) for item in result)
                self.factors[str(label)] = len(frame)
                return result

            return run

        def apply_risk_weights(risk_class: str, frame: Any) -> Any:
            result = weigh(risk_class, frame)
            self.weighted.extend(result.to_dict("records"))
            return result

        calculator.getBucketCalculator = get_bucket_calculator
        calculator.applyRiskWeights = apply_risk_weights


def apply_overrides(config: Any, overrides: Mapping[str, Any]) -> None:
    """Replace the configuration items of --diagnostic in its configuration in memory."""
    pd = importlib.import_module("pandas")
    gamma = overrides["MS_CR.Gamma"]
    labels = list(gamma)
    config.getConfig("MS_CR")["Gamma"] = pd.DataFrame(
        [[gamma[b][c] for c in labels] for b in labels], index=labels, columns=labels)
    erm = overrides["ERM II"]
    girr = config.getConfig("MS_IR")
    girr["ERMIICcys"] = pd.Series(erm["girr_currencies"], dtype=object)
    if erm["girr_gamma"] is not None:
        girr["GammaERMII"] = erm["girr_gamma"]
    config.getConfig("MS_FX")["ERMIICcys"] = pd.Series(erm["fx_weights"], dtype=float)


def run_implementation(impl_dir: Path, out_dir: Path, run: Mapping[str, Any],
                       overrides: Mapping[str, Any] | None) -> dict[str, Any]:
    """Load the input file through its loader, run its calculators, write results.csv."""
    sys.path.insert(0, str(impl_dir))
    fnetf = importlib.import_module("FNetF")
    calculator = importlib.import_module("FRTBCalculator")
    config = importlib.import_module("FRTBConfig")
    for module in ("SA_SBM_Calc", "SA_DRC_Calc", "SA_RRAO_Calc"):  # each registers its classes
        importlib.import_module(module)
    document = fnetf.FNetF()
    if document.load(str(out_dir / "inputs" / "case.json")) is None:
        raise RuntimeError("its loader refused the input file (format version)")
    if overrides:
        apply_overrides(config.FRTBConfig(REGULATOR), overrides)
    checks = []
    own_ccy = config.FRTBConfig(REGULATOR).getConfigItem("MR", "ReportingCurrency")
    if own_ccy != run["reporting_ccy"]:
        checks.append(f"its reporting currency is {own_ccy}, the case's {run['reporting_ccy']}")
    # A value it does not know gets no weight, or stops the table's run: both are checks.
    cob = dt.date.fromisoformat(run["cob"])
    held, ccy = run["buckets"], run["reporting_ccy"]
    rows: list[dict[str, object]] = []
    summary: dict[str, float] = {}
    for table, count in run["rows"].items():
        frame = document.getRiskClassData(table)
        if len(frame) != count:
            checks.append(f"{table}: {count} rows written, {len(frame)} loaded")
        engine = calculator.FRTBCalculator.create(table[:5], REGULATOR, ccy, cob)
        seen = Observed(engine)
        try:
            capitals = engine.calcRiskClassCapital(table, frame)
        except Exception as error:  # noqa: BLE001 - any failure of its run is reported
            checks.append(f"{table}: its run failed ({type(error).__name__}: {error}); "
                          "no result for this table")
            continue
        unweighted = [item for item in seen.weighted
                      if "RiskWeight" in item and item["RiskWeight"] != item["RiskWeight"]]
        if unweighted:
            checks.append(f"{table}: {len(unweighted)} rows without a risk weight")
        if table.startswith("MS_"):
            case_class = SBM_CLASS_BACK[table[:5]]
            component = MEASURE_BACK[table[5:]]
            rows += sbm_results(case_class, component, capitals, seen.buckets, seen.factors,
                                held, ccy)
        else:
            summary[table] = float(capitals[0]["Capital"])
            if table == DRC_NONSEC:
                rows += drc_results(seen.weighted, seen.buckets)
    rows += summary_results({table: summary[table] for table in SUMMARY if table in summary})
    write_csv(out_dir / "results.csv", RESULT_COLUMNS, rows)
    return {"checks": checks}


def package_versions() -> dict[str, str]:
    versions = {}
    for name in ("numpy", "pandas", "openpyxl"):
        try:
            versions[name] = str(importlib.import_module(name).__version__)
        except ImportError:
            versions[name] = "missing"
    return versions


def git_commit(path: Path) -> str:
    try:
        return subprocess.run(["git", "-C", str(path), "rev-parse", "HEAD"], check=True,
                              capture_output=True, text=True).stdout.strip()
    except (OSError, subprocess.CalledProcessError):
        return "unknown"


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument("case_dir", type=Path, help="folder written by tools/export_benchmark_case.py")
    parser.add_argument("impl_dir", type=Path, help="checkout of the implementation, named FRTB")
    parser.add_argument("out_dir", type=Path, help="folder for its input and results")
    parser.add_argument("--diagnostic", action="store_true",
                        help="pass my CSR γ and ERM II settings where its configuration differs")
    args = parser.parse_args(argv)
    manifest = json.loads((args.case_dir / "manifest.json").read_text(encoding="utf-8"))
    run = write_inputs(args.case_dir, args.out_dir)
    overrides = None
    if args.diagnostic:
        overrides = diagnostic_overrides(read_params(args.case_dir), run["reporting_ccy"])
    run["diagnostic"] = args.diagnostic
    run.update(run_implementation(args.impl_dir.resolve(), args.out_dir, run, overrides))
    run.update({"case_commit": manifest["commit"], "case_variant": manifest["variant"],
                "implementation_commit": git_commit(args.impl_dir),
                "python": sys.version.split()[0], "packages": package_versions()})
    (args.out_dir / "run.json").write_text(json.dumps(run, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {args.out_dir / 'results.csv'}; rows not carried: {len(run['not_carried'])}; "
          f"checks: {len(run['checks'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
