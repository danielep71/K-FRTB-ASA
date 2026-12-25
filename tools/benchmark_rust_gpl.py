"""Run a benchmark case through the independent Rust engine with Python bindings (#446).

The implementation is an FRTB engine written in Rust, published on PyPI with
Python bindings, under the GNU GPL v3 (or a proprietary license). It is
installed at a pinned version in its own environment
(tools/benchmark_rust_gpl_requirements.txt) and is never a dependency of this
repository. This adapter:

1. translates the neutral case of tools/export_benchmark_case.py into the
   engine's single risk table (one row per sensitivity, one column per
   tenor), with the BCBS parameter set and the discretions of the case's
   params.csv;
2. builds the engine's FRTB data set from that table, runs its measures and
   writes them in the levels of the case's results.csv, so
   tools/compare_benchmark.py can compare the two.

Run it with the Python of the environment that has the engine:

    python tools/benchmark_rust_gpl.py CASE_DIR OUT_DIR [--regime crr] [--diagnostic]

--regime picks the engine's jurisdiction: bcbs (the default) uses its BCBS
parameter set, crr its CRR2 set (#488). The CRR2 set has the 20 CSR buckets
of Article 325ah, without the split of bucket 10, and the CRR DRC weights; the
case's buckets 10A and 10B go to bucket 10 and its commodity buckets 3A and
3B to bucket 3, which are the engine's.

--diagnostic gives the engine my parameters where its own differ: the DRC
maturity already floored at three months and capped at one year (MAR22.15-18,
CRR Article 325x(1)-(3)), and my cross-bucket correlations as the three scenario
matrices it accepts as calculation parameters. With bcbs these are the CSR
correlations of MAR21.57; with crr, the CSR correlations of Article 325aj, the
ACTP correlations of Article 325al(2) with its bond/CDS basis correlation of
99% (Article 325al(1)), and the 0% across non-ACTP securitization buckets
(Article 325ao(1)). The run then checks the rest of the chain; the default run
uses the engine as published.

OUT_DIR receives inputs/risk.csv, results.csv and run.json (the package
versions, the engine settings, its validation messages and the case's commit
and variant). Every value of the case has a place in the engine's input. The
translation itself uses only the standard library and is tested in
tests/test_benchmark_adapter_rust.py without the engine.

These translations need a word:

- Curvature: the engine derives each CVR from the row's PnL_Up and PnL_Down
  minus the risk-weighted delta on the same row (MAR21.5). The case gives
  the CVRs, so each curvature row carries PnL_Up = -cvr_up and
  PnL_Down = -cvr_down with zero sensitivities, and the engine's CVRs equal
  the case's.
- DRC: the engine takes the gross JTD as input. The adapter computes it from
  the case's notional, market value and the LGD of the seniority (MAR22.11 to
  MAR22.13), or the position's LGD override. The maturity becomes a date
  from a fixed close-of-business date, in days of an Act/360 year, which is
  the engine's default day count, so its year fraction equals the case's
  maturity. The case names credit quality steps (Article 325y); each goes
  in as the rating with the same weight in both parameter sets (step 1 as
  AAA, 0.5%). ZERO_RW keeps its name: the engine knows no such rating and
  gives it a zero weight, which is the 0% of Article 325y(2), while its JTD
  still counts in the hedge benefit ratio.
- Securitizations: the qualifier of a non-ACTP row is its tranche, so it
  goes in as both the risk factor and the tranche.
- RRAO: a category with the exotic weight is exotic, the others are other.
  The engine has no multiplier of 0 (Delegated Regulation (EU) 2026/1221,
  Article 495p), so with crr the positions of such a category are left out
  and listed under not_carried.
- Totals: the engine reports its total without the two multipliers of
  Delegated Regulation (EU) 2026/1221, as TOTAL_WITHOUT_MULTIPLIERS.
- FX: the engine names an FX bucket by the currency followed by the
  reporting currency, and counts only those buckets.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import importlib
import json
import sys
from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

TENOR_COLUMNS = {0.25: "Sensitivity_025Y", 0.5: "Sensitivity_05Y", 1.0: "Sensitivity_1Y",
                 2.0: "Sensitivity_2Y", 3.0: "Sensitivity_3Y", 5.0: "Sensitivity_5Y",
                 10.0: "Sensitivity_10Y", 15.0: "Sensitivity_15Y", 20.0: "Sensitivity_20Y",
                 30.0: "Sensitivity_30Y"}
SENS_COLUMNS = ["SensitivitySpot", *TENOR_COLUMNS.values()]
# The tolerance of the run when it matches a tenor to a vertex (tests/frtb_reference.py).
VERTEX_TOLERANCE = 1e-6
RISK_COLUMNS = ["COB", "TradeId", "RiskCategory", "RiskClass", "RiskFactor", "RiskFactorType",
                "CreditQuality", "MaturityDate", "Tranche", "CommodityLocation",
                "GirrVegaUnderlyingMaturity", "BucketBCBS", "BucketCRR2", "GrossJTD", "PnL_Up", "PnL_Down",
                *SENS_COLUMNS, "SensitivityCcy", "CoveredBondReducedWeight",
                "FxCurvDivEligibility", "EXOTIC_RRAO", "OTHER_RRAO", "Notional"]
NUMERIC_COLUMNS = ["GrossJTD", "PnL_Up", "PnL_Down", *SENS_COLUMNS, "Notional"]
BOOL_COLUMNS = ["CoveredBondReducedWeight", "FxCurvDivEligibility", "EXOTIC_RRAO", "OTHER_RRAO"]

RISK_CLASS = {"GIRR": "GIRR", "CSR_NS": "CSR_nonSec", "CSR_SEC_NCTP": "CSR_Sec_nonCTP",
              "CSR_SEC_CTP": "CSR_Sec_CTP", "EQ": "Equity", "COM": "Commodity", "FX": "FX"}
RISK_CLASS_BACK = {theirs: mine for mine, theirs in RISK_CLASS.items()}
MEASURE_PREFIX = {"GIRR": "GIRR", "CSR_NS": "CSR nonSec", "CSR_SEC_NCTP": "CSR Sec nonCTP",
                  "CSR_SEC_CTP": "CSR Sec CTP", "EQ": "EQ", "COM": "Commodity", "FX": "FX"}
SUB_TYPE = {"YIELD": "Yield", "INFLATION": "Inflation", "XCCY": "XCCY", "BOND": "Bond",
            "CDS": "CDS", "SPOT": "EqSpot", "REPO": "EqRepo"}
# The row type the engine needs to find a risk weight when the case has none.
DEFAULT_TYPE = {"GIRR": "Yield", "CSR_NS": "Bond", "CSR_SEC_NCTP": "Bond", "CSR_SEC_CTP": "Bond",
                "EQ": "EqSpot"}
SENIORITY = {"SENIOR": "SeniorUnsecured", "NON_SENIOR": "NonSenior", "EQUITY": "Equity",
             "COVERED": "Covered"}
# Credit quality steps as the ratings with the same DRC weight (MAR22.24, CRR Article 325y).
CREDIT_QUALITY = {"CQS1": "AAA", "CQS2": "A", "CQS3": "BBB", "CQS4": "BB", "CQS5": "B",
                  "CQS6": "CCC", "UNRATED": "Unrated", "DEFAULTED": "Defaulted"}
# The engine's jurisdiction and bucket column for each --regime.
JURISDICTION = {"bcbs": "BCBS", "crr": "CRR2"}
BUCKET_COLUMN = {"bcbs": "BucketBCBS", "crr": "BucketCRR2"}
# Case buckets the CRR2 set does not split.
CRR2_BUCKET = {("CSR_NS", "10A"): "10", ("CSR_NS", "10B"): "10",
               ("COM", "3A"): "3", ("COM", "3B"): "3"}
COMPONENT = {"DELTA": "Delta", "VEGA": "Vega", "CURVATURE": "Curvature"}
SCENARIOS = {"LOW": "Low", "MEDIUM": "Medium", "HIGH": "High"}
RESULT_COLUMNS = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure",
                  "value", "note"]
COB = dt.date(2026, 1, 2)
DATE_FORMAT = "%d/%m/%Y"
DAYS_PER_YEAR = 360  # Act/360, the engine's default day count (DayCountConvention 2)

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


def engine_settings(settings: Mapping[str, str],
                    regime: str = "bcbs") -> tuple[dict[str, str], dict[str, str]]:
    """The engine's build parameters and calculation parameters for the case."""
    build = {"girr_sqrt2_div": str(_flag(settings, "girr_specified_on")).lower(),  # MAR21.44
             "fx_sqrt2_div": str(_flag(settings, "fx_specified_on")).lower(),  # MAR21.88
             "DayCountConvention": "2", "DateFormat": DATE_FORMAT}
    divisor = _flag(settings, "fx_curv_divisor_on") or _flag(settings, "fx_curv_divisor_all_on")
    calc = {"reporting_ccy": settings["reporting_ccy"], "jurisdiction": JURISDICTION[regime],
            "apply_fx_curv_div": str(divisor).lower()}  # MAR21.98
    return build, calc


def scenario_gamma(gamma: float, scenario: str, settings: Mapping[str, str]) -> float:
    """MAR21.6: the high and low correlation scenarios of a medium correlation."""
    if scenario == "HIGH":
        return min(float(settings["high_mult"]) * gamma, 1.0)
    if scenario == "LOW":
        return max(2.0 * gamma - 1.0, float(settings["low_mult"]) * gamma)
    return gamma


def case_csr_gamma(params: Mapping[str, Mapping[str, str]], scenario: str) -> list[list[float]]:
    """My CSR non-securitization gamma for buckets 1-18 (MAR21.57), zero on the diagonal.

    The sector correlation is that of the buckets' groups; between two named
    buckets of different credit quality it is multiplied by the rating
    correlation.
    """
    buckets, sector = params["csr_buckets"], params["csr_sector"]
    labels = {key.split(".")[0] for key in buckets}
    if labels != {str(b) for b in range(1, 19)}:
        raise ValueError("the case's CSR buckets are not the 18 of MAR21.51; the engine's BCBS gamma "
                         "has no CRR buckets, so --diagnostic needs a MAR case")
    rating = float(params["csr"]["GAMMA_RATING"])
    matrix = []
    for b in range(1, 19):
        line = []
        for c in range(1, 19):
            if b == c:
                line.append(0.0)
                continue
            qb, qc = buckets[f"{b}.quality"], buckets[f"{c}.quality"]
            named = buckets[f"{b}.type"] == "NAME" and buckets[f"{c}.type"] == "NAME"
            factor = rating if named and qb != qc else 1.0
            medium = factor * float(sector[f"{buckets[f'{b}.group']}|{buckets[f'{c}.group']}"])
            line.append(scenario_gamma(medium, scenario, params["settings"]))
        matrix.append(line)
    return matrix


def rated_gamma(buckets: Mapping[str, str], rating: Mapping[str, str],
                sector: Mapping[str, str], labels: Sequence[str],
                settings: Mapping[str, str], scenario: str) -> list[list[float]]:
    """γ between the given buckets, zero on the diagonal: the rating factor of the two buckets'
    rating groups times the sector correlation of their groups (Article 325aj), in a scenario."""
    matrix = []
    for b in labels:
        line = []
        for c in labels:
            if b == c:
                line.append(0.0)
                continue
            factor = float(rating[f"{buckets[f'{b}.rating']}|{buckets[f'{c}.rating']}"])
            medium = factor * float(sector[f"{buckets[f'{b}.group']}|{buckets[f'{c}.group']}"])
            line.append(scenario_gamma(medium, scenario, settings))
        matrix.append(line)
    return matrix


def case_csr_gamma_crr(params: Mapping[str, Mapping[str, str]], scenario: str) -> list[list[float]]:
    """My CSR non-securitization γ for the engine's CRR2 buckets 1-20 (Article 325aj, decision
    O3). The engine's bucket 10 takes the case's 10A, which has the group and rating group of 10B.
    """
    buckets = params["csr_buckets"]
    labels = [str(b) for b in range(1, 21)]
    labels[9] = "10A"
    if {key.split(".")[0] for key in buckets} != set(labels) | {"10B"}:
        raise ValueError("the case's CSR buckets are not the 20 of Article 325ah with 10A and 10B")
    for field in ("group", "rating"):
        if buckets[f"10A.{field}"] != buckets[f"10B.{field}"]:
            raise ValueError(f"buckets 10A and 10B differ in {field}; the engine has one bucket 10")
    return rated_gamma(buckets, params["csr_rating"], params["csr_sector"], labels,
                       params["settings"], scenario)


def case_ctp_gamma(params: Mapping[str, Mapping[str, str]], scenario: str) -> list[list[float]]:
    """My γ for the 18 buckets of the correlation trading portfolio (Article 325al(2), Table 6)."""
    buckets = params["csr_ctp_buckets"]
    labels = [str(b) for b in range(1, 19)]
    if {key.split(".")[0] for key in buckets} != set(labels):
        raise ValueError("the case's ACTP buckets are not the 18 of Article 325ak")
    return rated_gamma(buckets, params["csr_ctp_rating"], params["csr_sector"], labels,
                       params["settings"], scenario)


def _matrix(matrix: Sequence[Sequence[float]]) -> str:
    """A square matrix as the engine's ndarray JSON."""
    return json.dumps({"v": 1, "dim": [len(matrix), len(matrix)],
                       "data": [value for line in matrix for value in line]})


def diagnostic_calc_params(params: Mapping[str, Mapping[str, str]],
                           regime: str = "bcbs") -> dict[str, str]:
    """My correlations where the engine's differ, as its calculation parameters.

    BCBS: the CSR non-securitization γ of MAR21.57. CRR: the CSR non-securitization γ of
    Article 325aj, the ACTP γ of Article 325al(2) and its bond/CDS basis correlation of 99%
    (Article 325al(1)), and the γ of 0% between non-ACTP securitization buckets (Article
    325ao(1)).
    """
    out = {}
    for scenario, label in SCENARIOS.items():
        suffix = label.lower()
        if regime == "bcbs":
            out[f"csr_nonsec_delta_gamma_{suffix}"] = _matrix(case_csr_gamma(params, scenario))
            continue
        out[f"csr_nonsec_delta_gamma_{suffix}"] = _matrix(case_csr_gamma_crr(params, scenario))
        out[f"csr_ctp_delta_gamma_{suffix}"] = _matrix(case_ctp_gamma(params, scenario))
        zero = float(params["csr_sec"]["GAMMA"])
        size = len({key.split(".")[0] for key in params["csr_sec_buckets"]})
        out[f"csr_sec_nonctp_delta_gamma_{suffix}"] = _matrix(
            [[0.0 if b == c else zero for c in range(size)] for b in range(size)])
    if regime != "bcbs":
        out["csr_ctp_diff_basis_rho_base"] = params["csr_ctp"]["RHO_BASIS"]
    return out


def _column(years: str) -> str:
    """The engine's column for a tenor or option maturity, matched as the run
    matches its vertices (within 1e-6)."""
    value = float(years)
    for vertex, column in TENOR_COLUMNS.items():
        if abs(value - vertex) < VERTEX_TOLERANCE:
            return column
    raise KeyError(f"no engine column for {years} years")


def _tenor_column(row: Row) -> str:
    """The engine's column for a delta row; spot (blank or 0) goes to SensitivitySpot.

    Equity, FX, GIRR inflation and cross-currency basis have no tenor: the run
    ignores theirs, so they go to SensitivitySpot whatever the row holds.
    """
    tenor = row["tenor"]
    no_tenor = (row["risk_class"] in ("EQ", "FX")
                or (row["risk_class"] == "GIRR" and row["sub_type"] in ("INFLATION", "XCCY")))
    if no_tenor or not tenor.strip() or abs(float(tenor)) < VERTEX_TOLERANCE:
        return "SensitivitySpot"
    return _column(tenor)


def _years(value: float) -> str:
    return f"{value:g}Y"


def _base(row: Row, risk_class: str, category: str, reporting_ccy: str) -> dict[str, object]:
    """Columns common to delta, vega and curvature rows."""
    case_class = row["risk_class"]
    bucket = row["bucket"]
    out: dict[str, object] = {"COB": COB.strftime(DATE_FORMAT), "TradeId": row["id"],
                              "RiskCategory": category, "RiskClass": risk_class,
                              "RiskFactor": row["qualifier"], "BucketBCBS": bucket,
                              "SensitivityCcy": reporting_ccy}
    sub_type = row.get("sub_type", "")
    if case_class == "COM":
        out["CommodityLocation"] = sub_type
    elif sub_type:
        out["RiskFactorType"] = SUB_TYPE.get(sub_type, sub_type)
    else:
        out["RiskFactorType"] = DEFAULT_TYPE.get(case_class, "")
    if case_class == "CSR_SEC_NCTP":  # the case's qualifier is the tranche (MAR21.68)
        out["Tranche"] = row["qualifier"]
    if case_class == "FX":
        pair = f"{bucket}{reporting_ccy}"
        out["BucketBCBS"] = pair
        out["RiskFactor"] = pair
    return out


def mapped(rows: Iterable[dict[str, str]]) -> list[dict[str, str]]:
    """The case rows of the risk classes this adapter maps."""
    return [row for row in rows if row["risk_class"] in RISK_CLASS]


def unmapped_rows(case_dir: Path) -> list[str]:
    """The sensitivity rows of a risk class this adapter does not map, such as CSR_SEC_NCTP."""
    return [f"{row['id']}: risk class {row['risk_class']} (not mapped)"
            for name in ("delta.csv", "vega.csv", "curvature.csv")
            for row in read_csv(case_dir / name) if row["risk_class"] not in RISK_CLASS]


def risk_rows(case_dir: Path, settings: Mapping[str, str]) -> list[dict[str, object]]:
    """Delta, vega and curvature rows of the case in the engine's risk table; the rows of a risk
    class the adapter does not map are left out (unmapped_rows lists them)."""
    reporting_ccy = settings["reporting_ccy"]
    divide_all = _flag(settings, "fx_curv_divisor_all_on")
    rows: list[dict[str, object]] = []
    for row in mapped(read_csv(case_dir / "delta.csv")):
        out = _base(row, RISK_CLASS[row["risk_class"]], "Delta", reporting_ccy)
        out[_tenor_column(row)] = row["sensitivity"]
        rows.append(out)
    for row in mapped(read_csv(case_dir / "vega.csv")):
        out = _base(row, RISK_CLASS[row["risk_class"]], "Vega", reporting_ccy)
        if row["risk_class"] == "GIRR":
            out["RiskFactor"] = row["bucket"]
            # Inflation and cross-currency basis vega have no underlying
            # maturity; the engine then groups them by their risk factor type.
            if row["underlying_maturity"].strip():
                out["GirrVegaUnderlyingMaturity"] = _years(float(row["underlying_maturity"]))
        out[_column(row["option_maturity"])] = row["sensitivity"]
        rows.append(out)
    for row in mapped(read_csv(case_dir / "curvature.csv")):
        out = _base(row, RISK_CLASS[row["risk_class"]], "Delta", reporting_ccy)
        if not row["qualifier"]:
            out["RiskFactor"] = row["bucket"]
        out.update(dict.fromkeys(SENS_COLUMNS, "0.0"))
        out["PnL_Up"] = repr(-float(row["cvr_up"]))
        out["PnL_Down"] = repr(-float(row["cvr_down"]))
        if row["risk_class"] == "FX":
            not_reporting = row["references_reporting_ccy"].upper() != "TRUE"
            out["FxCurvDivEligibility"] = str(divide_all or not_reporting).lower()
        rows.append(out)
    return rows


def gross_jtd(notional: float, market_value: float, lgd: float) -> float:
    """MAR22.11-22.13: LGD x notional + P&L, floored at zero for a long, capped for a short."""
    jtd = lgd * notional + (market_value - notional)
    return max(jtd, 0.0) if notional >= 0 else min(jtd, 0.0)


def maturity_days(years: float) -> int:
    """Whole days from COB nearest the maturity, at least one for a positive maturity."""
    days = round(years * DAYS_PER_YEAR)
    return max(days, 1) if years > 0 else days


def maturity_date(years: float) -> str:
    """The date whose Act/360 year fraction from COB is nearest the case's maturity."""
    return (COB + dt.timedelta(days=maturity_days(years))).strftime(DATE_FORMAT)


def scaled_jtd(jtd: float, years: float) -> float:
    """The gross JTD whose product with the engine's year fraction is jtd x years.

    The engine reads the maturity as a date, in whole days. When the maturity
    is not a whole number of days, the JTD makes up the rounding, so the
    scaled JTD is the case's.
    """
    engine_years = maturity_days(years) / DAYS_PER_YEAR
    if engine_years == years or engine_years == 0:
        return jtd
    return jtd * years / engine_years


def drc_rows(case_dir: Path, params: Mapping[str, Mapping[str, str]],
             clamp_maturity: bool = False) -> list[dict[str, object]]:
    """Non-securitization DRC positions with the gross JTD the engine takes as input.

    With clamp_maturity the maturity is floored and capped (MAR22.15-18), for
    the diagnostic run.
    """
    seniority = params["drc_seniority"]
    low, high = float(params["drc"]["MIN_MATURITY"]), float(params["drc"]["MAX_MATURITY"])
    rows: list[dict[str, object]] = []
    for row in read_csv(case_dir / "drc.csv"):
        lgd = float(row["lgd"]) if row["lgd"].strip() else float(seniority[f"{row['seniority']}.1"])
        jtd = gross_jtd(float(row["notional"]), float(row["market_value"]), lgd)
        # A blank maturity means one year, as in the run (docs/methodology.md).
        maturity = float(row["maturity"]) if row["maturity"].strip() else high
        if clamp_maturity:
            maturity = min(max(maturity, low), high)
        rows.append({"COB": COB.strftime(DATE_FORMAT), "TradeId": row["id"],
                     "RiskCategory": "DRC", "RiskClass": "DRC_nonSec", "RiskFactor": row["obligor"],
                     "RiskFactorType": SENIORITY[row["seniority"]],
                     "CreditQuality": CREDIT_QUALITY.get(row["credit_quality"],
                                                         row["credit_quality"]),
                     "BucketBCBS": row["bucket"],
                     "MaturityDate": maturity_date(maturity),
                     "GrossJTD": repr(scaled_jtd(jtd, maturity))})
    return rows


def rrao_rows(case_dir: Path, params: Mapping[str, Mapping[str, str]],
              regime: str = "bcbs") -> tuple[list[dict[str, object]], list[str]]:
    """RRAO positions: a category with the exotic weight is exotic, the others are other.

    The engine has no multiplier of 0 (Delegated Regulation (EU) 2026/1221, Article 495p), so
    under --regime crr the positions of such a category are left out and listed. A case
    exported before the CRR3 move has no multiplier table; its categories count as 1.
    """
    weight, multiplier = params["rrao_rw"], params.get("rrao_multiplier", {})
    rows: list[dict[str, object]] = []
    left_out = []
    for row in read_csv(case_dir / "rrao.csv"):
        if regime == "crr" and float(multiplier.get(row["category"], 1)) == 0.0:
            left_out.append(f"{row['id']}: RRAO category {row['category']} has a multiplier of 0")
            continue
        exotic = weight[row["category"]] == weight["EXOTIC"]
        rows.append({"COB": COB.strftime(DATE_FORMAT), "TradeId": row["id"],
                     "RiskCategory": "RRAO", "RiskClass": "RRAO",
                     "EXOTIC_RRAO": str(exotic).lower(), "OTHER_RRAO": str(not exotic).lower(),
                     "Notional": row["gross_notional"]})
    return rows, left_out


def present_buckets(case_dir: Path) -> set[tuple[str, str, str]]:
    """(risk class, component, bucket) the case has inputs for; the engine reports every bucket."""
    present = set()
    for name, component in (("delta.csv", "DELTA"), ("vega.csv", "VEGA"),
                            ("curvature.csv", "CURVATURE")):
        present |= {(row["risk_class"], component, row["bucket"])
                    for row in mapped(read_csv(case_dir / name))}
    return present


def crr2_bucket(row: Mapping[str, object]) -> str:
    """The engine's CRR2 bucket for a risk-table row."""
    bucket = str(row.get("BucketBCBS", ""))
    case_class = RISK_CLASS_BACK.get(str(row.get("RiskClass", "")), "")
    return CRR2_BUCKET.get((case_class, bucket), bucket)


def write_inputs(case_dir: Path, out_dir: Path, diagnostic: bool = False,
                 regime: str = "bcbs") -> dict[str, Any]:
    """Write the engine's risk table; return what the run needs."""
    params = read_params(case_dir)
    settings = params["settings"]
    build, calc = engine_settings(settings, regime)
    if diagnostic:
        calc.update(diagnostic_calc_params(params, regime))
    rrao, left_out = rrao_rows(case_dir, params, regime)
    rows = risk_rows(case_dir, settings) + drc_rows(case_dir, params, diagnostic) + rrao
    for row in rows:  # the published build requires both bucket columns; BCBS ignores the CRR2 one
        row["BucketCRR2"] = crr2_bucket(row)
    write_csv(out_dir / "inputs" / "risk.csv", RISK_COLUMNS, rows)
    return {"build_params": build, "calc_params": calc, "regime": regime,
            "not_carried": unmapped_rows(case_dir) + left_out}


# --------------------------------------------------------------------------
# Results back into the levels of the case
# --------------------------------------------------------------------------


def _row(level: str, measure: str, value: Any, **keys: object) -> dict[str, object]:
    row: dict[str, object] = {"level": level, "measure": measure, "value": repr(float(value))}
    row.update(keys)
    return row


def case_bucket(risk_class: str, bucket: str, reporting_ccy: str) -> str:
    """The case's bucket name for an engine bucket (FX pairs back to the currency)."""
    if risk_class == "FX" and bucket.endswith(reporting_ccy):
        return bucket[: -len(reporting_ccy)]
    return bucket


def risk_class_requests(risk_class: str) -> list[tuple[str, str, str]]:
    """(component, scenario, engine measure) for one risk class's capital."""
    prefix = MEASURE_PREFIX[risk_class]
    return [(component, scenario, f"{prefix} {name}Charge {label}")
            for component, name in COMPONENT.items() for scenario, label in SCENARIOS.items()]


def bucket_requests(risk_class: str) -> list[tuple[str, str, str, str]]:
    """(component, scenario, case measure, engine measure) for one risk class's buckets."""
    prefix = MEASURE_PREFIX[risk_class]
    requests = []
    for scenario, label in SCENARIOS.items():
        if risk_class == "FX":
            requests.append(("DELTA", scenario, "K_b", f"{prefix} DeltaKb"))
        else:
            requests.append(("DELTA", scenario, "K_b", f"{prefix} DeltaKb {label}"))
        requests.append(("DELTA", scenario, "S_b", f"{prefix} DeltaSb"))
        requests.append(("VEGA", scenario, "K_b", f"{prefix} VegaKb {label}"))
        requests.append(("VEGA", scenario, "S_b", f"{prefix} VegaSb"))
        if risk_class in ("FX", "GIRR"):
            requests.append(("CURVATURE", scenario, "K_b", f"{prefix} Curvature Kb"))
            requests.append(("CURVATURE", scenario, "S_b", f"{prefix} Curvature Sb"))
        else:
            requests.append(("CURVATURE", scenario, "K_b", f"{prefix} Curvature Kb {label}"))
            requests.append(("CURVATURE", scenario, "S_b", f"{prefix} Curvature Sb {label}"))
    return requests


def _compute(dataset: Any, measures: Sequence[str], groupby: Sequence[str],
             filters: list[list[dict[str, Any]]], calc: Mapping[str, str]) -> list[dict[str, Any]]:
    # The engine needs a group-by key; COB is one date for every row, so it gives the total.
    request = {"measures": [[name, "scalar"] for name in measures],
               "groupby": list(groupby) or ["COB"],
               "filters": filters, "calc_params": dict(calc), "hide_zeros": False,
               "totals": False}
    frame = dataset.compute(request)
    return list(frame.to_dicts())


def _eq(field: str, value: str) -> list[dict[str, Any]]:
    return [{"op": "Eq", "field": field, "value": value}]


def run_engine(out_dir: Path, run: Mapping[str, Any], case_classes: Sequence[str],
               present: set[tuple[str, str, str]]) -> list[str]:
    """Build the engine's data set from the risk table and write results.csv."""
    ul = importlib.import_module("ultibi")
    pl = importlib.import_module("polars")
    calc = run["calc_params"]
    reporting_ccy = calc["reporting_ccy"]
    column = BUCKET_COLUMN[run.get("regime", "bcbs")]
    schema = {column: pl.Utf8 for column in RISK_COLUMNS}
    schema.update({column: pl.Float64 for column in NUMERIC_COLUMNS})
    frame = pl.read_csv(out_dir / "inputs" / "risk.csv", schema=schema)
    frame = frame.with_columns([(pl.col(c) == "true") for c in BOOL_COLUMNS])
    dataset = ul.FRTBDataSet.from_frame(frame, build_params=dict(run["build_params"]))
    messages = []
    try:
        dataset.validate()
    except Exception as error:  # the engine reports a missing column as an exception
        messages.append(str(error))
    dataset.prepare()

    rows: list[dict[str, object]] = []
    for case_class in case_classes:
        requests = risk_class_requests(case_class)
        values = _compute(dataset, [name for _, _, name in requests], [], [], calc)[0]
        for component, scenario, name in requests:
            rows.append(_row("risk_class", "capital", values[name], risk_class=case_class,
                             component=component, scenario=scenario))
        engine_class = RISK_CLASS[case_class]
        buckets = bucket_requests(case_class)
        names = sorted({name for *_, name in buckets})
        for item in _compute(dataset, names, [column], [_eq("RiskClass", engine_class)],
                             calc):
            bucket = case_bucket(case_class, str(item[column]), reporting_ccy)
            for component, scenario, measure, name in buckets:
                if (case_class, component, bucket) in present and item.get(name) is not None:
                    rows.append(_row("bucket", measure, item[name], risk_class=case_class,
                                     component=component, scenario=scenario, bucket=bucket))
    drc_filter = [_eq("RiskClass", "DRC_nonSec")]
    for item in _compute(dataset, ["DRC nonSec NetLongJTD", "DRC nonSec NetShortJTD"],
                         ["BucketBCBS", "RiskFactor"], drc_filter, calc):
        keys: dict[str, object] = {"bucket": item["BucketBCBS"], "name": item["RiskFactor"]}
        rows.append(_row("drc_obligor", "net_long_jtd", item["DRC nonSec NetLongJTD"] or 0.0, **keys))
        rows.append(_row("drc_obligor", "net_short_jtd",
                         -float(item["DRC nonSec NetShortJTD"] or 0.0), **keys))
    for key, weight in drc_risk_weights(dataset).items():
        rows.append(_row("drc_obligor", "risk_weight", weight, bucket=key[0], name=key[1]))
    drc_names = {"net_long_jtd": "DRC nonSec NetLongJTD", "net_short_jtd": "DRC nonSec NetShortJTD",
                 "hbr": "DRC nonSec HBR", "weighted_long": "DRC nonSec NetLongJTD Weighted",
                 "weighted_short": "DRC nonSec NetAbsShortJTD Weighted",
                 "charge": "DRC nonSec CapitalCharge"}
    for item in _compute(dataset, list(drc_names.values()), ["BucketBCBS"], drc_filter, calc):
        for measure, name in drc_names.items():
            value = float(item[name] or 0.0)
            rows.append(_row("drc_bucket", measure, -value if measure == "net_short_jtd" else value,
                             bucket=item["BucketBCBS"]))
    summary = {"SBM_LOW": "SBM Charge Low", "SBM_MEDIUM": "SBM Charge Medium",
               "SBM_HIGH": "SBM Charge High", "SBM": "SBM Charge",
               "DRC_NONSEC": "DRC nonSec CapitalCharge", "RRAO": "RRAO Charge",
               "TOTAL_WITHOUT_MULTIPLIERS": "SA Charge"}
    # the engine gives no total when a class it sums has no rows (a case without DRC or RRAO),
    # and no row at all when the case holds none it carries (securitizations only): such a total
    # is left out, so the comparison lists it as mine only rather than as 0
    values = (_compute(dataset, list(summary.values()), [], [], calc) or [dict.fromkeys(summary.values())])[0]
    rows += [_row("summary", measure, values[name]) for measure, name in summary.items()
             if values[name] is not None]
    labels = {scenario: values[f"SBM Charge {label}"] for scenario, label in SCENARIOS.items()}
    if all(value is not None for value in labels.values()):
        scenarios = {scenario: float(value) for scenario, value in labels.items()}
        rows.append({"level": "summary", "measure": "SBM_SCENARIO",
                     "value": max(scenarios, key=lambda name: scenarios[name])})
    write_csv(out_dir / "results.csv", RESULT_COLUMNS, rows)
    return messages


def drc_risk_weights(dataset: Any) -> dict[tuple[str, str], float]:
    """The risk weight the engine assigned to each obligor (from its prepared table)."""
    frame = dataset.frame()
    weights: dict[tuple[str, str], float] = {}
    for item in frame.to_dicts():
        if item.get("RiskClass") != "DRC_nonSec":
            continue
        listed = item.get("SensWeights") or [None]
        if listed[0] is not None:
            weights.setdefault((str(item["BucketBCBS"]), str(item["RiskFactor"])), float(listed[0]))
    return weights


def package_versions() -> dict[str, str]:
    versions = {}
    for name in ("ultibi", "polars", "pyarrow"):
        try:
            module = importlib.import_module(name)
            versions[name] = str(getattr(module, "__version__", "")) or _dist_version(name)
        except ImportError:
            versions[name] = "missing"
    return versions


def _dist_version(name: str) -> str:
    metadata = importlib.import_module("importlib.metadata")
    try:
        return str(metadata.version(name))
    except metadata.PackageNotFoundError:
        return "unknown"


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument("case_dir", type=Path, help="folder written by tools/export_benchmark_case.py")
    parser.add_argument("out_dir", type=Path, help="folder for the engine's input and results")
    parser.add_argument("--regime", choices=sorted(JURISDICTION), default="bcbs",
                        help="the engine's parameter set: BCBS, or CRR2 for a CRR3 case")
    parser.add_argument("--diagnostic", action="store_true",
                        help="pass my CSR gamma and the floored and capped DRC maturity")
    args = parser.parse_args(argv)
    manifest = json.loads((args.case_dir / "manifest.json").read_text(encoding="utf-8"))
    run = write_inputs(args.case_dir, args.out_dir, args.diagnostic, args.regime)
    run["diagnostic"] = args.diagnostic
    classes = sorted({row["risk_class"] for name in ("delta.csv", "vega.csv", "curvature.csv")
                      for row in mapped(read_csv(args.case_dir / name))}, key=list(RISK_CLASS).index)
    run["validation"] = run_engine(args.out_dir, run, classes, present_buckets(args.case_dir))
    run.update({"case_commit": manifest["commit"], "case_variant": manifest["variant"],
                "python": sys.version.split()[0], "packages": package_versions(),
                "cob": COB.strftime(DATE_FORMAT)})
    (args.out_dir / "run.json").write_text(json.dumps(run, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {args.out_dir / 'results.csv'}; validation messages: {len(run['validation'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
