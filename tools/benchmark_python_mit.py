"""Run a benchmark case through the independent Python implementation (#445).

The implementation is a Python project under the MIT license that covers the
sensitivities-based method for the seven risk classes, DRC and RRAO
(docs/benchmark.md). It is installed in its own environment at a pinned
commit and is never a dependency of this repository. This adapter:

1. translates the neutral case of tools/export_benchmark_case.py into the
   implementation's three CSV inputs (sensitivities, DRC positions, RRAO
   positions), with its BCBS parameter set and the discretions of the case's
   params.csv;
2. reads them back through the implementation's own loaders and validation,
   runs its engine, and writes its results in the levels of the case's
   results.csv, so tools/compare_benchmark.py can compare the two.

Run it with the Python of the environment that has the implementation's
packages (numpy, pandas):

    python tools/benchmark_python_mit.py CASE_DIR IMPL_DIR OUT_DIR [--regime crr]

--regime picks the implementation's parameter set: bcbs (the default) its
BCBS regime, crr its EU regime (#488), which adds to the BCBS set the EU ETS
risk weight and tenor divisor, the 0% DRC weight, the RRAO exemptions and the
two multipliers of Delegated Regulation (EU) 2026/1221. The adapter sets both
multipliers to 1, so the implementation reports its totals without them, and
leaves out the CSR non-securitization rows: the implementation has the 18
buckets of MAR21.51, not the 20 of CRR Article 325ah.

IMPL_DIR is the checkout of the implementation. OUT_DIR receives
inputs/*.csv, results.csv and run.json (the commit of IMPL_DIR, the settings
used, the validation messages and every case row the inputs could not carry).
The translation itself uses only the standard library and is tested in
tests/test_benchmark_adapter.py without the implementation.
"""

from __future__ import annotations

import argparse
import csv
import importlib
import json
import subprocess
import sys
from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

SENS_COLUMNS = ["trade_id", "risk_class", "measure", "bucket", "qualifier", "tenor",
                "underlying_tenor", "subtype", "amount", "cvr_up", "cvr_down", "eu_ets",
                "covered_aa", "fx_cross_option"]
DRC_COLUMNS = ["position_id", "drc_class", "bucket", "obligor", "seniority", "rating",
               "notional", "market_value", "pnl", "maturity", "instrument", "rw", "zero_rw",
               "hedge_maturity"]
RRAO_COLUMNS = ["position_id", "description", "rrao_type", "notional", "eu_exempt"]

RISK_CLASS = {"GIRR": "GIRR", "CSR_NS": "CSR_NS", "EQ": "EQ", "COM": "COMM", "FX": "FX"}
RISK_CLASS_BACK = {theirs: mine for mine, theirs in RISK_CLASS.items()}
SUB_TYPE = {"YIELD": "Yield", "INFLATION": "Inflation", "XCCY": "XCCY", "BOND": "Bond",
            "CDS": "CDS", "SPOT": "Spot", "REPO": "Repo"}
DRC_BUCKET = {"CORP": "Corporates", "SOV": "Sovereigns", "LGM": "Local governments"}
DRC_BUCKET_BACK = {theirs: mine for mine, theirs in DRC_BUCKET.items()}
SENIORITY = {"SENIOR": "Senior", "NON_SENIOR": "NonSenior", "EQUITY": "Equity",
             "COVERED": "Covered"}
RATING = {"AAA": "AAA", "AA": "AA", "A": "A", "BBB": "BBB", "BB": "BB", "B": "B", "CCC": "CCC",
          "UNRATED": "Unrated", "DEFAULTED": "Defaulted"}
# A case exported after the DRC moved to the CRR (#472) names credit quality steps. Each is sent
# as the rating band with the same risk weight (step 1 as AAA, 0.5%), and ZERO_RW, the 0% of CRR
# Article 325y(2), with the zero-weight flag.
RATING |= {"CQS1": "AAA", "CQS2": "A", "CQS3": "BBB", "CQS4": "BB", "CQS5": "B", "CQS6": "CCC", "ZERO_RW": "AAA"}
ZERO_RW = "ZERO_RW"
# Case buckets the implementation does not split; EU ETS carbon trading (bucket 3a) is its
# bucket 3 with the EU ETS flag.
COM_BUCKET = {"3A": "3", "3B": "3"}
EU_ETS_BUCKET = "3A"
COMPONENT = {"Delta": "DELTA", "Vega": "VEGA", "Curvature": "CURVATURE"}
SCENARIO = {"Low": "LOW", "Medium": "MEDIUM", "High": "HIGH"}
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


def read_settings(case_dir: Path) -> dict[str, str]:
    """The settings table of params.csv: reporting currency and discretions."""
    return {row["key"]: row["value"] for row in read_csv(case_dir / "params.csv")
            if row["table"] == "settings"}


def read_params(case_dir: Path) -> dict[str, dict[str, str]]:
    """params.csv as {table: {key: value}}."""
    tables: dict[str, dict[str, str]] = {}
    for row in read_csv(case_dir / "params.csv"):
        tables.setdefault(row["table"], {})[row["key"]] = row["value"]
    return tables


def regime_options(settings: dict[str, str], regime: str = "bcbs") -> tuple[dict[str, object], list[str]]:
    """Keyword arguments of the implementation's regime that match the case.

    The second value lists the case settings the implementation cannot carry.
    """
    flag = {key: value.upper() == "TRUE" for key, value in settings.items()}
    options: dict[str, object] = {
        "reporting_ccy": settings["reporting_ccy"],
        "girr_sqrt2": flag.get("girr_specified_on", False),        # MAR21.44
        "fx_sqrt2": flag.get("fx_specified_on", False),            # MAR21.88
        "fx_curvature_scalar": flag.get("fx_curv_divisor_on", False),  # MAR21.98
        "covered_aa_reduced_rw": False,  # the case has no covered-bond rating flag
    }
    if regime == "crr":
        options.update({
            "eu_sbm_multiplier": 1.0,   # reported without Article 495s(1)
            "eu_bank_multiplier": 1.0,  # reported without Article 495v
            "eu_rrao_exemptions": True,  # Article 495p
            "eu_zero_rw_sovereigns": True,  # Article 325y(2)
            "eu_drc_cash_hedge_maturity": flag.get("drc_equity_any_maturity", False),  # Article 495q(a)
        })
    unsupported = []
    if flag.get("fx_curv_divisor_all_on", False):
        unsupported.append("fx_curv_divisor_all_on: the implementation divides only options "
                           "that do not reference the reporting currency")
    return options, unsupported


def _sub_type(value: str) -> str:
    return SUB_TYPE.get(value, value)


def _fx_vega_bucket(currency: str, reporting_ccy: str) -> str:
    """The implementation names FX vega buckets by currency pair."""
    return f"{currency}/{reporting_ccy}"


def carried(regime: str = "bcbs") -> set[str]:
    """The case risk classes this adapter maps under the regime."""
    return set(RISK_CLASS) - {"CSR_NS"} if regime == "crr" else set(RISK_CLASS)


def mapped(rows: Iterable[dict[str, str]], regime: str = "bcbs") -> list[dict[str, str]]:
    """The case rows of the risk classes this adapter maps."""
    classes = carried(regime)
    return [row for row in rows if row["risk_class"] in classes]


def unmapped_rows(case_dir: Path, regime: str = "bcbs") -> list[str]:
    """The sensitivity rows of a risk class this adapter does not map, such as CSR_SEC_NCTP."""
    classes = carried(regime)
    return [f"{row['id']}: risk class {row['risk_class']} (not mapped)"
            for name in ("delta.csv", "vega.csv", "curvature.csv")
            for row in read_csv(case_dir / name) if row["risk_class"] not in classes]


def _bucket(row: Row) -> str:
    """The implementation's bucket of a sensitivity row."""
    if row["risk_class"] == "COM":
        return COM_BUCKET.get(row["bucket"], row["bucket"])
    return row["bucket"]


def _eu_ets(row: Row) -> bool:
    return row["risk_class"] == "COM" and row["bucket"] == EU_ETS_BUCKET


def sensitivity_rows(case_dir: Path, reporting_ccy: str,
                     regime: str = "bcbs") -> list[dict[str, object]]:
    """Delta, vega and curvature rows of the case in the implementation's format; the rows of a
    risk class the adapter does not map are left out (unmapped_rows lists them)."""
    rows: list[dict[str, object]] = []
    for row in mapped(read_csv(case_dir / "delta.csv"), regime):
        rows.append({"trade_id": row["id"], "risk_class": RISK_CLASS[row["risk_class"]],
                     "measure": "Delta", "bucket": _bucket(row), "qualifier": row["qualifier"],
                     "tenor": row["tenor"], "subtype": _sub_type(row["sub_type"]),
                     "amount": row["sensitivity"], "eu_ets": _eu_ets(row)})
    for row in mapped(read_csv(case_dir / "vega.csv"), regime):
        risk_class = RISK_CLASS[row["risk_class"]]
        bucket = _bucket(row)
        if risk_class == "FX":
            bucket = _fx_vega_bucket(bucket, reporting_ccy)
        rows.append({"trade_id": row["id"], "risk_class": risk_class, "measure": "Vega",
                     "bucket": bucket, "qualifier": row["qualifier"],
                     "tenor": row["option_maturity"], "underlying_tenor": row["underlying_maturity"],
                     "subtype": _sub_type(row["sub_type"]), "amount": row["sensitivity"],
                     "eu_ets": _eu_ets(row)})
    for row in mapped(read_csv(case_dir / "curvature.csv"), regime):
        rows.append({"trade_id": row["id"], "risk_class": RISK_CLASS[row["risk_class"]],
                     "measure": "Curvature", "bucket": _bucket(row), "qualifier": row["qualifier"],
                     "eu_ets": _eu_ets(row),
                     "subtype": _sub_type(row["sub_type"]), "cvr_up": row["cvr_up"],
                     "cvr_down": row["cvr_down"],
                     "fx_cross_option": row["references_reporting_ccy"].upper() != "TRUE"})
    return rows


def drc_rows(case_dir: Path) -> tuple[list[dict[str, object]], list[str]]:
    """DRC positions of the case, and the rows whose LGD override is not carried."""
    rows: list[dict[str, object]] = []
    not_carried = []
    for row in read_csv(case_dir / "drc.csv"):
        if row["lgd"].strip():
            not_carried.append(f"{row['id']}: LGD override {row['lgd']} (no LGD input)")
        rows.append({"position_id": row["id"], "drc_class": "NonSec",
                     "bucket": DRC_BUCKET[row["bucket"]], "obligor": row["obligor"],
                     "seniority": SENIORITY[row["seniority"]], "rating": RATING[row["credit_quality"]],
                     "notional": row["notional"], "market_value": row["market_value"],
                     "maturity": row["maturity"], "zero_rw": row["credit_quality"] == ZERO_RW})
    return rows, not_carried


def rrao_rows(case_dir: Path) -> list[dict[str, object]]:
    """RRAO positions: a category with the exotic weight is exotic, the others are other; a
    category with a multiplier of 0 (Article 495p) is exempt, which the EU regime applies. A
    case exported before the CRR3 move has no multiplier table; its categories count as 1."""
    params = read_params(case_dir)
    weight, multiplier = params["rrao_rw"], params.get("rrao_multiplier", {})
    return [{"position_id": row["id"], "description": row["id"],
             "rrao_type": "Exotic" if weight[row["category"]] == weight["EXOTIC"] else "Other",
             "notional": row["gross_notional"],
             "eu_exempt": float(multiplier.get(row["category"], 1)) == 0.0}
            for row in read_csv(case_dir / "rrao.csv")]


def write_inputs(case_dir: Path, out_dir: Path, regime: str = "bcbs") -> dict[str, Any]:
    """Write the implementation's three input files; return what the run needs."""
    settings = read_settings(case_dir)
    options, unsupported = regime_options(settings, regime)
    drc, not_carried = drc_rows(case_dir)
    write_csv(out_dir / "inputs" / "sensitivities.csv", SENS_COLUMNS,
              sensitivity_rows(case_dir, settings["reporting_ccy"], regime))
    write_csv(out_dir / "inputs" / "drc_positions.csv", DRC_COLUMNS, drc)
    write_csv(out_dir / "inputs" / "rrao_positions.csv", RRAO_COLUMNS, rrao_rows(case_dir))
    return {"regime_name": regime, "regime": options, "unsupported_settings": unsupported,
            "not_carried": not_carried + unmapped_rows(case_dir, regime)}


# --------------------------------------------------------------------------
# Results back into the levels of the case
# --------------------------------------------------------------------------


def _bucket_name(risk_class: str, bucket: object) -> str:
    text = str(bucket)
    if risk_class == "FX" and "/" in text:
        return text.split("/")[0]
    return text


def _row(level: str, measure: str, value: Any, **keys: object) -> dict[str, object]:
    row: dict[str, object] = {"level": level, "measure": measure, "value": repr(float(value))}
    row.update(keys)
    return row


def sbm_results(by_class: list[dict[str, Any]], buckets: list[dict[str, Any]]) -> list[dict[str, object]]:
    """risk_class and bucket levels from the implementation's SBM tables."""
    rows = []
    for item in by_class:
        rows.append(_row("risk_class", "capital", item["capital"],
                         risk_class=RISK_CLASS_BACK[item["risk_class"]],
                         component=COMPONENT[item["measure"]], scenario=SCENARIO[item["scenario"]]))
    for item in buckets:
        risk_class = RISK_CLASS_BACK[item["risk_class"]]
        keys: dict[str, object] = {"risk_class": risk_class, "component": COMPONENT[item["measure"]],
                                   "scenario": SCENARIO[item["scenario"]],
                                   "bucket": _bucket_name(item["risk_class"], item["bucket"])}
        direction = item.get("direction")
        note = str(direction).upper() if isinstance(direction, str) else ""
        rows.append(_row("bucket", "K_b", item["K_b"], note=note, **keys))
        rows.append(_row("bucket", "S_b", item["S_b"], note=note, **keys))
        rows.append(_row("bucket", "risk_factors", item["n_factors"], note=note, **keys))
    return rows


def drc_results(net: list[dict[str, Any]], buckets: list[dict[str, Any]]) -> list[dict[str, object]]:
    """drc_obligor and drc_bucket levels; net short JTD as a positive amount, as in the case."""
    rows = []
    for item in net:
        keys: dict[str, object] = {"bucket": DRC_BUCKET_BACK[item["bucket"]], "name": item["obligor"]}
        rows.append(_row("drc_obligor", "net_long_jtd", item["net_long"], **keys))
        rows.append(_row("drc_obligor", "net_short_jtd", -float(item["net_short"]), **keys))
        rows.append(_row("drc_obligor", "risk_weight", item["rw"], **keys))
    for item in buckets:
        bucket = DRC_BUCKET_BACK[item["bucket"]]
        rows.append(_row("drc_bucket", "net_long_jtd", item["net_long"], bucket=bucket))
        rows.append(_row("drc_bucket", "net_short_jtd", -float(item["net_short"]), bucket=bucket))
        rows.append(_row("drc_bucket", "hbr", item["HBR"], bucket=bucket))
        rows.append(_row("drc_bucket", "weighted_long", item["RW_long"], bucket=bucket))
        rows.append(_row("drc_bucket", "weighted_short", item["RW_short"], bucket=bucket))
        rows.append(_row("drc_bucket", "charge", item["DRC_b"], bucket=bucket))
    return rows


def summary_results(totals: dict[str, float], sbm: float, drc_nonsec: float, rrao: float,
                    total: float) -> list[dict[str, object]]:
    rows = [_row("summary", f"SBM_{SCENARIO[name]}", value) for name, value in totals.items()]
    binding = max(totals, key=lambda name: totals[name])
    rows.append({"level": "summary", "measure": "SBM_SCENARIO", "value": SCENARIO[binding]})
    rows += [_row("summary", "SBM", sbm), _row("summary", "DRC_NONSEC", drc_nonsec),
             _row("summary", "RRAO", rrao), _row("summary", "TOTAL_WITHOUT_MULTIPLIERS", total)]
    return rows


# --------------------------------------------------------------------------
# Running the implementation
# --------------------------------------------------------------------------


def _records(frame: Any) -> list[dict[str, Any]]:
    return [] if frame is None or len(frame) == 0 else list(frame.to_dict("records"))


def run_implementation(impl_dir: Path, out_dir: Path, regime: dict[str, object],
                       name: str = "bcbs") -> dict[str, Any]:
    """Load the inputs through the implementation's loaders and run its engine."""
    sys.path.insert(0, str(impl_dir))
    schema = importlib.import_module("frtb.schema")
    engine = importlib.import_module("frtb.engine")
    params = importlib.import_module("frtb.params")
    inputs = out_dir / "inputs"
    sens = schema.normalise_sensitivities(schema.read_table(str(inputs / "sensitivities.csv")))
    drc = schema.normalise_drc(schema.read_table(str(inputs / "drc_positions.csv")))
    rrao = schema.normalise_rrao(schema.read_table(str(inputs / "rrao_positions.csv")))
    messages = (schema.validate_sensitivities(sens, regime["reporting_ccy"])
                + schema.validate_drc(drc) + schema.validate_rrao(rrao))
    factory = params.Regime.eu_transitional if name == "crr" else params.Regime.bcbs
    result = engine.compute_frtb(sens, drc, rrao, factory(**regime))
    totals = {str(name): float(value) for name, value in result.sbm.totals.items()}
    rows = (sbm_results(_records(result.sbm.by_class), _records(result.sbm.buckets))
            + drc_results(_records(result.drc.net), _records(result.drc.buckets))
            + summary_results(totals, result.sbm.capital, float(result.drc.by_class["NonSec"]),
                              result.rrao.capital, result.total))
    write_csv(out_dir / "results.csv", RESULT_COLUMNS, rows)
    return {"validation": list(messages), "binding_scenario": SCENARIO[result.sbm.binding_scenario]}


def package_versions() -> dict[str, str]:
    versions = {}
    for name in ("numpy", "pandas"):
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
    parser.add_argument("impl_dir", type=Path, help="checkout of the implementation")
    parser.add_argument("out_dir", type=Path, help="folder for its inputs and results")
    parser.add_argument("--regime", choices=("bcbs", "crr"), default="bcbs",
                        help="the implementation's parameter set: BCBS, or its EU regime")
    args = parser.parse_args(argv)
    manifest = json.loads((args.case_dir / "manifest.json").read_text(encoding="utf-8"))
    run = write_inputs(args.case_dir, args.out_dir, args.regime)
    run.update(run_implementation(args.impl_dir.resolve(), args.out_dir, run["regime"],
                                  args.regime))
    run.update({"case_commit": manifest["commit"], "case_variant": manifest["variant"],
                "implementation_commit": git_commit(args.impl_dir),
                "python": sys.version.split()[0], "packages": package_versions()})
    (args.out_dir / "run.json").write_text(json.dumps(run, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {args.out_dir / 'results.csv'}; validation messages: {len(run['validation'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
