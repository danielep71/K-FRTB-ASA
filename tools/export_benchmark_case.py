"""Export a portfolio and my results as a neutral benchmark case (#444).

The case is a folder of CSV files that an adapter can translate into the input
format of another FRTB SA implementation, plus my results to compare its
output with. It is read from a workbook through the independent reference,
tests/frtb_reference.py, so the inputs are the values the run reads and the
results are the reference's (they reconcile with the VBA engine):

    delta.csv, vega.csv, curvature.csv  the sensitivity rows the run accepts
    drc.csv, drc_sec.csv, rrao.csv      the positions the run accepts
    params.csv                          every parameter value the run used
    results.csv                         capital per risk class, component and
                                        scenario; bucket values; DRC per
                                        bucket and obligor; the summary
    manifest.json                       commit, workbook, variant, date, files
                                        and the rows left out; for a case of
                                        the synthetic suite, its purpose,
                                        articles and requirements

A row the run rejects is left out of the input files and listed in the
manifest, so every implementation gets only the rows my run accepts. The
method that compares the case is docs/benchmark.md.

Usage:
    python3 tools/export_benchmark_case.py OUT_DIR
    python3 tools/export_benchmark_case.py OUT_DIR --variant invalid-rows
    python3 tools/export_benchmark_case.py OUT_DIR --variant crr3-coverage
    python3 tools/export_benchmark_case.py OUT_DIR --workbook path/to/run.xlsm
    python3 tools/export_benchmark_case.py OUT_DIR --case GIRR-ERM2
    python3 tools/export_benchmark_case.py OUT_DIR --suite

--case writes one case of the synthetic suite of tests/benchmark_suite.py (#649),
--suite every case, each in a folder named after it, with suite.json listing them.
"""

from __future__ import annotations

import argparse
import csv
import json
import subprocess
import sys
from collections.abc import Iterable, Sequence
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tests"))

import acceptance_cases as cases  # noqa: E402
import benchmark_suite as suite  # noqa: E402
import frtb_reference as ref  # noqa: E402

TEMPLATE = REPO_ROOT / "src" / "workbook" / "FRTB_Template.xlsx"
FORMAT_VERSION = 1
VARIANTS = ("sample", "invalid-rows", "crr3-coverage")
SUITE_VARIANT = "suite"  # the variant of the manifest of a case of the synthetic suite

# Rows the crr3-coverage variant adds to the sample, so the case reaches the CRR3 provisions
# that the sample leaves untouched (#488): an ERM II currency for GIRR (Article 325ag(2)) and FX
# (Article 325av(3)), a currency and a pair outside the specified lists (Articles 325ae(3),
# 325av(4)), a second inflation curve and a basis over the US dollar (Article 325l(5) and (6)),
# the CSR buckets of Table 4 that the sample does not use (Article 325ah), the commodity buckets
# 3a and 3b (Article 325as), small-cap equity vega (Article 325ax(2)), the DRC steps 5 and
# defaulted (Article 325y(1)) and the RRAO categories with a multiplier of 0 (Delegated
# Regulation (EU) 2026/1221, Article 495p).
CRR3_COVERAGE_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [
        ["B01", "GIRR", "DKK", "CIBOR", "YIELD", 5, 200_000],
        ["B02", "GIRR", "PLN", "WIBOR", "YIELD", 2, -150_000],
        ["B03", "GIRR", "EUR", "HICPXT", "INFLATION", None, 50_000],
        ["B04", "GIRR", "GBP", "SONIA", "YIELD", 10, 120_000],
        ["B05", "GIRR", "GBP", "USD", "XCCY", None, 30_000],
        ["B06", "FX", "DKK", "DKK", None, None, 1_000_000],
        ["B07", "FX", "PLN", "PLN", None, None, -400_000],
        ["B08", "CSR_NS", "10A", "COVERED_X", "BOND", 5, 100_000],
        ["B09", "CSR_NS", "10B", "COVERED_Y", "BOND", 5, 80_000],
        ["B10", "CSR_NS", 9, "COVERED_EU", "BOND", 3, 70_000],
        ["B11", "CSR_NS", 2, "MDB_A", "BOND", 5, 50_000],
        ["B12", "CSR_NS", 11, "SOV_HY", "BOND", 5, 40_000],
        ["B13", "CSR_NS", 20, "CDX_HY", "CDS", 5, -60_000],
        ["B14", "COM", "3A", "EUA", "ICE_ENDEX", 1, 200_000],
        ["B15", "COM", "3A", "EUA", "ICE_ENDEX", 2, -150_000],
        ["B16", "COM", "3B", "UKA", "ICE_ENDEX", 1, 100_000],
    ],
    "In_Vega": [["B17", "EQ", 9, "SMALL_CO", None, 1, None, 50_000]],
    "In_DRC": [
        ["B18", "CORP_D", "CORP", "DEFAULTED", "SENIOR", 100_000, 20_000, 1, None],
        ["B19", "CORP_E", "CORP", "CQS5", "SENIOR", 200_000, 190_000, 2, None],
    ],
    "In_RRAO": [["B20", "BERMUDAN", 1_000_000], ["B21", "REALIZED_VOL", 500_000],
                ["B22", "EXOTIC_HEDGE", 300_000]],
}

# The columns of each input file, in the order of the input sheet.
INPUT_COLUMNS = {
    "delta": ["id", "risk_class", "bucket", "qualifier", "sub_type", "tenor", "sensitivity"],
    "vega": ["id", "risk_class", "bucket", "qualifier", "sub_type", "option_maturity",
             "underlying_maturity", "sensitivity"],
    "curvature": ["id", "risk_class", "bucket", "qualifier", "sub_type", "cvr_up", "cvr_down",
                  "references_reporting_ccy"],
    "drc": ["id", "obligor", "bucket", "credit_quality", "seniority", "notional", "market_value",
            "maturity", "lgd"],
    "drc_sec": ["id", "portfolio", "pool", "tranche", "bucket", "product", "risk_weight", "credit_quality",
                "market_value", "maturity", "cash"],
    "rrao": ["id", "category", "gross_notional"],
}
PARAMS_COLUMNS = ["table", "key", "value"]
RESULTS_COLUMNS = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure",
                   "value", "note"]
# The sub-type a blank delta sub-type stands for (In_Delta, workbook guide).
DELTA_DEFAULT_SUB_TYPE = {"GIRR": "YIELD", "CSR_NS": "BOND", "EQ": "SPOT"}


def _number(value: Any) -> float | str:
    """A numeric input as a float, or an empty string when it is blank."""
    return "" if value is None or (isinstance(value, str) and not value.strip()) else ref._num(value)


def _float_text(value: float) -> str:
    """A float written with every digit, so the case keeps full precision."""
    return repr(float(value))


def _cell(value: Any) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return _float_text(value)
    return "" if value is None else str(value)


# ---------------------------------------------------------------------------
# Inputs
# ---------------------------------------------------------------------------
def _accepted(p: ref.Params, sheet: str, row: list[Any]) -> bool:
    """True when the reference keeps the row on its own."""
    if sheet == "delta":
        return bool(ref.delta_risk_factors(p, [row]))
    if sheet == "vega":
        return bool(ref.vega_risk_factors(p, [row]))
    if sheet == "curvature":
        return bool(ref.curvature_risk_factors(p, [row]))
    if sheet == "drc":
        return bool(ref.drc(p, [row])[1])
    if sheet == "drc_sec":
        return bool(ref.drc_sec(p, [row])["groups"])
    category = ref._text(row[1])
    return category in p.rrao_rw and ref._is_num(row[2]) and ref._num(row[2]) >= 0


def _split_obligors(p: ref.Params, rows: Iterable[list[Any]]) -> set[str]:
    """Obligors entered in more than one DRC bucket: the run drops all their rows (CRR Article 325y(3))."""
    buckets: dict[str, set[str]] = {}
    for row in rows:
        buckets.setdefault(ref._text(row[1]), set()).add(ref._text(row[2]))
    return {name for name, seen in buckets.items() if len(seen) > 1}


def _split_tranches(rows: Iterable[list[Any]]) -> set[tuple[str, ...]]:
    """Securitization groups entered in more than one bucket: the run drops all their rows (CRR Article 325aa(5))."""
    buckets: dict[tuple[str, ...], set[str]] = {}
    for row in rows:
        buckets.setdefault(_tranche_key(row), set()).add(ref._text(row[4]))
    return {key for key, seen in buckets.items() if len(seen) > 1}


def _tranche_key(row: list[Any]) -> tuple[str, ...]:
    """The portfolio, pool, tranche and product of a securitization row: the positions that net."""
    return (ref._text(row[1]), ref._text(row[2]), ref._text(row[3]), ref._text(row[5]) or "TRANCHED")


def _normalized(sheet: str, row: list[Any]) -> list[Any]:
    """The row as the run reads it: trimmed upper-case codes, numbers, defaults."""
    if sheet in ("delta", "vega", "curvature"):
        rc, bucket = ref._text(row[1]), ref._label(row[2])
        qualifier, sub = ref._text(row[3]), ref._text(row[4])
        if sheet == "delta":
            sub = sub or DELTA_DEFAULT_SUB_TYPE.get(rc, "")
            return [row[0], rc, bucket, qualifier, sub, _number(row[5]), ref._num(row[6])]
        if sheet == "vega":
            return [row[0], rc, bucket, qualifier, sub, _number(row[5]), _number(row[6]),
                    ref._num(row[7])]
        # an accepted row holds TRUE, FALSE or a blank (FALSE) here (ref._flag)
        flag = row[7] is True or ref._text(row[7]) == "TRUE"
        return [row[0], rc, bucket, qualifier, sub, ref._num(row[5]), ref._num(row[6]), flag]
    if sheet == "drc":
        return [row[0], ref._text(row[1]), ref._text(row[2]), ref._text(row[3]), ref._text(row[4]),
                ref._num(row[5]), ref._num(row[6]), _number(row[7]), _number(row[8])]
    if sheet == "drc_sec":
        return [row[0], ref._text(row[1]), ref._text(row[2]), ref._text(row[3]), ref._text(row[4]),
                ref._text(row[5]) or "TRANCHED", _number(row[6]), ref._text(row[7]), ref._num(row[8]),
                _number(row[9]), ref._text(row[10]) or "N"]
    return [row[0], ref._text(row[1]), ref._num(row[2])]


def split_inputs(p: ref.Params, inputs: dict[str, list[list[Any]]]
                 ) -> tuple[dict[str, list[list[Any]]], dict[str, list[str]]]:
    """Return the accepted rows of each input, normalized, and the IDs left out."""
    accepted: dict[str, list[list[Any]]] = {}
    rejected: dict[str, list[str]] = {}
    for sheet in INPUT_COLUMNS:
        rows = inputs[sheet]
        kept = [row for row in rows if _accepted(p, sheet, row)]
        if sheet == "drc":
            split = _split_obligors(p, kept)
            kept = [row for row in kept if ref._text(row[1]) not in split]
        if sheet == "drc_sec":
            tranches = _split_tranches(kept)
            kept = [row for row in kept if _tranche_key(row) not in tranches]
        kept_ids = {id(row) for row in kept}
        accepted[sheet] = [_normalized(sheet, row) for row in kept]
        rejected[sheet] = [str(row[0]) for row in rows if id(row) not in kept_ids]
    return accepted, rejected


# ---------------------------------------------------------------------------
# Parameters
# ---------------------------------------------------------------------------
def _key(value: Any) -> str:
    if isinstance(value, tuple):
        return "|".join(_cell(v) for v in value)
    return _cell(value)


def params_rows(p: ref.Params) -> list[list[str]]:
    """Every parameter as (table, key, value), one value per row, in a stable order."""
    rows: list[list[str]] = []
    for name in ref.Params.__annotations__:
        value = getattr(p, name)
        if isinstance(value, dict):
            for key in sorted(value, key=_key):
                item = value[key]
                if isinstance(item, dict):
                    rows += [[name, f"{_key(key)}.{field}", _cell(v)] for field, v in item.items()]
                elif isinstance(item, (list, tuple)):
                    rows += [[name, f"{_key(key)}.{i}", _cell(v)] for i, v in enumerate(item)]
                else:
                    rows.append([name, _key(key), _cell(item)])
        elif isinstance(value, set):
            rows += [[name, _key(v), "TRUE"] for v in sorted(value)]
        elif isinstance(value, list):
            for i, item in enumerate(value):
                if isinstance(item, tuple):
                    rows.append([name, _key(item[:-1]), _cell(item[-1])])
                else:
                    rows.append([name, str(i), _cell(item)])
        else:
            rows.append(["settings", name, _cell(value)])
    return rows


# ---------------------------------------------------------------------------
# Results
# ---------------------------------------------------------------------------
def results_rows(result: dict[str, Any]) -> list[list[str]]:
    """My results at every level docs/benchmark.md compares."""
    rows: list[list[str]] = []

    def add(level: str, measure: str, value: Any, rc: str = "", comp: str = "", scen: str = "",
            bucket: str = "", name: str = "", note: str = "") -> None:
        rows.append([level, rc, comp, scen, bucket, name, measure, _cell(value), note])

    for rc in ref.RISK_CLASSES:
        for comp in ref.COMPONENTS:
            for scen in ref.SCENARIOS:
                note = "ALT_SB" if result["alt"][(rc, comp, scen)] else ""
                add("risk_class", "capital", result["capital"][(rc, comp, scen)], rc, comp, scen,
                    note=note)
    for (rc, comp, scen, bucket), (kb, sb, count, note) in result["buckets"].items():
        add("bucket", "K_b", kb, rc, comp, scen, bucket, note=note)
        add("bucket", "S_b", sb, rc, comp, scen, bucket, note=note)
        add("bucket", "risk_factors", int(count), rc, comp, scen, bucket, note=note)
    for name, (bucket, quality, rw, long_, short) in result["drc_obligors"].items():
        add("drc_obligor", "net_long_jtd", long_, bucket=bucket, name=name, note=quality)
        add("drc_obligor", "net_short_jtd", short, bucket=bucket, name=name, note=quality)
        add("drc_obligor", "risk_weight", rw, bucket=bucket, name=name, note=quality)
    measures = ("net_long_jtd", "net_short_jtd", "hbr", "weighted_long", "weighted_short", "charge")
    for bucket, values in result["drc_buckets"].items():
        for measure, value in zip(measures, values):
            add("drc_bucket", measure, value, bucket=bucket)
    summary = result["summary"]
    for item, value in summary.items():
        add("summary", item, value)
    # The other implementations report their totals without the SBM multiplier (Delegated
    # Regulation (EU) 2026/1221, Article 495s(1)) and the market risk multiplier (Article 495v).
    add("summary", "TOTAL_WITHOUT_MULTIPLIERS", summary["SBM"] + summary["DRC"] + summary["RRAO"])
    return rows


# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------
def _commit() -> str:
    try:
        out = subprocess.run(["git", "rev-parse", "HEAD"], cwd=REPO_ROOT, capture_output=True,
                             text=True, check=True)
    except (OSError, subprocess.CalledProcessError):
        return "unknown"
    return out.stdout.strip()


def _write_csv(path: Path, header: Sequence[str], rows: Iterable[Sequence[Any]]) -> int:
    count = 0
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(header)
        for row in rows:
            writer.writerow([_cell(v) for v in row])
            count += 1
    return count


def load_workbook(path: Path, variant: str, case_id: str | None = None) -> openpyxl.Workbook:
    """The workbook of a variant, or of a case of the synthetic suite when case_id names one."""
    wb = openpyxl.load_workbook(path, data_only=True)
    if case_id is not None:
        suite.apply_case(wb, suite.case_by_id(case_id))
    elif variant == "invalid-rows":
        cases.apply_variant(wb)
    elif variant == "crr3-coverage":
        for sheet, rows in CRR3_COVERAGE_ROWS.items():
            ws = wb[sheet]
            r = cases.first_free_row(ws)
            for offset, values in enumerate(rows):
                for c, v in enumerate(values, start=cases.FIRST_COL):
                    ws.cell(r + offset, c).value = v
    return wb


def export(out_dir: Path, workbook: Path = TEMPLATE, variant: str = "sample",
           case_id: str | None = None) -> dict[str, Any]:
    """Write the case into out_dir and return its manifest; case_id names a case of the suite."""
    wb = load_workbook(workbook, variant, case_id)
    p = ref.params_from_workbook(wb)
    inputs = ref.inputs_from_workbook(wb)
    result = ref.run(p, inputs)
    accepted, rejected = split_inputs(p, inputs)

    out_dir.mkdir(parents=True, exist_ok=True)
    files: dict[str, int] = {}
    for sheet, header in INPUT_COLUMNS.items():
        files[f"{sheet}.csv"] = _write_csv(out_dir / f"{sheet}.csv", header, accepted[sheet])
    files["params.csv"] = _write_csv(out_dir / "params.csv", PARAMS_COLUMNS, params_rows(p))
    files["results.csv"] = _write_csv(out_dir / "results.csv", RESULTS_COLUMNS, results_rows(result))
    try:
        source = workbook.resolve().relative_to(REPO_ROOT).as_posix()
    except ValueError:
        source = workbook.name
    manifest = {
        "format_version": FORMAT_VERSION,
        "commit": _commit(),
        "workbook": source,
        "variant": SUITE_VARIANT if case_id is not None else variant,
        "reporting_ccy": p.reporting_ccy,
        "exported_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "reference": "tests/frtb_reference.py",
        "files": files,
        "rejected": rejected,
    }
    if case_id is not None:
        case = suite.case_by_id(case_id)
        manifest["case"] = {"id": case.id, "purpose": case.purpose, "articles": list(case.articles),
                            "requirements": list(case.requirements), "source": case.source or "#649"}
    (out_dir / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    return manifest


def export_suite(out_dir: Path, workbook: Path = TEMPLATE) -> dict[str, Any]:
    """Write every case of the synthetic suite into a folder of out_dir named after it, with
    suite.json listing the cases; return that list."""
    cases_written = []
    for case in suite.CASES:
        manifest = export(out_dir / case.id, workbook, case_id=case.id)
        cases_written.append({**manifest["case"],
                              "rejected": sorted(i for ids in manifest["rejected"].values() for i in ids)})
    index = {"format_version": FORMAT_VERSION, "commit": _commit(), "reference": "tests/frtb_reference.py",
             "definitions": "tests/benchmark_suite.py", "cases": cases_written}
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "suite.json").write_text(json.dumps(index, indent=2) + "\n", encoding="utf-8")
    return index


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument("out_dir", type=Path, help="the folder to write the case into")
    parser.add_argument("--workbook", type=Path, default=TEMPLATE,
                        help="the workbook to read (default: the committed template)")
    which = parser.add_mutually_exclusive_group()
    which.add_argument("--variant", choices=VARIANTS, default="sample",
                       help="invalid-rows applies the acceptance variant first; crr3-coverage "
                            "adds rows for the CRR3 provisions the sample leaves untouched")
    which.add_argument("--case", choices=suite.CASE_IDS, metavar="ID",
                       help="one case of the synthetic suite of tests/benchmark_suite.py")
    which.add_argument("--suite", action="store_true",
                       help="every case of the synthetic suite, one folder per case")
    args = parser.parse_args(argv)
    if args.suite:
        index = export_suite(args.out_dir, args.workbook)
        print(f"Wrote {args.out_dir}: {len(index['cases'])} cases of the synthetic suite")
        return 0
    manifest = export(args.out_dir, args.workbook, args.variant, args.case)
    left_out = sum(len(ids) for ids in manifest["rejected"].values())
    print(f"Wrote {args.out_dir}: {sum(manifest['files'].values())} rows in "
          f"{len(manifest['files'])} files, {left_out} input rows left out")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
