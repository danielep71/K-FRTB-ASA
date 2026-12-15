"""The neutral benchmark case of tools/export_benchmark_case.py (#444).

The case must hold every column docs/benchmark.md describes, results equal to
the reference run, and inputs that are enough on their own: running the
reference on the exported rows gives the exported results again, so an
adapter that translates the files faithfully gets the same portfolio.
"""

from __future__ import annotations

import csv
import json
import sys
from pathlib import Path

import pytest

import acceptance_cases as cases
import frtb_reference as ref

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tools"))

import export_benchmark_case as export  # noqa: E402


def read_csv(path: Path) -> tuple[list[str], list[list[str]]]:
    with path.open(newline="", encoding="utf-8") as handle:
        rows = list(csv.reader(handle))
    return rows[0], rows[1:]


def as_input(value: str):
    """A CSV value as a workbook cell: blank as None, numbers as floats."""
    if value == "":
        return None
    try:
        return float(value)
    except ValueError:
        return value


@pytest.fixture(scope="module", params=export.VARIANTS)
def case(request, tmp_path_factory):
    out = tmp_path_factory.mktemp("case") / request.param
    manifest = export.export(out, variant=request.param)
    wb = export.load_workbook(export.TEMPLATE, request.param)
    p = ref.params_from_workbook(wb)
    return out, manifest, p, ref.run(p, ref.inputs_from_workbook(wb))


def test_every_file_has_its_columns(case):
    out, manifest, _, _ = case
    expected = {f"{sheet}.csv": columns for sheet, columns in export.INPUT_COLUMNS.items()}
    expected["params.csv"] = export.PARAMS_COLUMNS
    expected["results.csv"] = export.RESULTS_COLUMNS
    assert set(manifest["files"]) == set(expected)
    for name, columns in expected.items():
        header, rows = read_csv(out / name)
        assert header == columns, name
        assert len(rows) == manifest["files"][name], name
        assert all(len(row) == len(columns) for row in rows), name


def test_the_manifest_names_the_source(case):
    out, manifest, p, _ = case
    on_disk = json.loads((out / "manifest.json").read_text(encoding="utf-8"))
    assert on_disk == manifest
    assert manifest["format_version"] == export.FORMAT_VERSION
    assert manifest["workbook"] == "src/workbook/FRTB_Template.xlsx"
    assert manifest["reporting_ccy"] == p.reporting_ccy
    assert manifest["reference"] == "tests/frtb_reference.py"


def test_results_equal_the_reference_run(case):
    out, _, _, result = case
    _, rows = read_csv(out / "results.csv")
    values = {(r[0], r[1], r[2], r[3], r[4], r[5], r[6]): r[7] for r in rows}
    assert len(values) == len(rows), "a result is written twice"
    for (rc, comp, scen), capital in result["capital"].items():
        assert float(values[("risk_class", rc, comp, scen, "", "", "capital")]) == capital
    for (rc, comp, scen, bucket), (kb, sb, count, _) in result["buckets"].items():
        assert float(values[("bucket", rc, comp, scen, bucket, "", "K_b")]) == kb
        assert float(values[("bucket", rc, comp, scen, bucket, "", "S_b")]) == sb
        assert float(values[("bucket", rc, comp, scen, bucket, "", "risk_factors")]) == count
    for bucket, (*_, charge) in result["drc_buckets"].items():
        assert float(values[("drc_bucket", "", "", "", bucket, "", "charge")]) == charge
    for item, value in result["summary"].items():
        written = values[("summary", "", "", "", "", "", item)]
        assert (written if isinstance(value, str) else float(written)) == value


def test_the_total_without_multipliers_is_sbm_plus_drc_plus_rrao(case):
    # #488: the other implementations report their totals without the two multipliers of
    # Delegated Regulation (EU) 2026/1221 (Articles 495s(1) and 495v)
    out, _, _, result = case
    _, rows = read_csv(out / "results.csv")
    values = {r[6]: float(r[7]) for r in rows if r[0] == "summary" and r[6] != "SBM_SCENARIO"}
    summary = result["summary"]
    assert values["TOTAL_WITHOUT_MULTIPLIERS"] == summary["SBM"] + summary["DRC"] + summary["RRAO"]
    assert values["TOTAL_WITHOUT_MULTIPLIERS"] > values["TOTAL"]


def test_the_crr3_coverage_variant_adds_its_rows_and_leaves_none_out(tmp_path):
    manifest = export.export(tmp_path, variant="crr3-coverage")
    assert all(not ids for ids in manifest["rejected"].values())
    sheets = {"In_Delta": "delta", "In_Vega": "vega", "In_DRC": "drc", "In_RRAO": "rrao"}
    for sheet, rows in export.CRR3_COVERAGE_ROWS.items():
        _, written = read_csv(tmp_path / f"{sheets[sheet]}.csv")
        assert {row[0] for row in rows} <= {row[0] for row in written}, sheet


def test_the_inputs_alone_give_the_same_results(case):
    out, _, p, result = case
    inputs = {sheet: [[as_input(v) for v in row] for row in read_csv(out / f"{sheet}.csv")[1]]
              for sheet in export.INPUT_COLUMNS}
    again = ref.run(p, inputs)
    for key, value in result["summary"].items():
        assert again["summary"][key] == pytest.approx(value, rel=1e-12, abs=1e-9) \
            if not isinstance(value, str) else again["summary"][key] == value
    for key, value in result["capital"].items():
        assert again["capital"][key] == pytest.approx(value, rel=1e-12, abs=1e-9), key


def test_the_sample_leaves_no_row_out(tmp_path):
    manifest = export.export(tmp_path)
    assert all(ids == [] for ids in manifest["rejected"].values())


def test_the_variant_leaves_out_every_row_the_run_rejects(tmp_path):
    manifest = export.export(tmp_path, variant="invalid-rows")
    invalid = {sheet.removeprefix("In_").lower(): [row[0] for row in rows]
               for sheet, rows in cases.INVALID_ROWS.items()}
    rejected = manifest["rejected"]
    assert rejected["delta"] == invalid["delta"]
    assert rejected["vega"] == invalid["vega"]
    assert rejected["curvature"] == invalid["curvature"]  # Z6, a Boolean-formatted TRUE, is kept
    assert rejected["rrao"] == invalid["rrao"]
    # K4 only warns; BANK_B is entered in two buckets, so both its rows go (CRR Article 325y(3))
    drc_rows = ref.inputs_from_workbook(export.load_workbook(export.TEMPLATE, "invalid-rows"))["drc"]
    bank_b = {row[0] for row in drc_rows if ref._text(row[1]) == "BANK_B"}
    assert len(bank_b) == 2
    assert set(rejected["drc"]) == {i for i in invalid["drc"] if i != "K4"} | bank_b


def test_the_parameters_hold_every_table(case):
    out, _, p, _ = case
    _, rows = read_csv(out / "params.csv")
    tables = {row[0] for row in rows}
    assert tables == {"settings"} | {name for name in ref.Params.__annotations__
                                     if isinstance(getattr(p, name), (dict, set, list))}
    assert ["girr_rw", "1.0", "0.016"] in rows
    assert ["settings", "reporting_ccy", p.reporting_ccy] in rows
