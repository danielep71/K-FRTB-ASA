# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The synthetic benchmark portfolio suite of tests/benchmark_suite.py (#649).

Every requirement of the validation coverage matrix (#645) must have a case,
the gaps the CRR3 benchmark left (#488) and the currency map cases (#640)
among them. Every case must export as a neutral benchmark case whose manifest
names its purpose, whose inputs alone give its results again, and whose rows
left out are the ones it means to reject; and the VBA engine, run in
LibreOffice, must reconcile with the reference on it.
"""

from __future__ import annotations

import csv
import functools
import json
import sys
from pathlib import Path
from typing import Any

import openpyxl
import pytest

import benchmark_suite as suite
import frtb_reference as ref
import lo_runner
from test_vba_engine import reconcile

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tools"))

import export_benchmark_case as export  # noqa: E402

COVERAGE = json.loads((REPO_ROOT / "docs" / "validation-coverage.json").read_text(encoding="utf-8"))
REQUIREMENTS = set(COVERAGE["rows"]) | {row["id"] for row in COVERAGE["extra"]}


def covered() -> dict[str, list[str]]:
    by_requirement: dict[str, list[str]] = {}
    for case in suite.CASES:
        for requirement in case.requirements:
            by_requirement.setdefault(requirement, []).append(case.id)
    return by_requirement


def test_every_requirement_of_the_coverage_matrix_has_a_case() -> None:
    assert sorted(REQUIREMENTS - set(covered())) == []


def test_every_case_names_requirements_of_the_matrix() -> None:
    unknown = {case.id: sorted(set(case.requirements) - REQUIREMENTS) for case in suite.CASES}
    assert {k: v for k, v in unknown.items() if v} == {}


def test_the_gaps_of_the_crr3_benchmark_have_cases() -> None:
    assert set(COVERAGE["gaps"]) <= set(covered())


def test_the_currency_map_cases_of_640_are_in_the_suite() -> None:
    from_640 = {case.id: case for case in suite.CASES if case.source == "#640"}
    rows = [row for case in from_640.values() for sheet in case.rows.values() for row in sheet]
    buckets = {(row[1], str(row[2])) for row in rows}
    assert {("GIRR", "CNH"), ("FX", "CNH"), ("COM", "7"), ("FX", "XAU"), ("GIRR", "XPT"),
            ("FX", "QQQ")} <= buckets
    rejected = {i for case in from_640.values() for i in case.rejected}
    assert {"M22", "M23", "M24"} <= rejected


def test_cases_are_named_with_their_purpose_and_articles() -> None:
    assert len(set(suite.CASE_IDS)) == len(suite.CASES)
    for case in suite.CASES:
        assert case.purpose and case.articles and case.requirements, case.id
        ids = [row[0] for rows in case.rows.values() for row in rows]
        assert len(ids) == len(set(ids)), case.id
        assert set(case.rows) <= set(suite.INPUT_SHEETS), case.id
        assert set(case.rejected) <= set(ids), case.id


def read_csv(path: Path) -> list[list[str]]:
    with path.open(newline="", encoding="utf-8") as handle:
        return list(csv.reader(handle))[1:]


def as_input(value: str) -> float | str | None:
    if value == "":
        return None
    try:
        return float(value)
    except ValueError:
        return value


@pytest.fixture(scope="module")
def exported(tmp_path_factory: pytest.TempPathFactory) -> tuple[Path, dict[str, Any]]:
    out = tmp_path_factory.mktemp("suite")
    index = export.export_suite(out)
    return out, index


@pytest.mark.parametrize("case", suite.CASES, ids=suite.CASE_IDS)
def test_each_case_exports_with_its_purpose(exported: tuple[Path, dict[str, Any]], case: suite.Case) -> None:
    out, index = exported
    manifest = json.loads((out / case.id / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["variant"] == export.SUITE_VARIANT
    assert manifest["case"] == {"id": case.id, "purpose": case.purpose, "articles": list(case.articles),
                                "requirements": list(case.requirements), "source": case.source or "#649"}
    left_out = sorted(i for ids in manifest["rejected"].values() for i in ids)
    assert left_out == sorted(case.rejected)
    assert [c["id"] for c in index["cases"]] == list(suite.CASE_IDS)


@pytest.mark.parametrize("case", suite.CASES, ids=suite.CASE_IDS)
def test_each_case_gives_its_results_again_from_its_inputs_alone(exported: tuple[Path, dict[str, Any]],
                                                                  case: suite.Case) -> None:
    out, _ = exported
    wb = export.load_workbook(export.TEMPLATE, "sample", case.id)
    p = ref.params_from_workbook(wb)
    result = ref.run(p, ref.inputs_from_workbook(wb))
    inputs = {sheet: [[as_input(v) for v in row] for row in read_csv(out / case.id / f"{sheet}.csv")]
              for sheet in export.INPUT_COLUMNS}
    again = ref.run(p, inputs)
    for key, value in result["summary"].items():
        if isinstance(value, str):
            assert again["summary"][key] == value, key
        else:
            assert again["summary"][key] == pytest.approx(value, rel=1e-12, abs=1e-9), key
    assert result["completeness"]["RESULT_STATUS"] == ("INCOMPLETE" if case.rejected else "COMPLETE")
    results = {(r[0], r[1], r[2], r[3], r[4], r[5], r[6]) for r in read_csv(out / case.id / "results.csv")}
    assert ("summary", "", "", "", "", "", "TOTAL") in results


@functools.cache
def run_case(case_id: str) -> dict[str, Any]:
    wb = export.load_workbook(export.TEMPLATE, "sample", case_id)
    p = ref.params_from_workbook(wb)
    return ref.run(p, ref.inputs_from_workbook(wb))


def test_the_aggregation_cases_reach_their_provision() -> None:
    # Article 325h(4) and interpretation 5 (#138): three equal scenario totals; the run reports LOW
    single = run_case("AGG-SINGLE-FACTOR")["summary"]
    assert single["SBM_LOW"] == single["SBM_MEDIUM"] == single["SBM_HIGH"] > 0
    assert single["SBM_SCENARIO"] == "LOW"
    # Article 325f(8): the alternative S_b
    assert any(run_case("AGG-ALTERNATIVE-SB")["alt"].values())
    assert run_case("AGG-LOW-SCENARIO")["summary"]["SBM_SCENARIO"] == "LOW"
    assert run_case("AGG-HIGH-SCENARIO")["summary"]["SBM_SCENARIO"] == "HIGH"
    empty = run_case("AGG-EMPTY-CLASSES")
    assert all(value == 0 for value in empty["capital"].values())
    assert empty["summary"]["TOTAL"] == empty["summary"]["DRC"] + empty["summary"]["RRAO"] > 0
    netting = run_case("AGG-NETTING-TO-ZERO")
    assert all(netting["capital"][("GIRR", "DELTA", s)] == 0 for s in ref.SCENARIOS)
    transitional = run_case("AGG-TRANSITIONAL")["summary"]
    assert transitional["TOTAL"] == pytest.approx(1.2 * transitional["TOTAL_BEFORE_MULTIPLIER"])
    assert transitional["SBM_AFTER_MULTIPLIER"] < transitional["SBM"]
    assert transitional["DRC_SEC_NCTP"] > 0 and transitional["DRC_SEC_CTP"] > 0


def test_the_currency_cases_reach_their_provision() -> None:
    yuan = run_case("CCY-OFFSHORE-YUAN")["buckets"]
    assert yuan[("GIRR", "DELTA", "MEDIUM", "CNY")][2] == 2  # two curves stay two risk factors
    assert yuan[("FX", "DELTA", "MEDIUM", "CNY")][2] == 1  # CNH and CNY net into one
    assert not any("CNH" in key for key in yuan)
    metals = run_case("CCY-METAL-COMMODITY")["buckets"]
    assert metals[("COM", "DELTA", "MEDIUM", "7")][2] == 3  # gold at two tenors and silver


def test_the_parameter_cases_reach_their_provision() -> None:
    # Article 325q(5): the divisor applies to the option that does not reference the reporting
    # currency; a single factor's K_b is its positive CVR, the down one here
    divided = run_case("CURV-FX-DIVISOR")["buckets"]
    assert divided[("FX", "CURVATURE", "MEDIUM", "GBP")][0] == pytest.approx(20_000 / 1.5)
    assert divided[("FX", "CURVATURE", "MEDIUM", "USD")][0] == pytest.approx(25_000)
    # Delegated Regulation (EU) 2026/1221, Article 495q(a): the six-month cash equity is kept
    equity = run_case("DRC-EQUITY-MATURITY")["drc_obligors"]
    assert set(equity) == {"STOCK_E1", "STOCK_E2", "STOCK_E3"}
    assert equity["STOCK_E3"][3] == pytest.approx(400_000)


# --------------------------------------------------------------------------
# The VBA engine on every case (LibreOffice)
# --------------------------------------------------------------------------
@pytest.fixture(scope="module")
def engine_runs(lo_default_path: Path,
                tmp_path_factory: pytest.TempPathFactory) -> dict[str, tuple[list[str], Path]]:
    """Run the engine on every case, several LibreOffice sessions at once, and return
    {case id: (errors, output workbook)}."""
    folder = tmp_path_factory.mktemp("suite-lo")
    jobs: list[tuple[Path, list[str], Path | None]] = []
    for case in suite.CASES:
        wb = openpyxl.load_workbook(lo_default_path)
        suite.apply_case(wb, case)
        source = folder / f"{case.id}-in.xlsx"
        wb.save(source)
        jobs.append((folder / f"{case.id}-out.xlsx", ["M_Main.RunFRTB_Silent"], source))
    errors = lo_runner.run_many(jobs)
    return {case.id: (err, job[0]) for case, err, job in zip(suite.CASES, errors, jobs)}


@pytest.mark.parametrize("case", suite.CASES, ids=suite.CASE_IDS)
def test_the_vba_engine_reconciles_on_each_case(engine_runs: dict[str, tuple[list[str], Path]],
                                                 case: suite.Case) -> None:
    errors, out = engine_runs[case.id]
    assert errors == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []  # type: ignore[no-untyped-call]
    # the engine's workbook holds the parameters of the exported case, so its results are the case's
    expected = run_case(case.id)["summary"]
    summary = {r[0]: r[1] for r in result["Out_Summary"].iter_rows(min_row=6, min_col=3, values_only=True)
               if r and r[0]}
    for key, value in expected.items():
        if isinstance(value, str):
            assert summary[key] == value, key
        else:
            assert summary[key] == pytest.approx(value, rel=1e-9, abs=1e-6), key
