# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The statuses of tools/validation_runs.py on synthetic results files (#658).

No external implementation is installed: the results of the sources are
written by hand, and a source without an environment must be NOT RUN.
"""

from __future__ import annotations

import csv
import json
import sys
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import compare_benchmark as cb  # noqa: E402
import validation_runs as vr  # noqa: E402

MINE = [
    ("risk_class", "GIRR", "DELTA", "LOW", "", "", "capital", "100.0"),
    ("risk_class", "GIRR", "DELTA", "MEDIUM", "", "", "capital", "120.0"),
    ("risk_class", "EQ", "DELTA", "LOW", "", "", "capital", "0.0"),
    ("summary", "", "", "", "", "", "SBM", "120.0"),
    ("summary", "", "", "", "", "", "SBM_SCENARIO", "MEDIUM"),
]


def rows(*items: tuple[str, ...]) -> dict[cb.Key, tuple[str, str]]:
    return {tuple(item[:7]): (item[7], "") for item in items}


def classify(theirs: dict[cb.Key, tuple[str, str]] | None, run: dict[str, Any] | None = None,
             manifest: dict[str, Any] | None = None, explanations: list[vr.Explanation] | None = None,
             not_run: str = "") -> vr.CaseResult:
    return vr.classify_case("CASE", "impl-a", rows(*MINE), theirs, run or {}, manifest or {},
                            explanations or [], not_run)


def explanation(**fields: Any) -> vr.Explanation:
    entry = {"source": "impl-a", "case": "CASE", "level": "risk_class", "cause": "Scope",
             "article": "Article 325c", "record": "650", **fields}
    match = entry.pop("match", {})
    return vr.Explanation(vr._as_tuple(entry["source"], "source", "t"), vr._as_tuple(entry["case"], "case", "t"),
                          entry["level"], tuple(sorted(match.items())), entry["cause"], entry["article"],
                          entry["record"])


def test_every_value_within_the_tolerance_is_a_pass() -> None:
    theirs = rows(*MINE[:2], ("risk_class", "EQ", "DELTA", "LOW", "", "", "capital", "0.0"),
                  ("summary", "", "", "", "", "", "SBM", "120.005"), MINE[4])
    result = classify(theirs)
    assert result.status == vr.PASS
    assert {level.level: level.status for level in result.levels} == {"risk_class": vr.PASS, "summary": vr.PASS}


def test_a_value_outside_the_tolerance_is_a_fail() -> None:
    theirs = rows(MINE[0], ("risk_class", "GIRR", "DELTA", "MEDIUM", "", "", "capital", "121.0"), *MINE[3:])
    result = classify(theirs)
    assert result.status == vr.FAIL
    assert result.levels[0].failed == [{"row": "GIRR DELTA MEDIUM capital", "mine": "120.0", "theirs": "121.0"}]


def test_the_tolerance_is_that_of_the_benchmark() -> None:
    assert (cb.ABSOLUTE_TOLERANCE, cb.RELATIVE_TOLERANCE) == (0.01, 1e-6)
    theirs = rows(*MINE[:2], ("summary", "", "", "", "", "", "SBM", "120.0100001"), MINE[4])
    assert classify(theirs).levels[1].status == vr.FAIL


def test_a_different_binding_scenario_is_a_fail() -> None:
    theirs = rows(*MINE[:4], ("summary", "", "", "", "", "", "SBM_SCENARIO", "LOW"))
    assert classify(theirs).levels[1].status == vr.FAIL


def test_a_missing_value_is_not_covered_never_a_pass() -> None:
    theirs = rows(MINE[0], *MINE[3:])
    result = classify(theirs)
    assert result.levels[0].status == vr.NOT_COVERED
    assert result.levels[0].missing == ["GIRR DELTA MEDIUM capital"]
    assert result.status == vr.NOT_COVERED


def test_a_zero_of_mine_the_source_leaves_out_is_counted_not_matched() -> None:
    theirs = rows(*MINE[:2], *MINE[3:])
    level = classify(theirs).levels[0]
    assert (level.status, level.compared, level.absent_zero) == (vr.PASS, 2, 1)


def test_a_level_the_source_does_not_give_is_not_covered() -> None:
    theirs = rows(*MINE[:3])
    result = classify(theirs)
    assert result.levels[1].status == vr.NOT_COVERED
    assert result.status == vr.NOT_COVERED


def test_a_level_with_only_zeros_of_mine_and_nothing_from_the_source_is_left_out() -> None:
    mine = rows(*MINE, ("drc_bucket", "", "", "", "CORP", "", "charge", "0.0"))
    result = vr.classify_case("CASE", "impl-a", mine, rows(*MINE), {}, {}, [])
    assert [level.level for level in result.levels] == ["risk_class", "summary"]
    assert result.status == vr.PASS


def test_a_case_with_nothing_to_compare_is_not_covered() -> None:
    mine = rows(("drc_bucket", "", "", "", "CORP", "", "charge", "0.0"))
    result = vr.classify_case("CASE", "impl-a", mine, {}, {}, {}, [])
    assert result.status == vr.NOT_COVERED
    assert result.reasons == ["nothing to compare"]


def test_a_value_only_the_source_gives_is_not_covered_never_a_pass() -> None:
    theirs = rows(*MINE, ("risk_class", "COM", "DELTA", "LOW", "", "", "capital", "5.0"))
    level = classify(theirs).levels[0]
    assert level.status == vr.NOT_COVERED
    assert level.only_theirs == ["COM DELTA LOW capital"]


def test_a_level_only_the_source_gives_is_not_covered_never_a_pass() -> None:
    theirs = rows(*MINE, ("drc_obligor", "", "", "", "CORP", "ISSUER", "net_long_jtd", "5.0"))
    result = classify(theirs)
    assert result.status == vr.NOT_COVERED
    level = {item.level: item for item in result.levels}["drc_obligor"]
    assert level.status == vr.NOT_COVERED
    assert level.only_theirs == ["CORP ISSUER net_long_jtd"]


def test_a_level_outside_the_benchmark_format_is_not_compared() -> None:
    theirs = rows(*MINE, ("rrao_category", "", "", "", "EXOTIC", "", "addon", "5.0"))
    assert classify(theirs).status == vr.PASS


def test_a_zero_only_the_source_gives_is_ignored() -> None:
    theirs = rows(*MINE, ("risk_class", "COM", "DELTA", "LOW", "", "", "capital", "0.0"))
    assert classify(theirs).status == vr.PASS


def test_rows_the_source_did_not_carry_are_not_covered_even_when_values_agree() -> None:
    result = classify(rows(*MINE), run={"not_carried": ["AG21: risk class CSR_NS (not mapped)"]})
    assert result.status == vr.NOT_COVERED
    assert "1 row not carried by the source" in result.reasons


def test_an_unsupported_treatment_is_not_covered_even_when_values_agree() -> None:
    run = {"unsupported_settings": ["FX curvature divisor on: the implementation has no divisor"]}
    result = classify(rows(*MINE), run=run)
    assert result.status == vr.NOT_COVERED
    assert all(level.status == vr.NOT_COVERED for level in result.levels)


def test_an_unsupported_treatment_does_not_hide_a_fail() -> None:
    theirs = rows(MINE[0], ("risk_class", "GIRR", "DELTA", "MEDIUM", "", "", "capital", "150.0"), *MINE[2:])
    result = classify(theirs, run={"unsupported_settings": ["a setting"]})
    assert result.status == vr.FAIL


def test_rows_the_workbook_rejected_make_the_input_incomplete() -> None:
    result = classify(rows(*MINE), manifest={"rejected": {"delta": ["A9"], "vega": []}})
    assert result.status == vr.INCOMPLETE
    assert result.reasons == ["the workbook rejected 1 row"]


@pytest.mark.parametrize("name", ["validation", "checks"])
def test_rows_the_source_rejected_make_the_input_incomplete(name: str) -> None:
    result = classify(rows(*MINE), run={name: ["delta: 3 rows written, 2 loaded"]})
    assert result.status == vr.INCOMPLETE


def test_a_source_without_results_is_not_run() -> None:
    result = classify(None, not_run="no environment for impl-a")
    assert result.status == vr.NOT_RUN
    assert result.reasons == ["no environment for impl-a"]
    assert {level.status for level in result.levels} == {vr.NOT_RUN}


def test_a_reviewed_entry_explains_the_difference_it_names() -> None:
    theirs = rows(MINE[0], ("risk_class", "GIRR", "DELTA", "MEDIUM", "", "", "capital", "121.0"), *MINE[2:])
    result = classify(theirs, explanations=[explanation(match={"risk_class": "GIRR", "scenario": "MEDIUM"})])
    level = result.levels[0]
    assert level.status == vr.EXPLAINED
    assert level.explained[0]["record"] == "650"
    assert result.status == vr.EXPLAINED


@pytest.mark.parametrize("fields", [{"source": "impl-b"}, {"case": "OTHER"}, {"level": "summary"},
                                    {"match": {"risk_class": "EQ"}}])
def test_an_entry_for_other_rows_leaves_the_difference_failed(fields: dict[str, Any]) -> None:
    theirs = rows(MINE[0], ("risk_class", "GIRR", "DELTA", "MEDIUM", "", "", "capital", "121.0"), *MINE[2:])
    assert classify(theirs, explanations=[explanation(**fields)]).status == vr.FAIL


def test_an_explanation_never_turns_a_missing_value_into_a_pass() -> None:
    theirs = rows(MINE[0], *MINE[3:])
    result = classify(theirs, explanations=[explanation(match={"risk_class": "*"})])
    assert result.levels[0].status == vr.NOT_COVERED


def test_the_worst_status_wins() -> None:
    assert vr.worst([vr.PASS, vr.EXPLAINED, vr.NOT_COVERED]) == vr.NOT_COVERED
    assert vr.worst([vr.FAIL, vr.INCOMPLETE]) == vr.FAIL
    assert vr.worst([vr.INCOMPLETE, vr.NOT_COVERED]) == vr.INCOMPLETE
    assert vr.worst([vr.FAIL, vr.NOT_RUN]) == vr.NOT_RUN
    assert vr.worst([]) == vr.PASS


def _write_explained(tmp_path: Path, entries: list[dict[str, Any]]) -> Path:
    path = tmp_path / "explained.json"
    path.write_text(json.dumps({"format_version": 1, "explained": entries}), encoding="utf-8")
    return path


@pytest.mark.parametrize("missing", ["cause", "article", "record"])
def test_an_entry_without_its_cause_article_or_record_is_refused(tmp_path: Path, missing: str) -> None:
    entry = {"source": "impl-a", "case": "CASE", "cause": "Scope", "article": "Article 325c", "record": "650"}
    del entry[missing]
    with pytest.raises(ValueError, match=f"{missing} is required"):
        vr.load_explanations(_write_explained(tmp_path, [entry]))


def test_an_entry_citing_an_unknown_record_or_source_is_refused(tmp_path: Path) -> None:
    entry = {"source": "impl-a", "case": "CASE", "cause": "Scope", "article": "Article 325c", "record": "999"}
    with pytest.raises(ValueError, match="record 999"):
        vr.load_explanations(_write_explained(tmp_path, [entry]), ["650"])
    with pytest.raises(ValueError, match="source"):
        vr.load_explanations(_write_explained(tmp_path, [{**entry, "source": "impl-z", "record": "650"}]))


def test_the_analytical_calculation_cannot_be_explained_by_a_wildcard(tmp_path: Path) -> None:
    entry = {"source": "*", "case": "CASE", "cause": "Scope", "article": "Article 325c", "record": "650"}
    with pytest.raises(ValueError, match="source"):
        vr.load_explanations(_write_explained(tmp_path, [entry]))


def test_the_classification_file_of_the_repository_is_valid() -> None:
    entries = vr.load_explanations(vr.DEFAULT_EXPLAINED, vr.coverage_records())
    assert all(entry.cause and entry.article and entry.record for entry in entries)


def _case(suite: Path, name: str, rejected: dict[str, list[str]] | None = None) -> Path:
    case = suite / name
    case.mkdir(parents=True)
    with (case / "results.csv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow([*cb.KEY_COLUMNS, "value", "note"])
        for item in MINE:
            writer.writerow([*item, ""])
    manifest = {"commit": "abc123", "rejected": rejected or {}}
    (case / "manifest.json").write_text(json.dumps(manifest), encoding="utf-8")
    return case


def test_the_run_reports_every_external_source_without_an_environment_as_not_run(tmp_path: Path) -> None:
    suite, out = tmp_path / "suite", tmp_path / "out"
    _case(suite, "CASE")
    sources = [s for s in vr.SOURCES if s != "analytical"]
    explained = _write_explained(tmp_path, [])
    code = vr.main([str(suite), str(out), "--sources", *sources, "--explained", str(explained)])
    assert code == 0
    data = json.loads((out / "validation-report.json").read_text(encoding="utf-8"))
    assert {item["status"] for item in data["cases"]} == {vr.NOT_RUN}
    assert data["workbook_commit"] == "abc123"
    assert set(data["sources"].values()) == {"not run"}
    assert "NOT RUN" in (out / "validation-report.md").read_text(encoding="utf-8")


def test_the_report_names_the_workbook_commit_and_each_source_version(tmp_path: Path) -> None:
    suite, out = tmp_path / "suite", tmp_path / "out"
    _case(suite, "CASE")
    _case(suite, "REJECT", {"rrao": ["Q1"]})
    for case in ("CASE", "REJECT"):
        target = out / case / "impl-a"
        target.mkdir(parents=True)
        (target / "results.csv").write_text((suite / case / "results.csv").read_text(encoding="utf-8"),
                                            encoding="utf-8")
        (target / "run.json").write_text(json.dumps({"implementation_commit": "4abda9a"}), encoding="utf-8")
    explained = _write_explained(tmp_path, [])
    vr.main([str(suite), str(out), "--reuse", "--sources", "impl-a", "--explained", str(explained)])
    data = json.loads((out / "validation-report.json").read_text(encoding="utf-8"))
    assert data["sources"] == {"impl-a": "commit 4abda9a"}
    assert {item["case"]: item["status"] for item in data["cases"]} == {"CASE": vr.PASS, "REJECT": vr.INCOMPLETE}
    text = (out / "validation-report.md").read_text(encoding="utf-8")
    assert "abc123" in text and "commit 4abda9a" in text


def test_an_environment_that_cannot_start_is_not_run(tmp_path: Path) -> None:
    env = {"impl-b": {"python": str(tmp_path / "missing" / "python")}}
    reason = vr.run_source("impl-b", tmp_path / "CASE", tmp_path / "out", env)
    assert reason.startswith("the adapter could not start")


def test_the_adapter_gets_absolute_paths(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.chdir(tmp_path)
    env = {"impl-c": {"python": "env/bin/python", "cwd": str(tmp_path / "elsewhere")}}
    command, cwd = vr._command("impl-c", Path("suite/CASE"), Path("out/CASE/impl-c"), env)
    assert cwd == tmp_path / "elsewhere"
    assert command[0] == str(tmp_path / "env" / "bin" / "python")
    assert vr._command("impl-c", Path("CASE"), Path("out"), {"impl-c": {"python": "python3", "cwd": "."}})[0][0] \
        == "python3"
    assert str(tmp_path / "suite" / "CASE") in command
    assert str(tmp_path / "out" / "CASE" / "impl-c") in command


def test_a_failed_analytical_run_leaves_no_results_to_reuse(tmp_path: Path,
                                                            monkeypatch: pytest.MonkeyPatch) -> None:
    out = tmp_path / "out"
    out.mkdir()
    (out / "results.csv").write_text("stale\n", encoding="utf-8")

    def fail(case_dir: Path, out_dir: Path) -> None:
        raise RuntimeError("analytical_delta.py failed")

    monkeypatch.setattr(vr, "run_analytical", fail)
    assert vr.run_source("analytical", tmp_path / "CASE", out, {}) == "analytical_delta.py failed"
    assert not (out / "results.csv").exists()
