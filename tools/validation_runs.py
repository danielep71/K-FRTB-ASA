# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Run the benchmark cases through every available source and give a status per case (#658).

    python tools/validation_runs.py SUITE OUT [--env ENV.json] [--reuse]
        [--cases ID ...] [--sources ID ...] [--explained FILE] [--report NAME]

SUITE is a folder of cases written by ``tools/export_benchmark_case.py``
(``--suite`` for the synthetic suite of #649), one subfolder per case. Each
source runs on each case into ``OUT/CASE/SOURCE/`` (``results.csv``,
``run.json`` and ``run.log``); ``--reuse`` skips the runs and reads what is
already there. The sources are the analytical calculations of ``tests/``
(``analytical``), which need nothing outside the repository, and the three
external implementations through their adapters, each only when ENV names
its isolated environment:

    {"impl-a": {"python": "MIT_ENV/bin/python", "implementation": "MIT_CHECKOUT"},
     "impl-b": {"python": "BENCH_ENV/bin/python"},
     "impl-c": {"python": "AGPL_ENV/bin/python", "cwd": "AGPL_DIR", "implementation": "FRTB"}}

``impl-b`` and ``impl-c`` also run with ``--diagnostic`` as
``impl-b-diagnostic`` and ``impl-c-diagnostic``. A source without an
environment, or whose run fails, is NOT RUN; nothing here installs one.

Each case, source and level of ``results.csv`` gets one of the statuses of
``docs/benchmark.md``:

    PASS                  every value compared is within the tolerance and nothing is missing
    FAIL                  a value is outside the tolerance and no reviewed record explains it
    EXPLAINED DIFFERENCE  every value outside the tolerance is explained by a reviewed record
    NOT COVERED           a value of mine is missing, the source gives a value I do not, left
                          rows out, ignored a setting, or gave nothing to compare at the level
    NOT RUN               the source was not run
    INCOMPLETE INPUT      the workbook or the source rejected rows

The tolerance is that of ``tools/compare_benchmark.py``. A difference is
explained only by an entry of the classification file (``--explained``,
default ``docs/validation-explained.json``) that names the source, the case,
the rows, the cause, the article and the record; nothing is classified
automatically. The run writes ``NAME.json`` and ``NAME.md`` (default
``OUT/validation-report``) with the commit of the workbook and the version or
commit of each source.
"""

from __future__ import annotations

import argparse
import csv
import fnmatch
import hashlib
import json
import os
import subprocess
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))

import compare_benchmark as cb  # noqa: E402

REPO_ROOT = Path(__file__).resolve().parents[1]
TOOLS = REPO_ROOT / "tools"
DEFAULT_EXPLAINED = REPO_ROOT / "docs" / "validation-explained.json"
COVERAGE = REPO_ROOT / "docs" / "validation-coverage.json"

PASS = "PASS"
FAIL = "FAIL"
EXPLAINED = "EXPLAINED DIFFERENCE"
NOT_COVERED = "NOT COVERED"
NOT_RUN = "NOT RUN"
INCOMPLETE = "INCOMPLETE INPUT"
# Worst first: the status of a case or level is the worst of its parts; an unexplained
# difference shows even when the input is incomplete
STATUSES = (NOT_RUN, FAIL, INCOMPLETE, NOT_COVERED, EXPLAINED, PASS)

SOURCES = ("analytical", "impl-a", "impl-b", "impl-b-diagnostic", "impl-c", "impl-c-diagnostic")
ANALYTICAL_MODULES = ("delta", "vega", "curvature", "drc", "drc_sec", "rrao", "total")
KEY_FIELDS = cb.KEY_COLUMNS[1:]


def worst(statuses: Iterable[str]) -> str:
    """The worst of the statuses, PASS when there are none."""
    found = set(statuses)
    return next((status for status in STATUSES if status in found), PASS)


# ---------------------------------------------------------------------------
# Classification of explained differences
# ---------------------------------------------------------------------------
@dataclass(frozen=True)
class Explanation:
    """One reviewed entry: the rows of a source and cases whose difference a record explains."""

    sources: tuple[str, ...]
    cases: tuple[str, ...]
    level: str
    match: tuple[tuple[str, str], ...]
    cause: str
    article: str
    record: str

    def covers(self, source: str, case: str, key: cb.Key) -> bool:
        if not any(fnmatch.fnmatchcase(source, pattern) for pattern in self.sources):
            return False
        if not any(fnmatch.fnmatchcase(case, pattern) for pattern in self.cases):
            return False
        if not fnmatch.fnmatchcase(key[0], self.level):
            return False
        fields = dict(zip(KEY_FIELDS, key[1:], strict=True))
        return all(fnmatch.fnmatchcase(fields[name], pattern) for name, pattern in self.match)


def _as_tuple(value: object, name: str, place: str) -> tuple[str, ...]:
    items = [value] if isinstance(value, str) else value
    if not isinstance(items, list) or not items or not all(isinstance(item, str) and item for item in items):
        raise ValueError(f"{place}: {name} must be a non-empty text or list of texts")
    return tuple(items)


def load_explanations(path: Path, records: Iterable[str] | None = None) -> list[Explanation]:
    """Read the classification file; every entry needs a cause, an article and a known record."""
    data = json.loads(path.read_text(encoding="utf-8"))
    known = set(records) if records is not None else None
    out = []
    for number, entry in enumerate(data.get("explained", []), 1):
        place = f"{path.name}, entry {number}"
        unknown = set(entry) - {"source", "case", "level", "match", "cause", "article", "record"}
        if unknown:
            raise ValueError(f"{place}: unknown fields {sorted(unknown)}")
        for name in ("cause", "article", "record"):
            if not isinstance(entry.get(name), str) or not entry[name].strip():
                raise ValueError(f"{place}: {name} is required")
        if known is not None and entry["record"] not in known:
            raise ValueError(f"{place}: record {entry['record']} is not a record of the coverage matrix")
        sources = _as_tuple(entry.get("source"), "source", place)
        bad = [s for s in sources if not any(fnmatch.fnmatchcase(name, s) for name in SOURCES)]
        if bad or any(fnmatch.fnmatchcase("analytical", s) and s != "analytical" for s in sources):
            raise ValueError(f"{place}: source {bad or sources} is not one of {SOURCES}")
        match = entry.get("match", {})
        if not isinstance(match, dict) or set(match) - set(KEY_FIELDS):
            raise ValueError(f"{place}: match takes only {KEY_FIELDS}")
        out.append(Explanation(sources, _as_tuple(entry.get("case"), "case", place),
                               str(entry.get("level", "*")),
                               tuple(sorted((k, str(v)) for k, v in match.items())),
                               entry["cause"].strip(), entry["article"].strip(), entry["record"].strip()))
    return out


def coverage_records() -> list[str]:
    return list(json.loads(COVERAGE.read_text(encoding="utf-8"))["records"])


# ---------------------------------------------------------------------------
# Statuses
# ---------------------------------------------------------------------------
@dataclass
class LevelResult:
    level: str
    status: str
    compared: int = 0
    matched: int = 0
    failed: list[dict[str, str]] = field(default_factory=list)
    explained: list[dict[str, str]] = field(default_factory=list)
    missing: list[str] = field(default_factory=list)
    only_theirs: list[str] = field(default_factory=list)
    absent_zero: int = 0
    reasons: list[str] = field(default_factory=list)


@dataclass
class CaseResult:
    case: str
    source: str
    status: str
    levels: list[LevelResult] = field(default_factory=list)
    reasons: list[str] = field(default_factory=list)
    version: str = ""


def _is_zero(value: str) -> bool:
    try:
        return float(value) == 0.0
    except ValueError:
        return False


def _label(key: cb.Key) -> str:
    return " ".join(part for part in key[1:] if part)


def _count(number: int, noun: str) -> str:
    return f"{number} {noun}" + ("" if number == 1 else "s")


def _gaps(run: Mapping[str, Any]) -> list[str]:
    """What the adapter reports it could not carry or apply: never a pass."""
    reasons = []
    if run.get("not_carried"):
        reasons.append(f"{_count(len(run['not_carried']), 'row')} not carried by the source")
    if run.get("unsupported_settings"):
        reasons.append("settings the source does not apply: " + "; ".join(map(str, run["unsupported_settings"])))
    return reasons


def _rejections(manifest: Mapping[str, Any], run: Mapping[str, Any]) -> list[str]:
    reasons = []
    rejected = sum(len(rows) for rows in manifest.get("rejected", {}).values())
    if rejected:
        reasons.append(f"the workbook rejected {_count(rejected, 'row')}")
    for name in ("validation", "checks"):
        if run.get(name):
            reasons.append(f"the source reported {len(run[name])} {name} messages")
    return reasons


def _difference(source: str, case: str, key: cb.Key, mine: str, theirs: str,
                explanations: Sequence[Explanation], result: LevelResult) -> None:
    """File a difference as failed or, when a reviewed entry covers it, explained."""
    row = {"row": _label(key), "mine": mine, "theirs": theirs}
    found = next((e for e in explanations if e.covers(source, case, key)), None)
    if found is None:
        result.failed.append(row)
    else:
        result.explained.append({**row, "cause": found.cause, "article": found.article, "record": found.record})


def compare_level(level: str, source: str, case: str, mine: Mapping[cb.Key, tuple[str, str]],
                  theirs: Mapping[cb.Key, tuple[str, str]], explanations: Sequence[Explanation]) -> LevelResult:
    """Compare one level: matched, failed, explained, missing and absent zero rows."""
    result = LevelResult(level, PASS)
    for key in sorted(k for k in mine if k[0] == level):
        value = mine[key][0]
        if key not in theirs:
            if _is_zero(value):
                result.absent_zero += 1
            else:
                result.missing.append(_label(key))
            continue
        result.compared += 1
        if cb.values_match(value, theirs[key][0]):
            result.matched += 1
        else:
            _difference(source, case, key, value, theirs[key][0], explanations, result)
    # A value only the source gives (a bucket it labels otherwise, a charge I do not find) is never
    # a pass; the charge of its risk class or total shows whether it matters
    result.only_theirs = [_label(key) for key in sorted(k for k in theirs if k[0] == level and k not in mine)
                          if _numeric(theirs[key][0]) and not _is_zero(theirs[key][0])]
    return result


def classify_case(case: str, source: str, mine: Mapping[cb.Key, tuple[str, str]],
                  theirs: Mapping[cb.Key, tuple[str, str]] | None, run: Mapping[str, Any],
                  manifest: Mapping[str, Any], explanations: Sequence[Explanation],
                  not_run: str = "") -> CaseResult:
    """The status of one case and source, level by level, from the two results files."""
    # a level of the benchmark that only the source gives is compared too; the source's own levels
    # outside the format (such as the detail of the analytical calculations) are not
    found = {key[0] for key in mine} | {key[0] for key in theirs or {} if key[0] in cb.LEVELS}
    levels = sorted(found, key=lambda name: (cb.LEVELS + (name,)).index(name))
    if theirs is None:
        reason = not_run or "no results"
        return CaseResult(case, source, NOT_RUN, [LevelResult(level, NOT_RUN) for level in levels], [reason])
    rejections, gaps = _rejections(manifest, run), _gaps(run)
    out = CaseResult(case, source, PASS, reasons=rejections + gaps)
    for level in levels:
        result = compare_level(level, source, case, mine, theirs, explanations)
        if not (result.compared or result.missing or result.only_theirs):
            continue  # every value of mine is zero and the source gives none: nothing at this level
        statuses = [INCOMPLETE] if rejections else []
        if result.failed:
            statuses.append(FAIL)
        if result.missing:
            statuses.append(NOT_COVERED)
            result.reasons.append(f"{_count(len(result.missing), 'value')} of mine missing")
        if result.only_theirs:
            statuses.append(NOT_COVERED)
            result.reasons.append(f"{_count(len(result.only_theirs), 'value')} only the source gives")
        if result.compared == 0:
            statuses.append(NOT_COVERED)
            result.reasons.append("nothing to compare")
        if gaps:
            statuses.append(NOT_COVERED)
        if result.explained:
            statuses.append(EXPLAINED)
        result.status = worst(statuses)
        out.levels.append(result)
    if not out.levels:
        out.reasons.append("nothing to compare")
    out.status = worst(level.status for level in out.levels) if out.levels else NOT_COVERED
    return out


def _numeric(value: str) -> bool:
    try:
        float(value)
    except ValueError:
        return False
    return True


# ---------------------------------------------------------------------------
# Running the sources
# ---------------------------------------------------------------------------
def _command(source: str, case_dir: Path, out_dir: Path, env: Mapping[str, Any]) -> tuple[list[str], Path | None]:
    base = source.removesuffix("-diagnostic")
    config = env.get(base)
    if not isinstance(config, dict) or not config.get("python"):
        raise LookupError(f"no environment for {base}")
    python = str(config["python"])
    if os.sep in python or "/" in python:
        # a path, not a name looked up on PATH: absolute, as the adapter of C runs in its own folder;
        # not resolved, so that the Python of a virtual environment stays that of the environment
        python = os.path.abspath(python)
    # absolute paths, as the adapter of C runs in its own folder
    case_dir, out_dir = case_dir.resolve(), out_dir.resolve()
    diagnostic = ["--diagnostic"] if source.endswith("-diagnostic") else []
    if base == "impl-a":
        return [python, str(TOOLS / "benchmark_python_mit.py"), str(case_dir), str(config["implementation"]),
                str(out_dir), "--regime", "crr"], None
    if base == "impl-b":
        return [python, str(TOOLS / "benchmark_rust_gpl.py"), str(case_dir), str(out_dir), "--regime", "crr",
                *diagnostic], None
    if base == "impl-c":
        return [python, "-s", "-E", str(TOOLS / "benchmark_python_agpl.py"), str(case_dir),
                str(config.get("implementation", "FRTB")), str(out_dir), *diagnostic], Path(config["cwd"])
    raise LookupError(f"unknown source {source}")


def run_analytical(case_dir: Path, out_dir: Path) -> None:
    """Run every analytical calculation on the case and merge their rows into one results file."""
    out_dir.mkdir(parents=True, exist_ok=True)
    rows: dict[cb.Key, tuple[str, str]] = {}
    log = []
    for module in ANALYTICAL_MODULES:
        part = out_dir / f"{module}.csv"
        done = subprocess.run([sys.executable, str(REPO_ROOT / "tests" / f"analytical_{module}.py"),
                               str(case_dir), str(part)], capture_output=True, text=True, check=False)
        log.append(f"== {module} (exit {done.returncode})\n{done.stdout}{done.stderr}")
        if done.returncode != 0:
            (out_dir / "run.log").write_text("".join(log), encoding="utf-8")
            raise RuntimeError(f"analytical_{module} failed (exit {done.returncode})")
        for key, pair in cb.read_results(part).items():
            if key in rows and not cb.values_match(rows[key][0], pair[0]):
                raise RuntimeError(f"analytical modules disagree on {_label(key)}")
            rows.setdefault(key, pair)
        part.unlink()
    with (out_dir / "results.csv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow([*cb.KEY_COLUMNS, "value", "note"])
        for key, (text, note) in rows.items():
            writer.writerow([*key, text, note])
    run = {"modules": [f"tests/analytical_{m}.py" for m in ANALYTICAL_MODULES], "commit": git_commit(),
           "modules_sha256": analytical_digest()}
    (out_dir / "run.json").write_text(json.dumps(run, indent=1), encoding="utf-8")
    (out_dir / "run.log").write_text("".join(log), encoding="utf-8")


def run_source(source: str, case_dir: Path, out_dir: Path, env: Mapping[str, Any]) -> str:
    """Run one source on one case; return why it was not run, or an empty text."""
    if source == "analytical":
        try:
            run_analytical(case_dir, out_dir)
        except RuntimeError as error:
            (out_dir / "results.csv").unlink(missing_ok=True)  # no stale results for --reuse
            return str(error)
        return ""
    try:
        command, cwd = _command(source, case_dir, out_dir, env)
    except LookupError as error:
        return str(error)
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        done = subprocess.run(command, cwd=cwd, capture_output=True, text=True, check=False)
    except OSError as error:  # the Python or the folder of the environment is missing
        (out_dir / "results.csv").unlink(missing_ok=True)
        return f"the adapter could not start: {error}"
    (out_dir / "run.log").write_text(done.stdout + done.stderr, encoding="utf-8")
    if done.returncode != 0:
        (out_dir / "results.csv").unlink(missing_ok=True)
        return f"the adapter failed (exit {done.returncode}); see run.log"
    return ""


def analytical_digest() -> str:
    """SHA-256 of the analytical modules, in order: their version whatever the commit."""
    digest = hashlib.sha256()
    for module in ANALYTICAL_MODULES:
        digest.update((REPO_ROOT / "tests" / f"analytical_{module}.py").read_bytes())
    return digest.hexdigest()


def git_commit() -> str:
    done = subprocess.run(["git", "-C", str(REPO_ROOT), "rev-parse", "HEAD"], capture_output=True, text=True,
                          check=False)
    return done.stdout.strip()


def source_version(source: str, run: Mapping[str, Any]) -> str:
    if source == "analytical":
        return f"tests/analytical_*.py, SHA-256 {run.get('modules_sha256', '')[:16]}"
    if run.get("implementation_commit"):
        return f"commit {run['implementation_commit']}"
    packages = run.get("packages", {})
    if isinstance(packages, dict) and packages.get("ultibi"):
        return f"version {packages['ultibi']}"
    return ""


# ---------------------------------------------------------------------------
# The run and its report
# ---------------------------------------------------------------------------
def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}


def evaluate(suite: Path, out: Path, cases: Sequence[str], sources: Sequence[str], env: Mapping[str, Any],
             explanations: Sequence[Explanation], reuse: bool) -> list[CaseResult]:
    results = []
    for case in cases:
        case_dir = suite / case
        manifest = _read_json(case_dir / "manifest.json")
        mine = cb.read_results(case_dir / "results.csv")
        for source in sources:
            target = out / case / source
            reason = "" if reuse else run_source(source, case_dir, target, env)
            theirs_path = target / "results.csv"
            theirs = cb.read_results(theirs_path) if not reason and theirs_path.exists() else None
            if theirs is None and not reason:
                reason = "no results; see run.log" if (target / "run.log").exists() else "no results"
            run = _read_json(target / "run.json")
            result = classify_case(case, source, mine, theirs, run, manifest, explanations, reason)
            result.version = source_version(source, run) if theirs is not None else ""
            results.append(result)
    return results


def report_json(results: Sequence[CaseResult], suite: Path, workbook: str) -> dict[str, Any]:
    versions: dict[str, str] = {}
    for result in results:
        if result.version:
            versions.setdefault(result.source, result.version)
    return {
        "format_version": 1,
        "workbook_commit": workbook,
        "suite": suite.name,
        "tolerance": {"absolute": cb.ABSOLUTE_TOLERANCE, "relative": cb.RELATIVE_TOLERANCE},
        "sources": {source: versions.get(source, "not run") for source in dict.fromkeys(r.source for r in results)},
        "totals": {source: {status: sum(1 for r in results if r.source == source and r.status == status)
                            for status in STATUSES}
                   for source in dict.fromkeys(r.source for r in results)},
        "level_totals": {source: {status: sum(1 for r in results if r.source == source
                                              for level in r.levels if level.status == status)
                                  for status in STATUSES}
                         for source in dict.fromkeys(r.source for r in results)},
        "cases": [
            {"case": r.case, "source": r.source, "status": r.status, "reasons": r.reasons,
             "levels": [{"level": lv.level, "status": lv.status, "compared": lv.compared, "matched": lv.matched,
                         "missing": lv.missing, "only_theirs": lv.only_theirs, "absent_zero": lv.absent_zero, "failed": lv.failed,
                         "explained": lv.explained, "reasons": lv.reasons} for lv in r.levels]}
            for r in results],
    }


def _listed(names: Sequence[str], shown: int = 6) -> str:
    """The first names of a list and how many more; the JSON report has them all."""
    text = ", ".join(names[:shown])
    return f"{text} and {len(names) - shown} more" if len(names) > shown else text


def report_markdown(data: Mapping[str, Any]) -> str:
    sources = list(data["sources"])
    lines = ["# Validation run", "",
             f"Workbook commit `{data['workbook_commit']}`; suite `{data['suite']}`; tolerance "
             f"max({data['tolerance']['absolute']}, {data['tolerance']['relative']:g} relative).", "",
             "Cases by status; the status of a case is the worst of its levels.", "",
             "| Source | Version | " + " | ".join(STATUSES) + " |",
             "| --- | --- | " + " | ".join("---:" for _ in STATUSES) + " |"]
    for source in sources:
        counts = data["totals"][source]
        lines.append(f"| {source} | {data['sources'][source]} | "
                     + " | ".join(str(counts[status]) for status in STATUSES) + " |")
    lines += ["", "Levels by status, over every case.", "",
              "| Source | " + " | ".join(STATUSES) + " |", "| --- | " + " | ".join("---:" for _ in STATUSES) + " |"]
    for source in sources:
        counts = data["level_totals"][source]
        lines.append(f"| {source} | " + " | ".join(str(counts[status]) for status in STATUSES) + " |")
    levels = [lv for lv in cb.LEVELS if any(lv == x["level"] for i in data["cases"] for x in i["levels"])]
    for source in sources:
        lines += ["", f"## {source}", "", "| Case | Status | " + " | ".join(levels) + " |",
                  "| --- | --- | " + " | ".join("---" for _ in levels) + " |"]
        for item in (i for i in data["cases"] if i["source"] == source):
            found = {x["level"]: x["status"] for x in item["levels"]}
            lines.append(f"| `{item['case']}` | {item['status']} | "
                         + " | ".join(found.get(level, "") for level in levels) + " |")
    details = [item for item in data["cases"] if item["status"] != PASS]
    if details:
        lines += ["", "## Details", ""]
    for item in details:
        lines.append(f"### `{item['case']}`, {item['source']}: {item['status']}")
        lines.append("")
        for reason in item["reasons"]:
            lines.append(f"- {reason}")
        for level in item["levels"]:
            if level["status"] in (PASS, NOT_RUN):
                continue
            lines.append(f"- {level['level']}: {level['status']}, {level['matched']} of {level['compared']} "
                         f"matched" + "".join(f"; {r}" for r in level["reasons"]))
            for row in level["failed"]:
                lines.append(f"  - FAIL {row['row']}: mine {row['mine'] or 'none'}, theirs {row['theirs']}")
            causes: dict[tuple[str, str, str], list[str]] = {}
            for row in level["explained"]:
                causes.setdefault((row["cause"], row["article"], row["record"]), []).append(row["row"])
            for (cause, article, record), names in causes.items():
                lines.append(f"  - EXPLAINED {_listed(names)}: {cause} ({article}; record {record})")
            if level["missing"]:
                lines.append(f"  - MISSING {_listed(level['missing'])}")
            if level["only_theirs"]:
                lines.append(f"  - ONLY THEIRS {_listed(level['only_theirs'])}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument("suite", type=Path, help="folder of exported cases")
    parser.add_argument("out", type=Path, help="folder for the runs and the report")
    parser.add_argument("--env", type=Path, help="JSON naming the environment of each external source")
    parser.add_argument("--reuse", action="store_true", help="read the results already in OUT, run nothing")
    parser.add_argument("--cases", nargs="*", help="case IDs (default: every case of SUITE)")
    parser.add_argument("--sources", nargs="*", choices=SOURCES, help="sources (default: all)")
    parser.add_argument("--explained", type=Path, default=DEFAULT_EXPLAINED, help="classification file")
    parser.add_argument("--report", type=Path, help="report path without extension")
    args = parser.parse_args(argv)
    cases = args.cases or sorted(p.name for p in args.suite.iterdir() if (p / "results.csv").exists())
    env = _read_json(args.env) if args.env else {}
    explanations = load_explanations(args.explained, coverage_records())
    results = evaluate(args.suite, args.out, cases, args.sources or SOURCES, env, explanations, args.reuse)
    manifests = {_read_json(args.suite / case / "manifest.json").get("commit", "") for case in cases}
    data = report_json(results, args.suite, ", ".join(sorted(m for m in manifests if m)) or "unknown")
    base = args.report or args.out / "validation-report"
    base.parent.mkdir(parents=True, exist_ok=True)
    Path(f"{base}.json").write_text(json.dumps(data, separators=(",", ":")) + "\n", encoding="utf-8")
    Path(f"{base}.md").write_text(report_markdown(data), encoding="utf-8")
    print(f"Wrote {base}.json and {base}.md")
    for source, counts in data["totals"].items():
        print(f"{source}: " + ", ".join(f"{status} {n}" for status, n in counts.items() if n))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
