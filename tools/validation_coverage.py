# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The validation coverage matrix: which evidence covers each requirement (#645).

docs/validation-coverage.json holds, for every requirement of the traceability
matrix (docs/traceability.json) and for the input rules that change a result,
what each independent source of evidence shows: the two external
implementations already compared (#445, #446, #488) and the sources the
validation programme of v0.6.0 plans. The three sources that share my reading
of the CRR, the VBA engine, the Python reference and the hand-calculated
tests, are read from the traceability matrix itself, so they cannot drift from
it.

This tool checks the matrix and writes it as docs/validation-coverage.md:

* every requirement of the traceability matrix has a row, and every row is a
  requirement or one of the input rules of ``extra``;
* every row gives every curated source a status and its evidence;
* a planned source is never shown as covering a requirement, and a source with
  a record is never shown as planned;
* every gap the CRR3 benchmark of #488 left open has a row that names the issue
  that closes it;
* the tests and reference functions of the input rules exist.

The check reads names and statuses; whether a record shows what a cell says
stays a review of the matrix against the records.

Usage:
    python3 tools/validation_coverage.py            # check the matrix and the document
    python3 tools/validation_coverage.py --write    # check, then write the document
"""

from __future__ import annotations

import ast
import json
import re
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
MATRIX = "docs/validation-coverage.json"
TRACEABILITY = "docs/traceability.json"
DOCUMENT = "docs/validation-coverage.md"
REFERENCE = "tests/frtb_reference.py"

COVERED = "covered"
PARTIAL = "partial"
NONE = "none"
NOT_APPLICABLE = "n/a"
PLANNED = "planned"
STATUSES = (COVERED, PARTIAL, NONE, NOT_APPLICABLE, PLANNED)
MARK = {COVERED: "✅", PARTIAL: "🟡", NONE: "❌", NOT_APPLICABLE: "➖", PLANNED: "🗓️"}
TEXT = {COVERED: "Covered", PARTIAL: "Partly covered", NONE: "Not covered", NOT_APPLICABLE: "Not applicable",
        PLANNED: "Planned"}
#: The sources read from the traceability matrix, which share my reading of the CRR
DERIVED = ("vba", "reference", "hand")
HAND_TESTS = "tests/test_reference.py"
VBA_TESTS = "tests/test_vba_engine.py"
#: The provisions the CRR3 benchmark of #488 left checked only by my reference
GAPS_488 = {
    "CSR-RHO": "The CSR non-securitization correlations as published",
    "CSR-SEC-OTHER-SECTOR": "Bucket 25 of the securitizations not in the ACTP",
    "CSR-CTP-OTHER-SECTOR": "The other-sector bucket of the ACTP",
    "DRC-SEC-NCTP-CHARGE": "The DRC of the securitizations",
    "DRC-SEC-ACTP-CHARGE": "The DRC of the securitizations",
    "COM-BUCKETS-RW": "The separate commodity buckets 3a and 3b",
    "VEGA-RW": "The vega risk weight table to the last digit",
}
INDEPENDENT = "Independent"
PARTLY_INDEPENDENT = "Partly independent"
MINE_ONLY = "My reading only"
NOT_COVERED = "Not covered"
ROW_STATUS_TEXT = {
    INDEPENDENT: "At least one independent source covers it",
    PARTLY_INDEPENDENT: "Independent sources cover part of it; the rest rests on my reading",
    MINE_ONLY: "Covered only by sources that share my reading",
    NOT_COVERED: "No source covers it",
}
ISSUE = re.compile(r"#\d+")
RECORD = re.compile(r"\{(\d+)\}")


# --------------------------------------------------------------------------
# Reading
# --------------------------------------------------------------------------
def load(root: Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """The coverage matrix and the requirements of the traceability matrix."""
    matrix = json.loads((root / MATRIX).read_text(encoding="utf-8"))
    requirements = json.loads((root / TRACEABILITY).read_text(encoding="utf-8"))["requirements"]
    return matrix, requirements


def functions(path: Path) -> set[str]:
    """Names of the module-level functions of a Python file."""
    tree = ast.parse(path.read_text(encoding="utf-8"))
    return {node.name for node in tree.body if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))}


def requirements_of(matrix: dict[str, Any], traced: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """The requirements of the traceability matrix, then the input rules of the coverage matrix."""
    return [*traced, *matrix["extra"]]


# --------------------------------------------------------------------------
# Derived and summary statuses
# --------------------------------------------------------------------------
def derived_cell(source: str, requirement: dict[str, Any]) -> tuple[str, str]:
    """The status and evidence of a source that shares my reading, from the traceability row."""
    if source == "vba":
        tests = [t for t in requirement["tests"] if t.startswith(VBA_TESTS + "::")]
        if not tests:
            return NONE, "No reconciliation test"
        text = f"{len(tests)} LibreOffice test{'s' if len(tests) > 1 else ''}"
        return COVERED, text + (", Test_Expected" if requirement.get("expected") else "")
    if source == "reference":
        names = requirement["reference"]
        return (COVERED, f"{len(names)} function{'s' if len(names) > 1 else ''}") if names else (NONE, "No function")
    tests = [t for t in requirement["tests"] if t.startswith(HAND_TESTS + "::")]
    return (COVERED, f"{len(tests)} test{'s' if len(tests) > 1 else ''}") if tests else (NONE, "No hand-calculated test")


def cells(matrix: dict[str, Any], requirement: dict[str, Any]) -> dict[str, tuple[str, str]]:
    """Every source of a requirement: its status and its evidence."""
    row = matrix["rows"][requirement["id"]]
    result = {}
    for source in matrix["sources"]:
        name = source["id"]
        result[name] = derived_cell(name, requirement) if name in DERIVED else tuple(row[name])
    return result


def row_status(matrix: dict[str, Any], requirement: dict[str, Any]) -> str:
    """Independent, partly independent, my reading only or not covered."""
    found = cells(matrix, requirement)
    independent = [found[s["id"]][0] for s in matrix["sources"] if s["independent"] and not s["planned"]]
    mine = [found[s["id"]][0] for s in matrix["sources"] if not s["independent"]]
    if COVERED in independent:
        return INDEPENDENT
    if PARTIAL in independent:
        return PARTLY_INDEPENDENT
    if COVERED in mine or PARTIAL in mine:
        return MINE_ONLY
    return NOT_COVERED


# --------------------------------------------------------------------------
# Checks
# --------------------------------------------------------------------------
def check(matrix: dict[str, Any], traced: list[dict[str, Any]], root: Path = ROOT) -> list[str]:
    """Every problem of the coverage matrix, as one line each."""
    errors: list[str] = []
    sources = {s["id"]: s for s in matrix["sources"]}
    missing = [name for name in DERIVED if name not in sources]
    errors += [f"no source {name}" for name in missing]
    curated = [name for name in sources if name not in DERIVED]
    known = [r["id"] for r in requirements_of(matrix, traced)]
    errors += [f"{name}: listed twice" for name in sorted({n for n in known if known.count(n) > 1})]
    errors += [f"{name}: no row of the coverage matrix" for name in known if name not in matrix["rows"]]
    errors += [f"{name}: not a requirement of {TRACEABILITY} or an input rule" for name in matrix["rows"]
               if name not in known]
    for name, row in matrix["rows"].items():
        errors += [f"{name}: no cell for {source}" for source in curated if source not in row]
        errors += [f"{name}: {source} is not a curated source" for source in row if source not in curated]
        for source, cell in row.items():
            if source not in curated:
                continue
            errors += _cell_errors(name, sources[source], cell, matrix["records"])
    errors += _gap_errors(matrix)
    errors += _extra_errors(matrix, root)
    return errors


def _cell_errors(name: str, source: dict[str, Any], cell: Any, records: dict[str, str]) -> list[str]:
    where = f"{name}: {source['id']}"
    if not (isinstance(cell, list) and len(cell) == 2 and all(isinstance(part, str) for part in cell)):
        return [f"{where}: a cell is [status, evidence]"]
    status, evidence = cell
    errors = []
    if status not in STATUSES:
        errors.append(f"{where}: unknown status {status!r}")
    if not evidence.strip():
        errors.append(f"{where}: no evidence or reason")
    if source["planned"] and status in (COVERED, PARTIAL):
        errors.append(f"{where}: a planned source cannot cover a requirement until its record exists")
    if not source["planned"] and status == PLANNED:
        errors.append(f"{where}: a source with a record is not planned")
    if status == PLANNED and not ISSUE.search(evidence):
        errors.append(f"{where}: a planned cell names its issue")
    errors += [f"{where}: no record {{{number}}}" for number in RECORD.findall(evidence) if number not in records]
    return errors


def _gap_errors(matrix: dict[str, Any]) -> list[str]:
    errors = [f"{name}: the gap of #488 ({text}) has no row of gaps" for name, text in GAPS_488.items()
              if name not in matrix["gaps"]]
    for name, gap in matrix["gaps"].items():
        if name not in matrix["rows"]:
            errors.append(f"{name}: a gap of a row that does not exist")
        if not str(gap.get("gap", "")).strip():
            errors.append(f"{name}: a gap says what is missing")
        closed = gap.get("closed_by") or []
        if not (all(ISSUE.fullmatch(item) for item in closed) and closed) and not str(gap.get("reason", "")).strip():
            errors.append(f"{name}: a gap names the issues that close it or the reason it stays open")
    return errors


def _extra_errors(matrix: dict[str, Any], root: Path) -> list[str]:
    errors = []
    reference = functions(root / REFERENCE)
    test_names: dict[str, set[str]] = {}
    for row in matrix["extra"]:
        name = row.get("id", "?")
        for field in ("id", "area", "requirement", "source"):
            if not str(row.get(field, "")).strip():
                errors.append(f"{name}: no {field}")
        errors += [f"{name}: no reference function {item}" for item in row.get("reference", []) if item not in reference]
        for item in row.get("tests", []):
            path, _, test = item.partition("::")
            if path not in test_names:
                file = root / path
                test_names[path] = functions(file) if file.is_file() else set()
            if test not in test_names[path]:
                errors.append(f"{name}: no test {item}")
    return errors


# --------------------------------------------------------------------------
# The document
# --------------------------------------------------------------------------
def _evidence(text: str, records: dict[str, str]) -> str:
    return RECORD.sub(lambda m: f"[#{m[1]}]({records[m[1]]})", text).replace("|", "\\|")


def _cell(status: str, evidence: str, records: dict[str, str], *, short: bool = False) -> str:
    if short:
        return f"{MARK[status]} {evidence}" if status == PLANNED else MARK[status]
    return f"{MARK[status]} {_evidence(evidence, records)}"


def render(matrix: dict[str, Any], traced: list[dict[str, Any]]) -> str:
    """The Markdown document of the matrix."""
    sources = matrix["sources"]
    records = matrix["records"]
    rows = requirements_of(matrix, traced)
    statuses = {row["id"]: row_status(matrix, row) for row in rows}
    planned = [s for s in sources if s["planned"]]
    independent = [s for s in sources if s["independent"] and not s["planned"]]
    lines = [
        "# 🧭 Validation coverage matrix",
        "",
        "<!-- Generated by tools/validation_coverage.py from docs/validation-coverage.json and",
        "     docs/traceability.json. Edit the JSON, then run python tools/validation_coverage.py --write. -->",
        "",
        "This matrix says, requirement by requirement, which evidence covers the",
        "workbook and which of that evidence is independent of my reading of the CRR",
        "(#645). Its rows are the requirements of the [traceability matrix](traceability.md)",
        "and the input rules that change a result.",
        "",
        "The VBA engine, the Python reference and my hand-calculated tests all read the",
        "CRR the way I do: their agreement proves the code, not the reading",
        "([Validation](validation.md)). Independent evidence comes from implementations",
        "written by other people ([Benchmark](benchmark.md)), from calculations written",
        "from the text without my code, from official material and from a bank's own",
        "figures.",
        "",
        "## Sources",
        "",
        "| Source | Independent of my reading | Evidence |",
        "| --- | --- | --- |",
    ]
    for source in sources:
        kind = "Yes, planned" if source["planned"] else ("Yes" if source["independent"] else "No")
        lines.append(f"| {source['name']} | {kind} | {_evidence(source['evidence'], records)} |")
    lines += [
        "",
        "The three sources that share my reading are read from the traceability",
        "matrix: a requirement is covered by the VBA engine when a LibreOffice",
        "reconciliation test names it, by the reference when it names a function of",
        "`tests/frtb_reference.py`, and by a hand-calculated test when it names one of",
        "`tests/test_reference.py`. A planned source covers nothing until its record",
        "exists: until then its cell names the issue that will run it. A planned",
        "source that the Planned column of a row leaves out has no plan for that",
        "requirement; `docs/validation-coverage.json` gives the reason.",
        "",
        "| Mark | Meaning |",
        "| --- | --- |",
        *[f"| {MARK[s]} | {TEXT[s]} |" for s in STATUSES],
        "",
        "| Status | Meaning | Requirements |",
        "| --- | --- | ---: |",
        *[f"| {name} | {text} | {sum(1 for v in statuses.values() if v == name)} |"
          for name, text in ROW_STATUS_TEXT.items()],
        "",
        "## Gaps of the CRR3 benchmark",
        "",
        "The [CRR3 benchmark](evidence/2026-12-15-benchmark-crr3.md) (#488) left these",
        "provisions checked only by my reference and my tests.",
        "",
        "| Requirement | Gap | Closed by |",
        "| --- | --- | --- |",
    ]
    for name, gap in matrix["gaps"].items():
        closed = ", ".join(gap.get("closed_by") or []) or gap.get("reason", "")
        lines.append(f"| `{name}` | {gap['gap']} | {closed} |")
    header_sources = [*[s for s in sources if not s["independent"]], *independent]
    for area in dict.fromkeys(row["area"] for row in rows):
        lines += [
            "",
            f"## {area}",
            "",
            "| Requirement | " + " | ".join(s["name"] for s in header_sources) + " | Planned | Status |",
            "| --- | " + " | ".join("---" for _ in header_sources) + " | --- | --- |",
        ]
        for row in (r for r in rows if r["area"] == area):
            found = cells(matrix, row)
            mine = [_cell(*found[s["id"]], records) for s in header_sources]
            plans = "; ".join(f"{s['name']} {_evidence(found[s['id']][1], records)}" for s in planned
                              if found[s["id"]][0] == PLANNED) or "None"
            status = statuses[row["id"]]
            lines.append(f"| `{row['id']}` {row['requirement']} | " + " | ".join(mine) + f" | {plans} | {status} |")
    lines += [
        "",
        "## How to keep it current",
        "",
        "`python tools/validation_coverage.py` fails when a requirement of the",
        "traceability matrix has no row, when a row has no status or no evidence for a",
        "source, when a planned source is shown as covering a requirement, and when a",
        "gap of the CRR3 benchmark names no issue. A new record turns its planned",
        "cells into covered, partly covered or not covered, with a link to the",
        "record; `--write` then regenerates this page.",
        "",
    ]
    return "\n".join(lines)


def main(argv: list[str]) -> int:
    write = "--write" in argv
    matrix, traced = load(ROOT)
    errors = check(matrix, traced, ROOT)
    if errors:
        print("\n".join(f"FAIL: {error}" for error in errors), file=sys.stderr)
        return 1
    text = render(matrix, traced)
    path = ROOT / DOCUMENT
    if write:
        path.write_text(text, encoding="utf-8")
    elif not path.is_file() or path.read_text(encoding="utf-8") != text:
        print(f"FAIL: {DOCUMENT} is out of date; run python tools/validation_coverage.py --write", file=sys.stderr)
        return 1
    rows = requirements_of(matrix, traced)
    print(f"PASS: validation coverage ({len(rows)} requirements, {len(matrix['sources'])} sources)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
