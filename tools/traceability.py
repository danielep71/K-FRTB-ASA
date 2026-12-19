"""The traceability matrix: requirement, source, formula, parameters, VBA, reference, tests (#473).

docs/traceability.json holds one row per regulatory requirement of the scope.
This tool checks that every row names things that exist, and writes the matrix
as docs/traceability.md:

* a VBA procedure is ``Module.Procedure`` of src/modules;
* a parameter is ``Sheet.TAG`` or ``Sheet.TAG.KEY`` of the committed template;
* a reference function is a function of tests/frtb_reference.py;
* a test is ``tests/file.py::test_name``;
* an expected value is an item of Test_Expected (tools/test_catalogue.py), with
  ``*`` for the three correlation scenarios.

It also checks the other direction: every parameter table of the template, every
key of a table read as Code | Value, and every item of Test_Expected is named by
a row. A row is ``covered``, or it names the open issue of its gap.

The check reads names; it does not prove that a procedure implements its
formula or that a test exercises its row. That stays a review of the matrix.

Usage:
    python3 tools/traceability.py            # check the matrix and docs/traceability.md
    python3 tools/traceability.py --write    # check, then write docs/traceability.md
"""

from __future__ import annotations

import ast
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
import test_catalogue as catalogue

ROOT = Path(__file__).resolve().parents[1]
MATRIX = "docs/traceability.json"
DOCUMENT = "docs/traceability.md"
TEMPLATE = "src/workbook/FRTB_Template.xlsx"
REFERENCE = "tests/frtb_reference.py"
MODULES = "src/modules"

COVERED = "covered"
NO_VALUE = "no-independent-value"
NOT_IMPLEMENTED = "not-implemented"
STATUS_TEXT = {
    COVERED: "Covered",
    NO_VALUE: "No independent value",
    NOT_IMPLEMENTED: "Not implemented",
}
TEXT_FIELDS = ("id", "area", "requirement", "source", "formula")
LIST_FIELDS = ("parameters", "vba", "reference", "tests", "expected")
FIELDS = (*TEXT_FIELDS, "mar", *LIST_FIELDS, "status", "issue", "note")
ID_PATTERN = re.compile(r"[A-Z]+(-[A-Z0-9]+)+")
PROCEDURE = re.compile(r"^(?:Public |Private |Friend )?(?:Sub|Function|Property (?:Get|Let|Set)) (\w+)", re.MULTILINE)
SCENARIOS = tuple(catalogue.SCENARIO)
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
PARAMETER_SHEETS = ("Control", "P_General", "P_GIRR", "P_CSR", "P_CSR_SEC", "P_EQ", "P_COM", "P_FX", "P_DRC", "P_RRAO")
#: Tables of the parameter sheets that the run does not read, as ``Sheet.TAG``: the identity
#: that the Cover sheet shows (#611). They hold no parameter, so no row and no contract names them.
RUN_UNREAD_TABLES = ("Control.IDENTITY",)


# --------------------------------------------------------------------------
# What exists: procedures, parameters, reference functions, tests, expected values
# --------------------------------------------------------------------------
def vba_procedures(root: Path) -> set[str]:
    """``Module.Procedure`` of every module under src/modules."""
    found: set[str] = set()
    for path in sorted((root / MODULES).glob("*.bas")):
        text = path.read_bytes().decode("ascii", errors="replace").replace("\r\n", "\n")
        found.update(f"{path.stem}.{name}" for name in PROCEDURE.findall(text))
    return found


def python_functions(path: Path) -> set[str]:
    """The functions defined at the top level of a Python file."""
    tree = ast.parse(path.read_text(encoding="utf-8"))
    return {node.name for node in tree.body if isinstance(node, ast.FunctionDef)}


def _column(reference: str) -> int:
    letters = "".join(ch for ch in reference if ch.isalpha())
    number = 0
    for ch in letters:
        number = number * 26 + ord(ch) - ord("A") + 1
    return number


def _cell_text(cell: ET.Element, strings: list[str]) -> str:
    kind = cell.get("t")
    if kind == "inlineStr":
        return "".join(node.text or "" for node in cell.iterfind(".//m:t", NS))
    value = cell.find("m:v", NS)
    if value is None or value.text is None:
        return ""
    if kind == "s":
        return strings[int(value.text)]
    if kind in ("str", "b", "e"):
        return value.text
    number = float(value.text)
    return str(int(number)) if number == int(number) else value.text


def sheet_cells(book: zipfile.ZipFile, sheets: tuple[str, ...]) -> dict[str, dict[tuple[int, int], str]]:
    """{sheet: {(row, column): text}} of a workbook, read without a spreadsheet library."""
    strings = ["".join(node.text or "" for node in item.iterfind(".//m:t", NS))
               for item in ET.fromstring(book.read("xl/sharedStrings.xml")).iterfind("m:si", NS)]
    targets = {rel.get("Id"): rel.get("Target", "") for rel in ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
    cells: dict[str, dict[tuple[int, int], str]] = {}
    for sheet in ET.fromstring(book.read("xl/workbook.xml")).iterfind("m:sheets/m:sheet", NS):
        name = sheet.get("name", "")
        if name not in sheets:
            continue
        target = targets[sheet.get(REL)].lstrip("/")
        part = target if target.startswith("xl/") else f"xl/{target}"
        values: dict[tuple[int, int], str] = {}
        for cell in ET.fromstring(book.read(part)).iterfind("m:sheetData/m:row/m:c", NS):
            reference = cell.get("r", "")
            text = _cell_text(cell, strings).strip()
            if text:
                values[(int("".join(ch for ch in reference if ch.isdigit())), _column(reference))] = text
        cells[name] = values
    return cells


def template_parameters(root: Path) -> dict[str, dict[str, Any]]:
    """{``Sheet.TAG``: {"keys": first-column values, "key_value": read as Code | Value}}."""
    with zipfile.ZipFile(root / TEMPLATE) as book:
        cells = sheet_cells(book, PARAMETER_SHEETS)
    tables: dict[str, dict[str, Any]] = {}
    for sheet, values in cells.items():
        for (row, column), text in sorted(values.items()):
            match = re.match(r"\[([A-Z0-9_]+)\]", text)
            if not match or f"{sheet}.{match.group(1)}" in RUN_UNREAD_TABLES:
                continue
            keys = []
            at = row + 2
            while (at, column) in values:
                keys.append(values[(at, column)].upper())
                at += 1
            header = (values.get((row + 1, column), ""), values.get((row + 1, column + 1), ""))
            tables[f"{sheet}.{match.group(1)}"] = {"keys": keys, "key_value": header == ("Code", "Value")}
    return tables


def expected_items() -> list[str]:
    """Every item of Test_Expected, in the order of the catalogue."""
    items = [f"{risk_class}|{component}|{scenario}" for risk_class in catalogue.RISK_CLASS
             for component in catalogue.COMPONENT for scenario in SCENARIOS]
    return [*catalogue.SUMMARY, *items]


def expand_expected(item: str) -> list[str]:
    """``GIRR|DELTA|*`` names the three scenarios; any other item names itself."""
    if item.endswith("|*"):
        return [f"{item[:-1]}{scenario}" for scenario in SCENARIOS]
    return [item]


# --------------------------------------------------------------------------
# The check
# --------------------------------------------------------------------------
def load(root: Path) -> list[dict[str, Any]]:
    data = json.loads((root / MATRIX).read_text(encoding="utf-8"))
    rows = data.get("requirements") if isinstance(data, dict) else None
    if not isinstance(rows, list) or not rows:
        raise ValueError(f"{MATRIX}: no requirements")
    return rows


def _shape_errors(row: Any, seen: set[str]) -> list[str]:
    if not isinstance(row, dict):
        return ["a row is not an object"]
    identifier = row.get("id")
    name = identifier if isinstance(identifier, str) else "?"
    errors = [f"{name}: missing field {field}" for field in FIELDS if field not in row]
    errors += [f"{name}: unknown field {field}" for field in row if field not in FIELDS]
    if errors:
        return errors
    errors += [f"{name}: {field} is empty" for field in TEXT_FIELDS
               if not isinstance(row[field], str) or not row[field].strip()]
    errors += [f"{name}: {field} is not a list of texts" for field in LIST_FIELDS
               if not isinstance(row[field], list) or not all(isinstance(v, str) and v for v in row[field])]
    errors += [f"{name}: {field} is not a text" for field in ("mar", "note") if not isinstance(row[field], str)]
    if not ID_PATTERN.fullmatch(name):
        errors.append(f"{name}: the id is not of the form AREA-NAME")
    if name in seen:
        errors.append(f"{name}: the id is used twice")
    seen.add(name)
    return errors


def _status_errors(row: dict[str, Any]) -> list[str]:
    name, status, issue = row["id"], row["status"], row["issue"]
    if status not in STATUS_TEXT:
        return [f"{name}: unknown status {status!r}"]
    has_issue = isinstance(issue, int) and not isinstance(issue, bool) and issue > 0
    if status == COVERED:
        errors = [f"{name}: covered, but {field} is empty" for field in ("vba", "reference", "tests")
                  if not row[field]]
        if issue is not None:
            errors.append(f"{name}: covered rows name no issue")
        return errors
    errors = [] if has_issue else [f"{name}: {status} needs the number of its open issue"]
    if status == NO_VALUE and not row["vba"]:
        errors.append(f"{name}: {status}, but vba is empty")
    return errors


def _parameter_error(parameter: str, tables: dict[str, dict[str, Any]]) -> str | None:
    parts = parameter.split(".", 2)
    table = tables.get(".".join(parts[:2])) if len(parts) >= 2 else None
    if table is None:
        return f"no parameter table {parameter}"
    if len(parts) == 3 and parts[2].upper() not in table["keys"]:
        return f"no key {parts[2]} in {'.'.join(parts[:2])}"
    return None


def _name_errors(row: dict[str, Any], known: dict[str, Any]) -> list[str]:
    name = row["id"]
    errors = [f"{name}: no VBA procedure {item}" for item in row["vba"] if item not in known["vba"]]
    errors += [f"{name}: no reference function {item}" for item in row["reference"] if item not in known["reference"]]
    for item in row["parameters"]:
        problem = _parameter_error(item, known["parameters"])
        if problem:
            errors.append(f"{name}: {problem}")
    for item in row["tests"]:
        path, _, test = item.partition("::")
        if test not in known["tests"](path):
            errors.append(f"{name}: no test {item}")
    errors += [f"{name}: no expected value {item}" for item in row["expected"]
               if not set(expand_expected(item)) <= known["expected"]]
    return errors


def _coverage_errors(rows: list[dict[str, Any]], known: dict[str, Any]) -> list[str]:
    """Every parameter table, every Code | Value key and every expected value is named by a row."""
    named = {item.upper() for row in rows for item in row["parameters"]}
    errors = []
    for table, content in known["parameters"].items():
        if table.upper() in named:
            continue
        keys = [key for key in content["keys"] if f"{table}.{key}".upper() in named]
        if not content["key_value"] and not keys:
            errors.append(f"no row names the parameter table {table}")
        if content["key_value"]:
            errors += [f"no row names the parameter {table}.{key}" for key in content["keys"] if key not in keys]
    used = {item for row in rows for name in row["expected"] for item in expand_expected(name)}
    errors += [f"no row names the expected value {item}" for item in expected_items() if item not in used]
    return errors


def known_names(root: Path) -> dict[str, Any]:
    tests: dict[str, set[str]] = {}

    def tests_of(path: str) -> set[str]:
        if path not in tests:
            file = root / path
            inside = path.startswith("tests/") and path.endswith(".py") and file.is_file()
            tests[path] = python_functions(file) if inside else set()
        return tests[path]

    return {
        "vba": vba_procedures(root),
        "reference": python_functions(root / REFERENCE),
        "parameters": template_parameters(root),
        "tests": tests_of,
        "expected": set(expected_items()),
    }


def validate(rows: list[Any], known: dict[str, Any]) -> list[str]:
    """Every error of the matrix; an empty list when it is sound."""
    errors: list[str] = []
    seen: set[str] = set()
    sound = []
    for row in rows:
        problems = _shape_errors(row, seen)
        if not problems:
            problems = _status_errors(row) + _name_errors(row, known)
            sound.append(row)
        errors += problems
    if len(sound) == len(rows):
        errors += _coverage_errors(rows, known)
    return errors


# --------------------------------------------------------------------------
# The document
# --------------------------------------------------------------------------
PREFACE = """\
# 🧭 Traceability matrix

<!-- Generated by tools/traceability.py from docs/traceability.json. Edit the JSON, then run
     python tools/traceability.py --write. -->

This matrix ties every regulatory requirement of the [scope](SCOPE.md) to its
source, its formula, its parameters, the VBA that implements it, the
independent reference that checks it and the tests that cover it (#473). The
profile is the EU CRR3 ([differences from Basel MAR](crr3-differences.md)).

- **Source** is the CRR article, or the delegated act. **MAR** is the Basel
  paragraph it corresponds to, where there is one.
- **Parameters** are `Sheet.TAG` or `Sheet.TAG.KEY` of the workbook.
- **VBA** is `Module.Procedure` under `src/modules`; **Reference** is a
  function of `tests/frtb_reference.py`, written from the regulation and not
  from the VBA.
- **Tests** are in `tests/`: `test_reference.py` works examples by hand from
  the formula, and `test_vba_engine.py` reconciles the VBA with the reference
  in LibreOffice. **Expected values** are items of `Test_Expected`, the
  in-workbook regression test; `*` stands for the three correlation scenarios.

| Status | Meaning |
| --- | --- |
| Covered | Implemented, with at least one test whose expected value does not come from the VBA |
| No independent value | Implemented, without such a test; the row names the open issue |
| Not implemented | In scope and not implemented; the row names the open issue |

`python tools/traceability.py` checks that every procedure, parameter,
reference function, test and expected value named here exists, that every
parameter table, every `Code | Value` parameter and every expected value is
named by a row, and that this document matches `docs/traceability.json`. The
[repository check](CI.md) runs it.

> [!IMPORTANT]
> The check reads names. It does not prove that a procedure implements its
> formula, that a test exercises its row, or that my reading of an article is
> right: the readings are not independently reviewed
> ([validation](validation.md#not-validated)). What the workbook takes
> as an input and does not calculate, such as the sensitivities and the
> curvature shocks, has no row; [CRR3 differences](crr3-differences.md) lists
> what is outside the calculation. A rule that rejects an input row has a row
> only where it defines a risk factor; the checks of the inputs and of the
> parameters belong to the input contract (#474).
"""


def _cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ")


def _codes(items: list[str]) -> str:
    return "<br>".join(f"`{_cell(item)}`" for item in items) if items else "—"


def _tests(row: dict[str, Any]) -> str:
    tests = [item.removeprefix("tests/").removesuffix(".py").replace(".py::", "::") for item in row["tests"]]
    parts = [_codes(tests)] if tests else []
    if row["expected"]:
        parts.append("Expected: " + ", ".join(f"`{_cell(item)}`" for item in row["expected"]))
    return "<br>".join(parts) if parts else "—"


def _status(row: dict[str, Any]) -> str:
    text = STATUS_TEXT[row["status"]]
    if row["issue"]:
        text += f" (#{row['issue']})"
    return text


def render(rows: list[dict[str, Any]]) -> str:
    """docs/traceability.md for the rows."""
    lines = [PREFACE]
    counts = {status: sum(row["status"] == status for row in rows) for status in STATUS_TEXT}
    summary = ", ".join(f"{count} {STATUS_TEXT[status].lower()}" for status, count in counts.items())
    lines.append(f"The matrix has {len(rows)} rows: {summary}.\n")
    areas: list[str] = []
    for row in rows:
        if row["area"] not in areas:
            areas.append(row["area"])
    for area in areas:
        lines.append(f"## {area}\n")
        lines.append("| ID | Requirement | Source | MAR | Formula | Parameters | VBA | Reference | Tests | Status |")
        lines.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
        for row in (row for row in rows if row["area"] == area):
            requirement = _cell(row["requirement"]) + (f" *{_cell(row['note'])}*" if row["note"] else "")
            lines.append("| " + " | ".join([
                f"`{row['id']}`", requirement, _cell(row["source"]), _cell(row["mar"]) or "—",
                _cell(row["formula"]), _codes(row["parameters"]), _codes(row["vba"]), _codes(row["reference"]),
                _tests(row), _status(row),
            ]) + " |")
        lines.append("")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    arguments = sys.argv[1:] if argv is None else argv
    if arguments not in ([], ["--write"]):
        print(__doc__)
        return 2
    try:
        rows = load(ROOT)
    except (OSError, ValueError) as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    errors = validate(rows, known_names(ROOT))
    if errors:
        print("\n".join(f"FAIL: {MATRIX}: {error}" for error in errors), file=sys.stderr)
        return 1
    document = ROOT / DOCUMENT
    text = render(rows)
    if arguments:
        document.write_text(text, encoding="utf-8", newline="\n")
    elif not document.is_file() or document.read_text(encoding="utf-8") != text:
        print(f"FAIL: {DOCUMENT} does not match {MATRIX}; run python tools/traceability.py --write", file=sys.stderr)
        return 1
    print(f"PASS: traceability matrix ({len(rows)} rows)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
