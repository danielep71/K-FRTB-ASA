"""The contracts of the inputs, the settings, the parameters and the outputs (#474).

docs/contracts.json holds one contract per input sheet (every column, the
values it accepts and the rules that reject a row, each with example rows), one
per table of settings and parameters (every column and key, and the rules that
stop the run, each with example edits) and one per output sheet (every column
and row). This tool checks the contracts against the VBA source and the
committed template, and writes them as docs/contracts.md:

* every LogMessage call of src/modules has a code, and the codes, levels,
  fields and message texts of the calls an input sheet reaches are the rules of
  its contract, in both directions;
* the header arrays of M_Setup and of the output writers, the captions of
  HeaderCaption and row 5 of the template are the columns of the contracts;
* the items of Out_Summary and the rows of Results are those the VBA writes;
* the tagged tables of Control and the P_ sheets, their headers and their keys
  are those the template shows and the loaders of CORE_Params read, and the
  message of every error src/modules raises is a rule that stops the run, in
  both directions;
* every procedure and reference function a contract names exists, and so does
  every entry point of the CSV import the document lists (#529).

What a sheet or a table accepts and rejects at run time is not read from the
source: the examples of the contract run through the engine and the reference
in tests/test_contracts.py.

Usage:
    python3 tools/contracts.py            # check the contracts and docs/contracts.md
    python3 tools/contracts.py --write    # check, then write docs/contracts.md
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))
import traceability

ROOT = Path(__file__).resolve().parents[1]
CONTRACTS = "docs/contracts.json"
CSV_CONTRACT = "docs/csv/contract.json"
DOCUMENT = "docs/contracts.md"
CONFIG = "CORE_Config"
HEADER_ROW = 5
FIRST_DATA_ROW = 6
FIRST_COLUMN = 3

SKIPPED = "row-skipped"
OBLIGOR_SKIPPED = "obligor-skipped"
GROUP_SKIPPED = "group-skipped"
KEPT = "row-kept"
EFFECT_TEXT = {
    SKIPPED: "Row skipped",
    OBLIGOR_SKIPPED: "Positions of the obligor skipped",
    GROUP_SKIPPED: "Positions of the securitization skipped",
    KEPT: "Row kept",
}
TYPE_TEXT = {"text": "Text", "code": "Code", "label": "Label", "number": "Number", "flag": "Flag",
             "number or code": "Number or code"}
CELL_RULE = {
    ("none", ""): "None",
    ("list", "stop"): "A drop-down; another value is refused",
    ("custom", "stop"): "Checked as typed; another value is refused",
    ("range", "warning"): "A drop-down of the parameter table; another value warns",
    ("custom", "warning"): "Checked as typed; another value warns",
}
PARAMETER_TYPE_TEXT = TYPE_TEXT | {"value": "Value", "list": "List"}
KEY_TYPES = ("number", "flag", "code", "list")
KIND_TEXT = {"key-value": "A `Code | Value` table", "table": "A table", "matrix": "A matrix", "list": "A list"}
ORIGINS = ("SBM", "DRC", "RRAO", "PARAM", "RUN", "IMPORT")
CODE = re.compile(r"[A-Z]+(-[A-Z0-9]+)+")
PLACEHOLDER = re.compile(r"\{[^{}]*\}")
STRING = re.compile(r'"((?:[^"]|"")*)"')
ARRAY = re.compile(r"Array\(([^()]*)\)")
CALL = re.compile(r"(?:^|\bThen\s+|\bElse\s+)LogMessage\s+(.*)$")
RAISE = re.compile(r"Err\.Raise vbObjectError \+ ERR_APP,\s*(.*)$")
READ = re.compile(r'\b(ParameterTable|ParameterKeyValues)\(tables, (SH_\w+), "(\w+)"')
KEY_READ = re.compile(r'\b(KVNumber|KVText|KVBool|KeyExists)\(KeyValues, "(\w+)"')
TAG = re.compile(r"\[([A-Z0-9_]+)\]")
PROCEDURE = re.compile(r"(?:Public |Private |Friend )?(?:Sub|Function|Property (?:Get|Let|Set)) (\w+)")

INPUT_KEYS = ("sheet", "title", "source", "procedure", "reference", "columns", "rules", "accepted")
COLUMN_KEYS = ("field", "caption", "type", "presence", "unit", "sign", "accepts", "default", "values", "validation",
               "read")
RULE_KEYS = ("code", "level", "fields", "when", "effect", "messages", "cases")
OUTPUT_KEYS = ("sheet", "title", "procedure", "tables")
TABLE_KEYS = ("name", "first_column", "columns", "rows", "items")
OUT_COLUMN_KEYS = ("field", "caption", "type", "unit", "meaning", "blank")
ITEM_KEYS = ("key", "type", "unit", "meaning")
RUN_KEYS = ("code", "level", "source", "procedure", "when", "messages")
PARAMETER_KEYS = ("stops", "tables", "other_stops")
# Modules whose errors do not stop a run: another contract names their messages
OTHER_CONTRACTS = {"CORE_CsvReader": "docs/csv/contract.json", "CORE_Staging": "docs/csv/contract.json"}
PARAMETER_TABLE_KEYS = ("sheet", "table", "title", "kind", "procedure", "rows", "columns", "keys", "rules", "accepted")
PARAMETER_COLUMN_KEYS = ("caption", "type", "unit", "accepts", "read")
PARAMETER_KEY_KEYS = ("key", "type", "unit", "required", "default", "accepts")
STOP_KEYS = ("procedure", "when", "messages", "cases")
LOGGED_KEYS = ("level", "source", "message", "reference", "code", "field")
# The steps of the CSV import (#529): the step, the command of the workbook, the procedure without a dialog and
# what the step writes
IMPORT_ENTRIES = (
    ("Import", "**Import CSV** on the ribbon, one entry per kind; **Import Delta file** to **Import RRAO file** on "
     "the `Import_` sheet of the kind",
     "ImportCsv_Silent", "(kind, path)",
     "The staging sheet of the kind, after the file was read with no structural finding; the input sheets stay "
     "as they are"),
    ("Validate", "**Validate staging**, on the ribbon and on every `Import_` sheet", "ValidateStaging_Silent", "()",
     "The status of every staging sheet with rows and the `Log` (`IMPORT-VALIDATION-*`); nothing reaches the "
     "input sheets"),
    ("Commit", "**Commit import**, on the ribbon and on every `Import_` sheet, after a confirmation",
     "CommitStaging_Silent", "()",
     "The rows of the input sheets of the staged kinds, all or nothing, their statuses and the `Log` "
     "(`IMPORT-COMMIT-*`); the outputs are cleared"),
    ("Template", "**CSV templates** on the ribbon, one entry per kind", "WriteCsvTemplate_Silent", "(kind, path)",
     "A file with the header line of the kind; the workbook is not changed"),
)


# --------------------------------------------------------------------------
# Reading the VBA source
# --------------------------------------------------------------------------
def logical_lines(text: str) -> list[str]:
    """The code lines of a module: continuations joined, comment lines dropped."""
    lines: list[str] = []
    pending = ""
    for raw in text.replace("\r\n", "\n").split("\n"):
        line = raw.strip()
        if not pending and (not line or line.startswith("'")):
            continue
        if line.endswith(" _"):
            pending += line[:-1].rstrip() + " "
            continue
        lines.append(pending + line)
        pending = ""
    return lines


def split_top(text: str, separator: str) -> list[str]:
    """Split at a separator that is outside every string and every pair of brackets."""
    parts: list[str] = []
    depth, quoted, start = 0, False, 0
    for index, char in enumerate(text):
        if char == '"':
            quoted = not quoted
        elif quoted:
            continue
        elif char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif char == separator and depth == 0:
            parts.append(text[start:index].strip())
            start = index + 1
    parts.append(text[start:].strip())
    return parts


def literals(expression: str) -> list[str]:
    """The string literals of a VBA expression."""
    return [text.replace('""', '"') for text in STRING.findall(expression)]


def template(expression: str) -> str:
    """A concatenation as a message template: its literals, with {} for every other operand."""
    parts = []
    for operand in split_top(expression, "&"):
        match = STRING.fullmatch(operand)
        parts.append(match.group(1).replace('""', '"') if match else "{}")
    return "".join(parts)


def procedure_bodies(root: Path) -> dict[str, list[str]]:
    """{``Module.Procedure``: its code lines} for every module under src/modules."""
    bodies: dict[str, list[str]] = {}
    for path in sorted((root / traceability.MODULES).glob("*.bas")):
        current = f"{path.stem}."
        bodies[current] = []
        for line in logical_lines(path.read_bytes().decode("cp1252")):
            match = PROCEDURE.match(line)
            if match:
                current = f"{path.stem}.{match.group(1)}"
                bodies[current] = []
            else:
                bodies[current].append(line)
    return bodies


def findings(bodies: dict[str, list[str]]) -> list[dict[str, Any]]:
    """Every LogMessage call: its procedure, level, code, fields and message template."""
    calls = []
    for procedure, lines in bodies.items():
        if procedure.endswith(".LogMessage"):
            continue
        for line in lines:
            match = CALL.search(line)
            if not match:
                continue
            arguments = split_top(match.group(1), ",")
            named = dict(argument.split(":=", 1) for argument in arguments if ":=" in argument)
            named = {key.strip(): value for key, value in named.items()}
            codes = literals(named.get("findingCode", ""))
            calls.append({
                "procedure": procedure,
                "level": "".join(literals(arguments[0])),
                "code": codes[0] if len(codes) == 1 else "",
                "fields": literals(named.get("findingField", "")),
                "message": template(arguments[2]) if len(arguments) > 2 else "",
            })
    return calls


def reached(procedure: str, bodies: dict[str, list[str]], calls: list[dict[str, Any]]) -> set[str]:
    """The procedure and the procedures of its module that it names and that write to the Log."""
    module = procedure.split(".")[0]
    body = "\n".join(bodies.get(procedure, []))
    helpers = {call["procedure"] for call in calls if call["procedure"].startswith(f"{module}.")}
    return {procedure} | {name for name in helpers if re.search(rf"\b{re.escape(name.split('.')[1])}\b", body)}


def sheet_constants(bodies: dict[str, list[str]]) -> dict[str, str]:
    """{SH_NAME: sheet name} of CORE_Config."""
    pattern = re.compile(r'Public Const (SH_\w+)\s+As String\s*=\s*"([^"]+)"')
    return {match.group(1): match.group(2) for line in bodies.get(f"{CONFIG}.", [])
            for match in [pattern.match(line)] if match}


def _arrays(line: str) -> list[list[str]]:
    """The Array(...) literals of a line that hold texts only."""
    found = []
    for content in ARRAY.findall(line):
        items = split_top(content, ",")
        if items and all(STRING.fullmatch(item) for item in items):
            found.append([item[1:-1] for item in items])
    return found


def input_headers(bodies: dict[str, list[str]], constants: dict[str, str]) -> dict[str, list[str]]:
    """{sheet: its column keys} from the BuildInputSheet calls of M_Setup."""
    headers = {}
    for procedure, lines in bodies.items():
        if not procedure.startswith("M_Setup."):
            continue
        for line in lines:
            match = re.match(r"BuildInputSheet (SH_\w+),", line)
            arrays = _arrays(line)
            if match and arrays:
                headers[constants.get(match.group(1), match.group(1))] = arrays[0]
    return headers


def captions(bodies: dict[str, list[str]]) -> dict[str, str]:
    """{column key: caption} of CORE_Util.HeaderCaption; a key that is not there is its own caption."""
    found: dict[str, str] = {}
    key = None
    for line in bodies.get("CORE_Util.HeaderCaption", []):
        case = re.fullmatch(r'Case "([^"]+)"', line)
        value = re.fullmatch(r'HeaderCaption = "([^"]+)"', line)
        if case:
            key = case.group(1)
        elif value and key:
            found[key] = value.group(1)
            key = None
    return found


def output_headers(bodies: dict[str, list[str]], constants: dict[str, str]) -> dict[str, list[list[str]]]:
    """{sheet: the header arrays of its tables} from CORE_Sheet.WriteOutputPlaceholder."""
    headers: dict[str, list[list[str]]] = {}
    sheet = None
    for line in bodies.get("CORE_Sheet.WriteOutputPlaceholder", []):
        case = re.fullmatch(r"Case (SH_\w+)", line) or re.fullmatch(r"If ws\.Name = (SH_\w+) Then", line)
        if case:
            sheet = constants.get(case.group(1), case.group(1))
        elif sheet and line.startswith(("Headers = ", "BucketHeaders = ")):
            headers.setdefault(sheet, []).extend(_arrays(line))
    return headers


def written_headers(bodies: dict[str, list[str]]) -> list[list[str]]:
    """The header arrays the engine writes at run time (M_Setup and the placeholders apart)."""
    arrays = []
    for procedure, lines in bodies.items():
        if procedure.startswith("M_Setup.") or procedure == "CORE_Sheet.WriteOutputPlaceholder":
            continue
        for line in lines:
            if line.startswith(("WriteTableHeader ", "WriteBucketHeader ", "Headers = ")):
                arrays += _arrays(line)
    return arrays


def numbered_texts(lines: list[str], pattern: str) -> list[str]:
    """The texts of the calls that match pattern (number, text), in the order of their numbers."""
    found = [(int(match.group(1)), match.group(2)) for line in lines for match in [re.match(pattern, line)] if match]
    return [text for _, text in sorted(found)]


def raised(bodies: dict[str, list[str]]) -> list[dict[str, str]]:
    """Every error the source raises as its own: its procedure and its message template."""
    found = []
    for procedure, lines in bodies.items():
        for line in lines:
            match = RAISE.search(line)
            if match:
                arguments = split_top(match.group(1), ",")
                found.append({"procedure": procedure, "message": template(arguments[1]) if len(arguments) > 1 else ""})
    return found


def table_reads(bodies: dict[str, list[str]], constants: dict[str, str]) -> dict[tuple[str, str], dict[str, Any]]:
    """{(sheet, tag): the procedure that reads the table, how, and the keys it reads with their readers}."""
    reads: dict[tuple[str, str], dict[str, Any]] = {}
    for procedure, lines in bodies.items():
        current: dict[str, Any] | None = None
        for line in lines:
            for match in READ.finditer(line):
                current = {"procedure": procedure, "key_value": match.group(1) == "ParameterKeyValues", "keys": {}}
                reads[(constants.get(match.group(2), match.group(2)), match.group(3))] = current
            if current is None:
                continue
            for match in KEY_READ.finditer(line):
                reader = "ParseNumberList" if "ParseNumberList(" in line else match.group(1)
                current["keys"].setdefault(match.group(2), set()).add(reader)
    return reads


def template_tables(cells: dict[str, dict[tuple[int, int], str]]) -> dict[tuple[str, str], dict[str, Any]]:
    """{(sheet, tag): the caption after the tag, the header row and the first cell of each data row}."""
    tables: dict[tuple[str, str], dict[str, Any]] = {}
    for sheet in traceability.PARAMETER_SHEETS:
        values = cells.get(sheet, {})
        tags = sorted((row, text) for (row, column), text in values.items()
                      if column == FIRST_COLUMN and text.startswith("["))
        for position, (row, text) in enumerate(tags):
            match = TAG.match(text)
            if not match or f"{sheet}.{match.group(1)}" in traceability.RUN_UNREAD_TABLES:
                continue
            end = tags[position + 1][0] if position + 1 < len(tags) else max(row for row, _ in values) + 1
            header: list[str] = []
            while (row + 1, FIRST_COLUMN + len(header)) in values:
                header.append(values[(row + 1, FIRST_COLUMN + len(header))])
            keys = [values[(line, FIRST_COLUMN)] for line in range(row + 2, end) if (line, FIRST_COLUMN) in values]
            tables[(sheet, match.group(1))] = {"caption": text[match.end():].strip(), "header": header, "keys": keys}
    return tables


def known_facts(root: Path) -> dict[str, Any]:
    """What the check compares the contracts with: the VBA code lines, the template and the reference."""
    bodies = procedure_bodies(root)
    sheets = tuple(traceability.PARAMETER_SHEETS) + ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC",
                                                     "In_RRAO", "Results", "Out_Summary", "Out_RiskClass",
                                                     "Out_Buckets", "Out_DRC", "Out_DRC_SEC", "Log")
    with zipfile.ZipFile(root / traceability.TEMPLATE) as book:
        cells = traceability.sheet_cells(book, sheets)
    return {
        "bodies": bodies,
        "template": cells,
        "reference": traceability.python_functions(root / traceability.REFERENCE),
    }


# --------------------------------------------------------------------------
# The check: shape
# --------------------------------------------------------------------------
def load(root: Path) -> dict[str, Any]:
    data = json.loads((root / CONTRACTS).read_text(encoding="utf-8"))
    if not isinstance(data, dict) or not isinstance(data.get("inputs"), list) or not data["inputs"]:
        raise ValueError(f"{CONTRACTS}: no inputs")
    return data


def _keys(item: Any, keys: tuple[str, ...], name: str, optional: tuple[str, ...] = ()) -> list[str]:
    if not isinstance(item, dict):
        return [f"{name}: not an object"]
    errors = [f"{name}: missing field {key}" for key in keys if key not in item]
    return errors + [f"{name}: unknown field {key}" for key in item if key not in keys + optional]


def _texts(item: dict[str, Any], keys: tuple[str, ...], name: str) -> list[str]:
    return [f"{name}: {key} is empty" for key in keys if not isinstance(item[key], str) or not item[key].strip()]


def _column_errors(sheet: str, column: Any) -> list[str]:
    name = f"{sheet}.{column.get('field', '?')}" if isinstance(column, dict) else sheet
    errors = _keys(column, COLUMN_KEYS, name)
    if errors:
        return errors
    errors = _texts(column, ("field", "caption", "presence", "accepts"), name)
    if column["type"] not in TYPE_TEXT:
        errors.append(f"{name}: unknown type {column['type']!r}")
    validation = column["validation"]
    rule = (validation.get("kind"), validation.get("alert")) if isinstance(validation, dict) else None
    if rule not in CELL_RULE:
        errors.append(f"{name}: unknown cell rule {validation!r}")
    values = column["values"]
    if values is not None and (not isinstance(values, dict) or len(values) != 1
                               or next(iter(values)) not in ("list", "by_risk_class", "table")):
        errors.append(f"{name}: values is not a list, a list by risk class or a parameter table")
    if not isinstance(column["read"], bool):
        errors.append(f"{name}: read is not true or false")
    return errors


def _row_errors(name: str, rows: Any, width: int) -> list[str]:
    if not isinstance(rows, list) or not rows or not all(isinstance(row, list) and row for row in rows):
        return [f"{name}: the rows are not a list of rows"]
    return [f"{name}: a row has more cells than the sheet has columns" for row in rows if len(row) > width]


def _case_errors(name: str, rule: dict[str, Any], case: Any, width: int) -> list[str]:
    errors = _keys(case, ("rows", "logged"), name, optional=("equivalent", "also", "warned"))
    if errors:
        return errors
    errors = _row_errors(name, case["rows"], width)
    errors += _keys(case["logged"], ("row", "reference", "field", "message"), f"{name} logged")
    if "warned" in case:
        errors += _keys(case["warned"], ("code", "field", "message"), f"{name} warned")
    if errors:
        return errors
    logged = case["logged"]
    if logged["row"] is not None and logged["row"] not in range(len(case["rows"])):
        errors.append(f"{name}: the logged row is not one of the rows")
    if logged["field"] not in rule["fields"]:
        errors.append(f"{name}: the field {logged['field']} is not a field of the rule")
    if not any(message_pattern(text).fullmatch(str(logged["message"])) for text in rule["messages"]):
        errors.append(f"{name}: the message is not a message of the rule")
    kept = rule["effect"] == KEPT
    if kept != ("equivalent" in case):
        errors.append(f"{name}: an equivalent goes with a kept row, and only with one")
    if kept and not _row_errors(name, case.get("equivalent"), width) and len(case["equivalent"]) != len(case["rows"]):
        errors.append(f"{name}: the equivalent has another number of rows")
    return errors


def message_pattern(text: str) -> re.Pattern[str]:
    """A message template as a pattern: {name} and {} match any text."""
    return re.compile(".*".join(re.escape(part) for part in PLACEHOLDER.split(text)), re.DOTALL)


def _rule_errors(sheet: str, fields: list[str], rule: Any, width: int) -> list[str]:
    name = f"{sheet} {rule.get('code', '?')}" if isinstance(rule, dict) else sheet
    errors = _keys(rule, RULE_KEYS, name)
    if errors:
        return errors
    errors = _texts(rule, ("code", "when"), name)
    if not CODE.fullmatch(str(rule["code"])) or str(rule["code"]).split("-")[0] not in ORIGINS:
        errors.append(f"{name}: the code is not ORIGIN-WHAT with an origin of {', '.join(ORIGINS)}")
    effects = {"ERROR": (SKIPPED, OBLIGOR_SKIPPED, GROUP_SKIPPED), "WARN": (KEPT,)}
    if rule["effect"] not in effects.get(rule["level"], ()):
        errors.append(f"{name}: level {rule['level']!r} does not go with effect {rule['effect']!r}")
    if not isinstance(rule["fields"], list) or not rule["fields"] or not set(rule["fields"]) <= set(fields):
        errors.append(f"{name}: the fields are not columns of the sheet")
    if not isinstance(rule["messages"], list) or not all(isinstance(m, str) and m for m in rule["messages"]):
        errors.append(f"{name}: the messages are not a list of texts")
    if not isinstance(rule["cases"], list) or not rule["cases"]:
        errors.append(f"{name}: no example row")
    if errors:
        return errors
    for number, case in enumerate(rule["cases"], start=1):
        errors += _case_errors(f"{name} case {number}", rule, case, width)
    return errors


def _warned_errors(name: str, rule: dict[str, Any], earlier: dict[str, dict[str, Any]]) -> list[str]:
    """A rejected example row may also show the line of an earlier rule that keeps the row with a warning."""
    errors = []
    for case in rule["cases"]:
        if "warned" not in case:
            continue
        warned = case["warned"]
        warning = earlier.get(warned["code"])
        if rule["effect"] == KEPT or warning is None:
            errors.append(f"{name}: {warned['code']} is not an earlier warning of the sheet, or the row is kept")
        elif warned["field"] not in warning["fields"] or not any(
                message_pattern(text).fullmatch(str(warned["message"])) for text in warning["messages"]):
            errors.append(f"{name}: the warning is not the field and the message of {warned['code']}")
    return errors


def _input_errors(sheet: Any) -> list[str]:
    name = str(sheet.get("sheet", "?")) if isinstance(sheet, dict) else "an input"
    errors = _keys(sheet, INPUT_KEYS, name)
    if errors:
        return errors
    errors = _texts(sheet, ("sheet", "title", "source", "procedure", "reference"), name)
    for column in sheet["columns"]:
        errors += _column_errors(name, column)
    if errors:
        return errors
    fields = [column["field"] for column in sheet["columns"]]
    if len(set(fields)) != len(fields):
        errors.append(f"{name}: a column key is used twice")
    codes = [rule.get("code") for rule in sheet["rules"] if isinstance(rule, dict)]
    if len(set(codes)) != len(codes):
        errors.append(f"{name}: a code is used twice")
    for rule in sheet["rules"]:
        errors += _rule_errors(name, fields, rule, len(fields))
    if errors:
        return errors
    for position, rule in enumerate(sheet["rules"]):
        later = codes[position + 1:]
        errors += [f"{name} {rule['code']}: {case['also']} is not a later rule of the sheet"
                   for case in rule["cases"] if "also" in case and case["also"] not in later]
        earlier = {item["code"]: item for item in sheet["rules"][:position] if item["effect"] == KEPT}
        errors += _warned_errors(f"{name} {rule['code']}", rule, earlier)
    for number, accepted in enumerate(sheet["accepted"], start=1):
        label = f"{name} accepted {number}"
        errors += _keys(accepted, ("what", "rows", "equivalent"), label)
        if not errors:
            errors += _row_errors(label, accepted["rows"], len(fields))
            errors += _row_errors(label, accepted["equivalent"], len(fields))
    return errors


def _output_shape_errors(output: Any) -> list[str]:
    name = str(output.get("sheet", "?")) if isinstance(output, dict) else "an output"
    errors = _keys(output, OUTPUT_KEYS, name)
    if errors:
        return errors
    errors = _texts(output, ("sheet", "title", "procedure"), name)
    for table in output["tables"]:
        label = f"{name} {table.get('name', '?')}" if isinstance(table, dict) else name
        problems = _keys(table, TABLE_KEYS, label)
        if not problems:
            problems = _texts(table, ("name", "first_column", "rows"), label)
            for column in table["columns"]:
                problems += _keys(column, OUT_COLUMN_KEYS, label) or _texts(column, OUT_COLUMN_KEYS[:2], label)
            for item in table["items"]:
                problems += _keys(item, ITEM_KEYS, label) or _texts(item, ("key", "meaning"), label)
        errors += problems
    return errors


def _run_shape_errors(data: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    for line in data["run_findings"]:
        name = str(line.get("code", "?")) if isinstance(line, dict) else "a line of the run"
        problems = _keys(line, RUN_KEYS, name)
        if not problems:
            problems = _texts(line, ("code", "source", "procedure", "when"), name)
            if line["level"] not in ("INFO", "WARN", "ERROR"):
                problems.append(f"{name}: unknown level {line['level']!r}")
            if not CODE.fullmatch(str(line["code"])) or str(line["code"]).split("-")[0] not in ORIGINS:
                problems.append(f"{name}: the code is not ORIGIN-WHAT with an origin of {', '.join(ORIGINS)}")
        errors += problems
    errors += _keys(data["empty"], ("no_results", "failed"), "empty")
    return errors


def _edit_errors(name: str, edits: Any, located: bool, may_be_empty: bool = False) -> list[str]:
    """The edits of an example: cells of a table set to a value, or data rows of it cleared."""
    if not isinstance(edits, list) or not (edits or may_be_empty) or not all(isinstance(edit, dict) for edit in edits):
        return [f"{name}: the edits are not a list of edits"]
    errors = []
    for edit in edits:
        place = [key for key in ("sheet", "table") if key in edit]
        rest = {key: value for key, value in edit.items() if key not in place}
        if len(place) == 1 or (located and not place):
            errors.append(f"{name}: an edit does not name its sheet and its table")
        if set(rest) == {"clear"}:
            rows = rest["clear"]
            if not (isinstance(rows, list) and len(rows) == 2 and all(type(row) is int for row in rows)
                    and 1 <= rows[0] <= rows[1]):
                errors.append(f"{name}: clear is not a first and a last data row")
        elif set(rest) == {"row", "column", "value"}:
            value = rest["value"]
            if (type(rest["row"]) is not int or rest["row"] < -1 or type(rest["column"]) is not int
                    or rest["column"] < 1 or not (value is None or isinstance(value, (str, int, float)))):
                errors.append(f"{name}: an edit is not a row from -1, a column from 1 and a value")
        else:
            errors.append(f"{name}: an edit is neither a cell with its value nor rows to clear")
    return errors


def _stop_errors(name: str, rule: Any, located: bool) -> list[str]:
    """A rule that stops the run: its messages, and example edits or the reason it has none."""
    errors = _keys(rule, STOP_KEYS, name, optional=("guard",))
    if errors:
        return errors
    errors = _texts(rule, ("procedure", "when"), name)
    messages = rule["messages"]
    if not isinstance(messages, list) or not messages or not all(isinstance(text, str) and text for text in messages):
        return errors + [f"{name}: the messages are not a list of texts"]
    if not isinstance(rule["cases"], list):
        return errors + [f"{name}: the examples are not a list"]
    if bool(rule["cases"]) == ("guard" in rule) or not str(rule.get("guard", "-")).strip():
        errors.append(f"{name}: a rule has examples, or says why it has none")
    for number, case in enumerate(rule["cases"], start=1):
        label = f"{name} case {number}"
        problems = _keys(case, ("edits", "message"), label)
        if not problems:
            problems = _edit_errors(label, case["edits"], located)
            if not any(message_pattern(text).fullmatch(str(case["message"])) for text in messages):
                problems.append(f"{label}: the message is not a message of the rule")
        errors += problems
    return errors


def _parameter_field_errors(name: str, table: dict[str, Any]) -> list[str]:
    """The columns and the keys of a table of settings or parameters."""
    errors = []
    for column in table["columns"]:
        problems = _keys(column, PARAMETER_COLUMN_KEYS, name)
        if not problems:
            problems = _texts(column, ("caption", "accepts"), name)
            if column["type"] not in PARAMETER_TYPE_TEXT:
                problems.append(f"{name}: unknown type {column['type']!r}")
            if not isinstance(column["read"], bool):
                problems.append(f"{name}: read is not true or false")
        errors += problems
    if not table["columns"]:
        errors.append(f"{name}: no column")
    if bool(table["keys"]) != (table["kind"] == "key-value"):
        errors.append(f"{name}: keys go with a Code | Value table, and only with one")
    for key in table["keys"]:
        label = f"{name} {key.get('key', '?')}" if isinstance(key, dict) else name
        problems = _keys(key, PARAMETER_KEY_KEYS, label, optional=("validation",))
        if not problems:
            problems = _texts(key, ("key", "default", "accepts"), label)
            if key["type"] not in KEY_TYPES:
                problems.append(f"{label}: unknown type {key['type']!r}")
            if not isinstance(key["required"], bool):
                problems.append(f"{label}: required is not true or false")
            validation = key.get("validation", {"kind": "none", "alert": ""})
            rule = (validation.get("kind"), validation.get("alert")) if isinstance(validation, dict) else None
            if rule not in CELL_RULE:
                problems.append(f"{label}: unknown cell rule {validation!r}")
        errors += problems
    return errors


def _parameter_example_errors(name: str, table: dict[str, Any], lines: dict[str, dict[str, Any]]) -> list[str]:
    """The shapes of a table that look unusual and that the run accepts, each with its edits."""
    errors = []
    for number, item in enumerate(table["accepted"], start=1):
        label = f"{name} accepted {number}"
        problems = _keys(item, ("what", "edits"), label, optional=("same_as", "logged"))
        if not problems:
            problems = _texts(item, ("what",), label) + _edit_errors(label, item["edits"], False)
            if "same_as" in item:
                problems += _edit_errors(label, item["same_as"], False, may_be_empty=True)
            if "logged" in item:
                problems += _keys(item["logged"], LOGGED_KEYS, f"{label} logged") or _logged_errors(
                    label, item["logged"], lines)
        errors += problems
    return errors


def _logged_errors(name: str, logged: dict[str, Any], lines: dict[str, dict[str, Any]]) -> list[str]:
    line = lines.get(logged["code"])
    if line is None or line["level"] != logged["level"] or not any(
            message_pattern(text).fullmatch(str(logged["message"])) for text in line["messages"]):
        return [f"{name}: the logged line is not a line of the run with its level and its message"]
    return []


def _parameter_table_errors(table: Any, lines: dict[str, dict[str, Any]]) -> list[str]:
    name = f"{table.get('sheet', '?')} [{table.get('table', '?')}]" if isinstance(table, dict) else "a parameter table"
    errors = _keys(table, PARAMETER_TABLE_KEYS, name)
    if errors:
        return errors
    errors = _texts(table, ("sheet", "table", "title", "procedure", "rows"), name)
    if table["kind"] not in KIND_TEXT:
        errors.append(f"{name}: unknown kind {table['kind']!r}")
    errors += _parameter_field_errors(name, table)
    if errors:
        return errors
    keys = [key["key"] for key in table["keys"]]
    if len(set(keys)) != len(keys):
        errors.append(f"{name}: a key is used twice")
    for number, rule in enumerate(table["rules"], start=1):
        label = f"{name} rule {number}"
        problems = _stop_errors(label, rule, located=False)
        if not any("messages" in problem or "field" in problem for problem in problems):
            problems += [f"{label}: the message {text!r} names another table" for text in rule["messages"]
                         if text.startswith("[") and not text.startswith(f"[{table['table']}]")]
        errors += problems
    return errors + _parameter_example_errors(name, table, lines)


def _parameter_edits(parameters: dict[str, Any]) -> list[dict[str, Any]]:
    """Every edit of every example of the settings and the parameters."""
    groups = [case for rule in parameters["stops"] + parameters["other_stops"] for case in rule["cases"]]
    for table in parameters["tables"]:
        groups += [case for rule in table["rules"] for case in rule["cases"]] + table["accepted"]
    return [edit for group in groups for edit in group["edits"] + group.get("same_as", [])]


def _parameter_shape_errors(data: dict[str, Any]) -> list[str]:
    parameters = data["parameters"]
    errors = _keys(parameters, PARAMETER_KEYS, "parameters")
    if errors:
        return errors
    lines = {line["code"]: line for line in data["run_findings"] if isinstance(line, dict) and "code" in line}
    for part in ("stops", "other_stops"):
        for number, rule in enumerate(parameters[part], start=1):
            errors += _stop_errors(f"parameters {part} {number}", rule, located=True)
    for table in parameters["tables"]:
        errors += _parameter_table_errors(table, lines)
    if errors:
        return errors
    named = [(table["sheet"], table["table"]) for table in parameters["tables"]]
    errors += [f"{sheet} [{tag}]: the table has two contracts" for sheet, tag in sorted(set(named))
               if named.count((sheet, tag)) > 1]
    errors += [f"parameters: an edit names {edit['sheet']} [{edit['table']}], which is not a table of the contracts"
               for edit in _parameter_edits(parameters) if "table" in edit and (edit["sheet"], edit["table"]) not in named]
    return errors


def _identifier_errors(data: dict[str, Any]) -> list[str]:
    """The ID of every example row is its own, so that a Log line names one row."""
    seen: set[str] = set()
    errors = []
    for sheet in data["inputs"]:
        groups = [case for rule in sheet["rules"] for case in rule["cases"]] + sheet["accepted"]
        for row in (row for group in groups for row in group["rows"]):
            identifier = row[0]
            if identifier is None:
                continue
            if identifier in seen:
                errors.append(f"{sheet['sheet']}: the ID {identifier} is used twice")
            seen.add(str(identifier))
    return errors


def shape_errors(data: dict[str, Any]) -> list[str]:
    errors = _keys(data, ("inputs", "parameters", "outputs", "run_findings", "empty"), CONTRACTS)
    if errors:
        return errors
    for sheet in data["inputs"]:
        errors += _input_errors(sheet)
    errors += _parameter_shape_errors(data)
    for output in data["outputs"]:
        errors += _output_shape_errors(output)
    errors += _run_shape_errors(data)
    return errors or _identifier_errors(data)


# --------------------------------------------------------------------------
# The check: the contracts against the VBA source and the template
# --------------------------------------------------------------------------
def _same_messages(name: str, contract: list[str], source: list[str]) -> list[str]:
    """Every message of the contract is one the VBA writes, and the other way round."""
    patterns = [message_pattern(text) for text in source]
    samples = [PLACEHOLDER.sub("X", text) for text in contract]
    errors = [f"{name}: the VBA writes no message {text!r}" for text, sample in zip(contract, samples)
              if not any(pattern.fullmatch(sample) for pattern in patterns)]
    errors += [f"{name}: no message of the contract is the VBA message {text!r}"
               for text, pattern in zip(source, patterns) if not any(pattern.fullmatch(sample) for sample in samples)]
    return errors


def _sheet_finding_errors(sheet: dict[str, Any], calls: list[dict[str, Any]]) -> list[str]:
    name = sheet["sheet"]
    rules = {rule["code"]: rule for rule in sheet["rules"]}
    written: dict[str, list[dict[str, Any]]] = {}
    for call in calls:
        written.setdefault(call["code"], []).append(call)
    errors = [f"{name}: the VBA never logs {code}" for code in rules if code not in written]
    errors += [f"{name}: no rule for {code}, which {written[code][0]['procedure']} logs"
               for code in written if code not in rules]
    for code in sorted(set(rules) & set(written)):
        rule, label = rules[code], f"{name} {code}"
        levels = {call["level"] for call in written[code]}
        if levels != {rule["level"]}:
            errors.append(f"{label}: the VBA logs it as {', '.join(sorted(levels))}")
        fields = {field for call in written[code] for field in call["fields"]}
        if fields != set(rule["fields"]):
            errors.append(f"{label}: the VBA names the fields {', '.join(sorted(fields)) or 'none'}")
        errors += _same_messages(label, rule["messages"], sorted({call["message"] for call in written[code]}))
    return errors


def finding_errors(data: dict[str, Any], bodies: dict[str, list[str]]) -> list[str]:
    """The LogMessage calls of the source are the rules and the run lines of the contracts."""
    calls = findings(bodies)
    errors = [f"{call['procedure']}: a LogMessage call without one findingCode" for call in calls if not call["code"]]
    covered: set[str] = set()
    for sheet in data["inputs"]:
        procedures = reached(sheet["procedure"], bodies, calls)
        covered |= procedures
        errors += _sheet_finding_errors(sheet, [call for call in calls if call["procedure"] in procedures])
    lines = {line["code"]: line for line in data["run_findings"]}
    others = [call for call in calls if call["procedure"] not in covered and call["code"]]
    errors += [f"run lines: the VBA never logs {code}" for code in lines if code not in {c["code"] for c in others}]
    for call in others:
        line = lines.get(call["code"])
        if line is None:
            errors.append(f"run lines: no line for {call['code']}, which {call['procedure']} logs")
            continue
        if (line["level"], line["procedure"]) != (call["level"], call["procedure"]):
            errors.append(f"run lines {call['code']}: the VBA logs it as {call['level']} in {call['procedure']}")
        errors += _same_messages(f"run lines {call['code']}", line["messages"], [call["message"]])
    return errors


def _letter(column: int) -> str:
    return chr(ord("A") + column - 1)


def _template_row(cells: dict[tuple[int, int], str], first: int, count: int) -> list[str]:
    """The header texts from a column on, with the cell after them, which must be empty."""
    return [cells.get((HEADER_ROW, first + offset), "") for offset in range(count + 1)]


def header_errors(data: dict[str, Any], known: dict[str, Any]) -> list[str]:
    """The columns of the contracts are those of M_Setup, the output writers, HeaderCaption and the template."""
    bodies = known["bodies"]
    constants = sheet_constants(bodies)
    caption_of = captions(bodies)
    errors: list[str] = []
    declared = input_headers(bodies, constants)
    for sheet in data["inputs"]:
        name, columns = sheet["sheet"], sheet["columns"]
        fields = [column["field"] for column in columns]
        if declared.get(name) != fields:
            errors.append(f"{name}: M_Setup builds the columns {declared.get(name)}")
        errors += _caption_errors(name, columns, caption_of, known["template"].get(name, {}), FIRST_COLUMN)
    placeholders = output_headers(bodies, constants)
    written = written_headers(bodies)
    for output in data["outputs"]:
        name = output["sheet"]
        tables = [[column["field"] for column in table["columns"]] for table in output["tables"] if table["columns"]]
        if placeholders.get(name) != tables:
            errors.append(f"{name}: WriteOutputPlaceholder writes the columns {placeholders.get(name)}")
        errors += [f"{name}: no procedure writes the columns {fields} at run time"
                   for fields in tables if fields not in written]
        for table in output["tables"]:
            first = ord(table["first_column"]) - ord("A") + 1
            errors += _caption_errors(f"{name} {table['name']}", table["columns"], caption_of,
                                      known["template"].get(name, {}), first)
    return errors


def _caption_errors(name: str, columns: list[dict[str, Any]], caption_of: dict[str, str],
                    cells: dict[tuple[int, int], str], first: int) -> list[str]:
    if not columns:
        return []
    errors = [f"{name}: HeaderCaption shows {column['field']} as {caption_of.get(column['field'], column['field'])!r}"
              for column in columns if caption_of.get(column["field"], column["field"]) != column["caption"]]
    shown = _template_row(cells, first, len(columns))
    if shown != [column["caption"] for column in columns] + [""]:
        errors.append(f"{name}: the template shows {shown} from column {_letter(first)} of row {HEADER_ROW}")
    return errors


def output_errors(data: dict[str, Any], known: dict[str, Any]) -> list[str]:
    """The items of Out_Summary, the rows of Results and the notes of an empty output are those the VBA writes."""
    bodies = known["bodies"]
    written = {
        ("Out_Summary", "Summary"): numbered_texts(bodies.get("CORE_Output.WriteSummaryOutput", []),
                                                   r'PutSummary \w+, (\d+), "([^"]+)"'),
        ("Results", "Capital requirement"): numbered_texts(bodies.get("CORE_Output.WriteResultsOutput", []),
                                                           r'WriteKeyRow \w+, BlockRow \+ (\d+), "([^"]+)"'),
    }
    errors = []
    for output in data["outputs"]:
        for table in output["tables"]:
            key = (output["sheet"], table["name"])
            items = [item["key"] for item in table["items"]]
            if key in written and written[key] != items:
                errors.append(f"{key[0]} {key[1]}: the VBA writes the rows {written[key]}")
            if key not in written and items:
                errors.append(f"{key[0]} {key[1]}: the check knows no procedure that writes its rows")
        note = known["template"].get(output["sheet"], {}).get((FIRST_DATA_ROW, FIRST_COLUMN), "")
        if note != data["empty"]["no_results"]:
            errors.append(f"{output['sheet']}: the template shows {note!r} in its first data row")
    quoted = {text for lines in bodies.values() for line in lines for text in literals(line)}
    errors += [f"empty: the VBA writes no note {text!r}" for text in data["empty"].values()
               if not any(text == literal or literal.startswith(text) for literal in quoted)]
    return errors


def _key_errors(name: str, table: dict[str, Any], shown: dict[str, Any], read: dict[str, Any]) -> list[str]:
    """The keys of a Code | Value table are those the template has and the loader reads, each as it reads it."""
    keys = [key["key"] for key in table["keys"]]
    errors = []
    if list(read["keys"]) != keys:
        errors.append(f"{name}: {read['procedure']} reads the keys {list(read['keys'])}")
    if table["kind"] == "key-value" and shown["keys"] != keys:
        errors.append(f"{name}: the template has the keys {shown['keys']}")
    for key in table["keys"]:
        readers = read["keys"].get(key["key"], set())
        kind = next((kind for reader, kind in (("KVNumber", "number"), ("ParseNumberList", "list"), ("KVBool", "flag"),
                                               ("KVText", "code")) if reader in readers), None)
        if kind is None:
            continue
        if key["type"] != kind:
            errors.append(f"{name} {key['key']}: the VBA reads it as a {kind}")
        required = kind in ("number", "list") or "KeyExists" in readers
        if kind != "code" and key["required"] != required:
            errors.append(f"{name} {key['key']}: the VBA {'needs' if required else 'does not need'} its row")
    return errors


def table_errors(data: dict[str, Any], known: dict[str, Any]) -> list[str]:
    """The tables of settings and parameters are those the template shows and the loaders read."""
    bodies = known["bodies"]
    shown = template_tables(known["template"])
    reads = table_reads(bodies, sheet_constants(bodies))
    tables = {(table["sheet"], table["table"]): table for table in data["parameters"]["tables"]}
    errors = [f"{sheet} [{tag}]: the template has no such table" for sheet, tag in tables if (sheet, tag) not in shown]
    errors += [f"{sheet} [{tag}]: a table of the template without a contract" for sheet, tag in shown
               if (sheet, tag) not in tables]
    errors += [f"{sheet} [{tag}]: no procedure reads the table" for sheet, tag in tables if (sheet, tag) not in reads]
    errors += [f"{sheet} [{tag}]: a table {reads[(sheet, tag)]['procedure']} reads without a contract"
               for sheet, tag in reads if (sheet, tag) not in tables]
    for place in sorted(set(tables) & set(shown) & set(reads)):
        table, name = tables[place], f"{place[0]} [{place[1]}]"
        captions_ = [column["caption"] for column in table["columns"]]
        header = shown[place]["header"]
        if not shown[place]["caption"].startswith(table["title"]):
            errors.append(f"{name}: the template shows the caption {shown[place]['caption']!r}")
        if (header[:1] != captions_[:1]) if table["kind"] == "matrix" else (header != captions_):
            errors.append(f"{name}: the template shows the header {header}")
        if reads[place]["procedure"] != table["procedure"]:
            errors.append(f"{name}: {reads[place]['procedure']} reads the table")
        if reads[place]["key_value"] != (table["kind"] == "key-value"):
            errors.append(f"{name}: the VBA does not read the table as its kind says")
        errors += _key_errors(name, table, shown[place], reads[place])
    return errors


def stop_errors(data: dict[str, Any], bodies: dict[str, list[str]]) -> list[str]:
    """The messages of the errors the source raises are those of the rules that stop the run, by procedure."""
    parameters = data["parameters"]
    rules = parameters["stops"] + parameters["other_stops"] + [
        rule for table in parameters["tables"] for rule in table["rules"]]
    named: dict[str, list[str]] = {}
    for rule in rules:
        named.setdefault(rule["procedure"], []).extend(rule["messages"])
    written: dict[str, set[str]] = {}
    for item in raised(bodies):
        if item["procedure"].split(".")[0] not in OTHER_CONTRACTS:
            written.setdefault(item["procedure"], set()).add(item["message"])
    errors = []
    for procedure in sorted(set(named) | set(written)):
        errors += _same_messages(f"stops of {procedure}", named.get(procedure, []), sorted(written.get(procedure, ())))
    return errors


def name_errors(data: dict[str, Any], known: dict[str, Any]) -> list[str]:
    procedures = {name for name in known["bodies"] if not name.endswith(".")}
    named = [(sheet["sheet"], sheet["procedure"]) for sheet in data["inputs"] + data["outputs"]]
    named += [(line["code"], line["procedure"]) for line in data["run_findings"]]
    named += [(f"{table['sheet']} [{table['table']}]", table["procedure"]) for table in data["parameters"]["tables"]]
    errors = [f"{name}: no VBA procedure {procedure}" for name, procedure in named if procedure not in procedures]
    errors += [f"{sheet['sheet']}: no reference function {sheet['reference']}" for sheet in data["inputs"]
               if sheet["reference"] not in known["reference"]]
    return errors


def validate(data: dict[str, Any], known: dict[str, Any]) -> list[str]:
    """Every error of the contracts; an empty list when they are sound."""
    errors = shape_errors(data)
    if errors:
        return errors
    return (name_errors(data, known) + finding_errors(data, known["bodies"]) + header_errors(data, known)
            + table_errors(data, known) + stop_errors(data, known["bodies"]) + output_errors(data, known)
            + import_errors(known["bodies"]))


def import_errors(bodies: dict[str, list[str]]) -> list[str]:
    """An entry point of the CSV import the document lists and M_Main does not have."""
    return [f"the CSV import names M_Main.{entry[2]}, which src/modules does not have"
            for entry in IMPORT_ENTRIES if f"M_Main.{entry[2]}" not in bodies]


# --------------------------------------------------------------------------
# The document
# --------------------------------------------------------------------------
PREFACE = """\
# 📑 Input and output contracts

<!-- Generated by tools/contracts.py from docs/contracts.json. Edit the JSON, then run
     python tools/contracts.py --write. -->

This document is authoritative for **what the run reads from each input sheet,
from the settings and from the parameter tables, and what it writes to each
output**: every column and key, its type, unit and sign, the values it accepts,
its default, and what happens to a row or a table that breaks a rule (#474).
What is calculated from the inputs is owned by the
[methodology](methodology.md); how the sheets are built and used, by the
[workbook guide](workbook-guide.md).

The contracts are kept in `docs/contracts.json`, in a form the tests read. Each
rule there has example rows that break it, with the line the `Log` must show,
and each input sheet has rows that look unusual and are accepted, with the
plain rows they are equal to. A rule of a table of settings or parameters has
example edits of the default workbook instead, with the message the run must
stop with.

## Conventions

- **Rows read.** An input sheet is read from row 6 down to the first row whose
  first two columns, the `ID` and the column after it, are both blank. Rows
  below that row are not read. The template formats 200 rows, 6 to 205; the
  run reads further when the rows continue without such a gap.
- **Text.** Codes and names are compared in upper case and without the spaces
  around them: `eur` is `EUR`.
- **Numbers.** A numeric cell, or text with a decimal point and an optional
  exponent, such as `0.5` or `-1.25e2`; the
  [workbook guide](workbook-guide.md#numeric-cells-and-numeric-text) has the
  full rule. Text with a decimal comma, `0,5`, is not a number.
- **Blank.** An empty cell, or text of spaces only.
- **One line per rejected row.** A rule that rejects a row ends its checks: the
  row is logged once as rejected, with the first such rule in the order of the
  table of its sheet. A warning does not end them: a row that a warning keeps
  is still checked against the rules after it, and one of them can reject it.
  The row then has both lines and adds nothing to any result. `Row` on the
  `Log` is the sheet row and `Reference` its `ID`.
- **Effect.** *Row skipped*: the row adds nothing to any result. *Positions of
  the obligor skipped*: none of the obligor's rows adds to a result. *Row
  kept*: the row is used as the rule says, with a warning, unless a rule
  after it rejects the row.
- **Level.** An `ERROR` line adds to `ERRORS` on `Out_Summary`, a `WARN` line
  to `WARNINGS`. Neither stops the run: check both after every run.
- **Messages.** `{name}` in a message stands for a value of the row or of the
  parameters. A number in a message is written as the host writes it, with a
  decimal comma where Excel uses one; the code and the field do not change.
- **Cell rule.** What the template's
  [data validation](workbook-guide.md#-data-validation) does when a value is
  typed. A pasted value bypasses it, so the run stays the authority: it applies
  the rules below whatever the cell rules say.
- **Validate inputs** applies the same rules, writes the same lines to the
  `Log` and calculates nothing.
- **Reference.** `tests/frtb_reference.py` skips the rows the run skips and
  keeps the rows it keeps. It keeps no log.

`python tools/contracts.py` checks that the codes, levels, fields and message
texts of the `LogMessage` calls in `src/modules` are those of the rules here,
in both directions, that the columns are those `M_Setup` and the output
writers build and the template shows, that the tables of settings and
parameters, their headers and their keys are those the template shows and the
loaders of `CORE_Params` read, that the message of every error `src/modules`
raises is a rule that stops the run, in both directions, and that this
document matches `docs/contracts.json`. The [repository check](CI.md) runs it.
`tests/test_contracts.py` runs every example row through the VBA engine in
LibreOffice and through the reference, and every example of a table of
settings or parameters through the VBA engine, the accepted ones through the
reference as well. It compares the cell rules and the outputs of a run with
the contracts.

> [!IMPORTANT]
> The examples show each rule at work on the default parameters, and the
> examples of the settings and the parameters change one table of the default
> workbook at a time. They do not prove that no other row or table breaks a
> rule in another way, and they run in LibreOffice, not in Excel
> ([validation](validation.md#not-validated)).
"""

PARAMETERS = """\
## Settings and parameters

The run reads the settings of `Control` and the tables of the `P_*` sheets
before it reads an input row. A table that breaks a rule is not skipped as an
input row is: **the run stops**.

- **Tables.** A table is found by its tag: the first cell of column C, in the
  first 1,000 rows of its sheet, whose text starts with the tag in square
  brackets. The rest of that cell is a caption the run does not read. The row
  below the tag is the header: the table has one column for each header cell,
  from column C to the first blank one, and the run reads the columns by
  position, not by caption. The rows below the header are the data, down to
  the next cell of column C that starts with `[` or to the last used row.
- **Blank rows** after the last row of a table are its end. A blank row with a
  row of values below it, before the next tag, stops the run.
- **`Code | Value` tables** hold one key per row, in any order. Keys are
  compared in upper case and without the spaces around them. A key on two rows
  keeps its first value, with the warning `PARAM-DUPLICATE-KEY`; a key that no
  rule reads is ignored.
- **Text, numbers and blanks** are those of the inputs. A percentage typed as
  text, `80%`, is not a number.
- **A rule that stops the run.** The `Log` shows one `ERROR` line with the code
  `RUN-FAILED`: its message is `Error -2147219456: ` followed by the message of
  the rule. The run ends there, and the outputs are those of a
  [run that stops](#empty-and-failed-states). **Validate inputs** stops on the
  same rules, with `RUN-VALIDATION-FAILED`, and leaves the other outputs as
  they are. In a message, `data row` counts from the first row below the
  header and `column` from the first column of the table.
- **Accepted as well** lists shapes that look unusual and are read as the
  plain ones: the run finishes, and the reference gives the same result.
- **No third outcome.** Every example of a table is accepted or stops the run
  with a message of its own, which names the table and its sheet. An error
  text of the host instead, which names neither and has a positive error
  number, fails the tests.
- **Error values.** A cell that shows an error, such as `#DIV/0!`, is not a
  number. It has no example: the examples run in LibreOffice, which does not
  pass such a cell to the VBA as Excel does.
- **Cell rule.** The settings have the cell rules of their table below. The
  numeric cells of the `P_*` sheets accept numbers only, and a risk weight
  below zero or a correlation outside -1 to 1 warns
  ([workbook guide](workbook-guide.md#-data-validation)).
- **Reference.** `tests/frtb_reference.py` reads the same tables and does not
  check them: it is compared with the run where the run finishes.

### Rules of every table

"""


def _cell(text: Any) -> str:
    return str(text).replace("|", "\\|").replace("\n", " ") or "—"


def _code(text: str) -> str:
    return f"`{_cell(text)}`"


def _table(header: list[str], rows: list[list[str]]) -> list[str]:
    lines = ["| " + " | ".join(header) + " |", "| " + " | ".join("---" for _ in header) + " |"]
    return lines + ["| " + " | ".join(row) + " |" for row in rows] + [""]


def _render_input(sheet: dict[str, Any]) -> list[str]:
    lines = [f"### `{sheet['sheet']}`: {sheet['title']}\n",
             f"{sheet['source']}. Read by `{sheet['procedure']}`; in the reference, `{sheet['reference']}`.\n"]
    rows = []
    for position, column in enumerate(sheet["columns"]):
        rule = CELL_RULE[(column["validation"]["kind"], column["validation"]["alert"])]
        accepts = column["accepts"] if column["read"] else f"{column['accepts']}; the run does not read it"
        rows.append([_letter(FIRST_COLUMN + position), _cell(column["caption"]), _code(column["field"]),
                     TYPE_TEXT[column["type"]], _cell(column["presence"]), _cell(column["unit"]),
                     _cell(column["sign"]), _cell(accepts), _cell(column["default"]), rule])
    lines += _table(["Column", "Caption", "Key", "Type", "Presence", "Unit", "Sign", "Accepts", "Default",
                     "Cell rule"], rows)
    caption = {column["field"]: _cell(column["caption"]) for column in sheet["columns"]}
    lines.append("Rules, in the order the run applies them; `Field` is the caption the `Log` shows:\n")
    lines += _table(["Code", "Level", "Field", "When", "Effect", "Message"], [
        [_code(rule["code"]), rule["level"], ", ".join(caption[field] for field in rule["fields"]),
         _cell(rule["when"]), EFFECT_TEXT[rule["effect"]], "<br>".join(_code(text) for text in rule["messages"])]
        for rule in sheet["rules"]])
    lines.append("Accepted as well:\n")
    lines += [f"- {accepted['what']}." for accepted in sheet["accepted"]]
    lines.append("")
    return lines


def _stop_rows(rules: list[dict[str, Any]], raised_by: bool) -> list[list[str]]:
    rows = []
    for rule in rules:
        when = f"{rule['when']}. {rule['guard']}" if "guard" in rule else rule["when"]
        rows.append(([_code(rule["procedure"])] if raised_by else [])
                    + [_cell(when), "<br>".join(_code(text) for text in rule["messages"])])
    return rows


def _render_parameter_table(table: dict[str, Any]) -> list[str]:
    lines = [f"### `{table['sheet']}` `[{table['table']}]`: {table['title']}\n",
             f"{KIND_TEXT[table['kind']]}, read by `{table['procedure']}`. {table['rows']}.\n"]
    rows = []
    for position, column in enumerate(table["columns"]):
        last = table["kind"] == "matrix" and position == len(table["columns"]) - 1
        letter = _letter(FIRST_COLUMN + position)
        rows.append([f"{letter} onward" if last else letter, _cell(column["caption"]),
                     PARAMETER_TYPE_TEXT[column["type"]], _cell(column["unit"]), _cell(column["accepts"])])
    lines += _table(["Column", "Caption", "Type", "Unit", "Accepts"], rows)
    if table["keys"]:
        ruled = any("validation" in key for key in table["keys"])
        header = ["Key", "Type", "Unit", "Row", "Default", "Accepts"] + (["Cell rule"] if ruled else [])
        rows = []
        for key in table["keys"]:
            validation = key.get("validation", {"kind": "none", "alert": ""})
            rows.append([_code(key["key"]), PARAMETER_TYPE_TEXT[key["type"]], _cell(key["unit"]),
                         "Required" if key["required"] else "Optional", _cell(key["default"]), _cell(key["accepts"])]
                        + ([CELL_RULE[(validation["kind"], validation["alert"])]] if ruled else []))
        lines += _table(header, rows)
    if table["rules"]:
        lines.append("Stops the run:\n")
        lines += _table(["When", "Message"], _stop_rows(table["rules"], raised_by=False))
    if table["accepted"]:
        lines += ["Accepted as well:\n"] + [f"- {item['what']}." for item in table["accepted"]] + [""]
    return lines


def _render_parameters(data: dict[str, Any]) -> list[str]:
    parameters = data["parameters"]
    lines = [PARAMETERS + "The procedures that read every table raise these.\n"]
    lines += _table(["Raised by", "When", "Message"], _stop_rows(parameters["stops"], raised_by=True))
    for table in parameters["tables"]:
        lines += _render_parameter_table(table)
    lines += ["### Other messages that stop the run\n",
              "They do not come from a table of settings or parameters. `RUN-FAILED` shows them in the same way.\n"]
    lines += _table(["Raised by", "When", "Message"], _stop_rows(parameters["other_stops"], raised_by=True))
    return lines


def parameter_counts(data: dict[str, Any]) -> dict[str, int]:
    """How many tables, rules that stop the run and examples of each kind the contracts have."""
    parameters = data["parameters"]
    rules = parameters["stops"] + [rule for table in parameters["tables"] for rule in table["rules"]]
    return {"tables": len(parameters["tables"]), "rules": len(rules),
            "cases": sum(len(rule["cases"]) for rule in rules),
            "accepted": sum(len(table["accepted"]) for table in parameters["tables"])}


def _render_output(output: dict[str, Any]) -> list[str]:
    lines = [f"### `{output['sheet']}`: {output['title']}\n", f"Written by `{output['procedure']}`.\n"]
    for table in output["tables"]:
        if len(output["tables"]) > 1:
            lines.append(f"**{table['name']}**, from column {table['first_column']}.\n")
        first = ord(table["first_column"]) - ord("A") + 1
        if table["columns"]:
            lines += _table(["Column", "Caption", "Key", "Type", "Unit", "Meaning", "Blank"], [
                [_letter(first + position), _cell(column["caption"]), _code(column["field"]),
                 TYPE_TEXT[column["type"]], _cell(column["unit"]), _cell(column["meaning"]), _cell(column["blank"])]
                for position, column in enumerate(table["columns"])])
        lines.append(f"{table['rows']}.\n")
        if table["items"]:
            lines += _table(["Row", "Type", "Unit", "Meaning"], [
                [_code(item["key"]), TYPE_TEXT[item["type"]], _cell(item["unit"]), _cell(item["meaning"])]
                for item in table["items"]])
    return lines


def _render_codes(data: dict[str, Any]) -> list[str]:
    index: dict[str, dict[str, Any]] = {}
    for sheet in data["inputs"]:
        for rule in sheet["rules"]:
            entry = index.setdefault(rule["code"], {"level": rule["level"], "sheets": [], "effect": rule["effect"]})
            entry["sheets"].append(sheet["sheet"])
    lines = ["## Log codes\n",
             "Every code the run writes to `Code` on the `Log`. The rule of a code is in the table of each sheet it "
             "names.\n"]
    lines += _table(["Code", "Level", "Effect", "Sheets"], [
        [_code(code), entry["level"], EFFECT_TEXT[entry["effect"]], ", ".join(_code(name) for name in entry["sheets"])]
        for code, entry in sorted(index.items())])
    lines.append("### Lines of the run\n")
    lines += _table(["Code", "Level", "Source", "When", "Message"], [
        [_code(line["code"]), line["level"], _cell(line["source"]), _cell(line["when"]),
         "<br>".join(_code(text) for text in line["messages"])] for line in data["run_findings"]])
    return lines


def _render_empty(data: dict[str, Any]) -> list[str]:
    note, failed = data["empty"]["no_results"], data["empty"]["failed"].strip()
    return [
        "## Empty and failed states\n",
        f"- **A new workbook and Clear outputs.** Every output sheet keeps its headers and shows `{note}` in its "
        "first data row.",
        "- **A run** clears the outputs first. A run that reaches the end writes every output above, also when rows "
        "were rejected.",
        f"- **A run that stops** shows `{failed}` and the error on `Results`, and `{note}` on `Out_Summary`, "
        "`Out_RiskClass`, `Out_Buckets` and `Out_DRC`. The `Log` keeps its lines; the last one is `RUN-FAILED`.",
        "- **Validate inputs** rewrites the `Log` and leaves the other outputs as they are.",
        "- **The state of the outputs.** `Results` I1 and `Out_Summary` E1 show `Outputs: CURRENT` after a run that "
        "reaches the end, `Outputs: OUT OF DATE` once an input row, a setting or a parameter that the run reads "
        "differs from that run, and `Outputs: NONE` with no result (#596). Validate inputs, Load sample data, Reset "
        "parameters, Export results, opening the workbook and showing `Results`, `Out_Summary` or `Cover` update it, "
        "and Export results asks before it exports outputs that are out of date.",
        "",
    ]


def _render_import(csv_contract: dict[str, Any]) -> list[str]:
    lines = ["## CSV import\n",
             "The input sheets can also be filled from CSV files, one file per input sheet, in three steps: a file "
             "is read and staged on the `Import_` sheet of its kind, the staged rows are validated, and only "
             "validated rows are committed to the input sheets (#526, #527, #528). A run reads the input sheets "
             "alone, so the contracts above apply to committed rows as to typed rows. The format of the files is "
             "in [docs/csv/CSV_CONTRACT.md](csv/CSV_CONTRACT.md) and `docs/csv/contract.json`, generated from this "
             "contract; `docs/csv/templates` holds the blank template of each kind and `docs/csv/examples` the "
             "sample portfolio as files (#529).\n",
             "### Entry points\n"]
    lines += _table(["Step", "In the workbook", "Without a dialog (`M_Main`)", "What it writes"], [
        [step, command, _code(f"{procedure}{arguments}"), writes]
        for step, command, procedure, arguments, writes in IMPORT_ENTRIES])
    lines += ["A procedure without a dialog returns its outcome as one line, `RESULT=...`, which "
              "[docs/csv/CSV_CONTRACT.md](csv/CSV_CONTRACT.md) lists.\n",
              "### Findings of a CSV file\n",
              "What the reader finds in a file, as `CODE|line|record|column`. A **structural** finding means that "
              "the file cannot be read: nothing is staged. A value finding is about one field or one record: the "
              "other records are still read and staged, and the import lists the finding. The validation of the "
              "staged rows finds it again, then applies the rules of the run, with the codes of the tables "
              "above.\n"]
    lines += _table(["Code", "Structural", "Message"], [
        [_code(code), "Yes" if error["structural"] else "No", _code(error["message"])]
        for code, error in csv_contract["errors"].items()])
    lines.append("### Failures of the import\n")
    lines += _table(["When", "Message"], [
        [_cell(failure["when"]), _code(failure["message"])] for failure in csv_contract["failures"]])
    return lines


def render(data: dict[str, Any]) -> str:
    """docs/contracts.md for the contracts."""
    rules = sum(len(sheet["rules"]) for sheet in data["inputs"])
    cases = sum(len(rule["cases"]) for sheet in data["inputs"] for rule in sheet["rules"])
    accepted = sum(len(sheet["accepted"]) for sheet in data["inputs"])
    counts = parameter_counts(data)
    lines = [PREFACE,
             f"The contracts cover {len(data['inputs'])} input sheets with {rules} rules, {cases} example rows "
             f"that break them and {accepted} examples of accepted rows; {counts['tables']} tables of settings and "
             f"parameters with {counts['rules']} rules that stop the run, {counts['cases']} examples that break "
             f"them and {counts['accepted']} accepted shapes; and {len(data['outputs'])} output sheets.\n",
             "## Inputs\n"]
    for sheet in data["inputs"]:
        lines += _render_input(sheet)
    lines += _render_parameters(data)
    lines.append("## Outputs\n")
    for output in data["outputs"]:
        lines += _render_output(output)
    lines += _render_codes(data)
    lines += _render_import(json.loads((ROOT / CSV_CONTRACT).read_text(encoding="utf-8")))
    lines += _render_empty(data)
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    arguments = sys.argv[1:] if argv is None else argv
    if arguments not in ([], ["--write"]):
        print(__doc__)
        return 2
    try:
        data = load(ROOT)
    except (OSError, ValueError) as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    errors = validate(data, known_facts(ROOT))
    if errors:
        print("\n".join(f"FAIL: {CONTRACTS}: {error}" for error in errors), file=sys.stderr)
        return 1
    document = ROOT / DOCUMENT
    text = render(data)
    if arguments:
        document.write_text(text, encoding="utf-8", newline="\n")
    elif not document.is_file() or document.read_text(encoding="utf-8") != text:
        print(f"FAIL: {DOCUMENT} does not match {CONTRACTS}; run python tools/contracts.py --write", file=sys.stderr)
        return 1
    rules = sum(len(sheet["rules"]) for sheet in data["inputs"])
    counts = parameter_counts(data)
    print(f"PASS: contracts ({len(data['inputs'])} input sheets, {rules} rules, {counts['tables']} tables of settings "
          f"and parameters, {counts['rules']} rules that stop the run, {len(data['outputs'])} outputs)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
