"""Write the two generated VBA modules of the CSV reader (#525).

src/modules/CORE_CsvSchema.bas holds the CSV format of docs/csv/contract.json
for the reader of the workbook, CORE_CsvReader: the limits, the files with
their columns, and the findings with their messages. The workbook cannot read
JSON, so the format reaches it as code, and this tool keeps the two the same.

tests/modules/TEST_CsvData.bas holds the cases of tests/csv/cases.json for the
test of that reader, TEST_Csv: the bytes of each file and, for the file as
written, with a byte order mark and with CRLF line ends, what the reference
reader of tools/csv_contract.py finds in it. The expected findings come from
the reference reader, never from the VBA under test.

Usage:
    python3 tools/build_csv_modules.py          # rewrite the two modules
    python3 tools/build_csv_modules.py --check  # exit 1 if one is stale
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tools"))

import csv_contract  # noqa: E402

SCHEMA = REPO_ROOT / "src" / "modules" / "CORE_CsvSchema.bas"
DATA = REPO_ROOT / "tests" / "modules" / "TEST_CsvData.bas"
CASES = REPO_ROOT / "tests" / "csv" / "cases.json"

UPDATED = "2026-12-14"  # the date of the last change to the layout of the modules
AUTHOR = "Daniele Penza"  # the person responsible for the generated procedures
RULE = "'" + "-" * 79
EQUALS = "'" + "=" * 79
SEPARATOR = "|"         # between the items of a list held in one text
TYPE_LETTERS = {"text": "T", "number": "N", "code": "C"}
VARIANTS = (("as written", 0), ("with a byte order mark", 1), ("with CRLF line ends", 2))
HASH_START = 7
HASH_FACTOR = 31
HASH_MODULUS = 1000003
CHUNK = 160             # characters of a long text on one line of code
PART_SIZE = 12000       # characters of code in one procedure of cases, which Excel limits to 64 KB compiled


# ------------------------------------------------------------------ layout


def _fields(pairs: list[tuple[str, list[str]]], procedure: bool = False) -> list[str]:
    """The documentation fields of the house style, UPDATED last, after AUTHOR in a procedure header."""
    lines: list[str] = []
    author = [("AUTHOR", [AUTHOR])] if procedure else []
    for label, text in [*pairs, *author, ("UPDATED", [UPDATED])]:
        lines.append("' " + label)
        lines += ["'   " + line if line else "'" for line in text]
        lines.append("'")
    return lines[:-1]


def _centered(title: str) -> str:
    return "'" + " " * ((79 - len(title)) // 2) + title


def _group(title: str) -> list[str]:
    """The banner that opens a group of procedures."""
    return ["", "'", RULE, "'", _centered(title), "'", RULE, "'", ""]


def _procedure(signature: str, title: str, pairs: list[tuple[str, list[str]]], body: list[str]) -> list[str]:
    """One procedure with its banner, documentation block and body."""
    kind = "Function" if " Function " in f" {signature} " else "Sub"
    return [signature, "", "'", RULE, _centered(title), RULE, *_fields(pairs, procedure=True), RULE, "", *body, "", f"End {kind}"]


def _declarations(rows: list[tuple[str, str, str]]) -> list[str]:
    """One group of declarations, (name part, As part, comment), with As and the comments each in one
    column, on a multiple of 4."""
    def column(width: int) -> int:
        return -(-(width + 1) // 4) * 4
    names = [f"    {name}" for name, _, _ in rows]
    as_column = column(max(len(name) for name in names))
    codes = [name.ljust(as_column) + kind for name, (_, kind, _) in zip(names, rows)]
    comment_column = column(max(len(code) for code in codes))
    return [code.ljust(comment_column) + "'" + comment for code, (_, _, comment) in zip(codes, rows)]


def _section(title: str) -> list[str]:
    return [RULE, f"' {title}", RULE]


def vba_text(value: str) -> str:
    """A VBA string literal, vbNullString for an empty text; the modules are ASCII, so the text must be."""
    if not value.isascii() or any(ord(ch) < 32 for ch in value):
        raise ValueError(f"not a printable ASCII text: {value!r}")
    if not value:
        return "vbNullString"
    return '"' + value.replace('"', '""') + '"'


def _text_file(lines: list[str]) -> str:
    return "\r\n".join(lines) + "\r\n"


# ------------------------------------------------------------------ CORE_CsvSchema


def _select(name: str, subject: str, comment: str, branches: list[tuple[str, str]], otherwise: str) -> list[str]:
    """A RETURN VALUE section that selects the value by a text."""
    lines = [*_section("RETURN VALUE"), f"    '{comment}", f"        Select Case {subject}"]
    for value, result in branches:
        lines += [f"            Case {vba_text(value)}", f"                {name} = {result}"]
    lines += ["            Case Else", f"                {name} = {otherwise}", "        End Select"]
    return lines


def _data_function(name: str, parameters: str, kind: str, title: str, purpose: list[str], inputs: list[str],
                   returns: list[str], body: list[str]) -> list[str]:
    return _procedure(f"Public Function {name}({parameters}) As {kind}", title, [
        ("PURPOSE", purpose),
        ("WHY THIS EXISTS", ["The reader takes the format from this module, which the generator writes from the",
                             "format of the CSV files."]),
        ("INPUTS", inputs),
        ("RETURNS", returns),
        ("BEHAVIOR", ["Returns a literal written by the generator."]),
        ("ERROR POLICY", ["None"]),
        ("DEPENDENCIES", ["None"]),
        ("NOTES", ["Generated: do not edit by hand."]),
    ], body)


def _check_names(contract: dict[str, Any]) -> None:
    """The texts the module joins into lists must not hold the separator."""
    for item in contract["files"]:
        names = [item["kind"], item["sheet"], *(column["name"] for column in item["columns"])]
        names += [value for column in item["columns"] for value in column.get("allowed", [])]
        for name in names:
            if not name or SEPARATOR in name or name != name.strip():
                raise ValueError(f"{name!r} cannot be held in a list separated by {SEPARATOR!r}")
    for code, error in contract["errors"].items():
        if re.sub(r"\{[a-z_]+\}", "", error["message"]).count("{") or "}}" in error["message"]:
            raise ValueError(f"the message of {code} holds a brace that is not a field")


def render_schema(contract: dict[str, Any]) -> str:
    _check_names(contract)
    files = contract["files"]
    form = contract["format"]
    kind_input = ["kind", "  Kind of file, as in CsvKinds"]
    code_input = ["code", "  Code of the finding"]
    allowed = [(f"{item['kind']}{SEPARATOR}{column['name']}", vba_text(SEPARATOR.join(column["allowed"])))
               for item in files for column in item["columns"] if "allowed" in column]
    header = [
        'Attribute VB_Name = "CORE_CsvSchema"', "", "Option Explicit", "Option Private Module", "",
        "'", RULE, "' MODULE: CORE_CsvSchema", RULE,
        *_fields([
            ("PURPOSE", [
                "Holds the format of the six CSV input files for the reader of the workbook: the limits,",
                "the files with their columns, and the findings with their messages.",
            ]),
            ("WHY THIS EXISTS", [
                "The format is written once, in docs/csv/contract.json; the workbook cannot read that",
                "file, so the format reaches it as this module.",
            ]),
            ("INPUTS", ["None at module level"]),
            ("RETURNS", ["Nothing at module level"]),
            ("BEHAVIOR", ["Each public function returns one part of the format; the module changes no state."]),
            ("ERROR POLICY", ["None: data only. A kind or a code the format does not have gives an empty text."]),
            ("DEPENDENCIES", ["None."]),
            ("NOTES", [
                "GENERATED by tools/build_csv_modules.py from docs/csv/contract.json; do not edit by",
                "hand. The repository check fails when the module and the format differ.",
                "",
                f"A list is one text with its items separated by {SEPARATOR}.",
                "",
                "The module also runs in LibreOffice Calc with VBA support for the automated tests. It",
                "needs no references beyond the defaults.",
            ]),
            ("PUBLIC SURFACE", [
                "CSV_MAX_BYTES, CSV_MAX_RECORDS, CSV_MAX_TEXT_LENGTH, CSV_MAX_DIGITS, CSV_DELIMITER,",
                "CSV_QUOTE, CSV_FORMULA_PREFIXES, CSV_LIST_SEPARATOR, CSV_KINDS; CsvSheetName,",
                "CsvColumnNames, CsvColumnTypes, CsvColumnRequired, CsvAllowedValues; CsvErrorMessage,",
                "CsvErrorIsStructural.",
            ]),
            ("STATE OWNERSHIP", ["None."]),
        ]),
        RULE, "",
        *_section("PUBLIC CONSTANTS"),
        *_declarations([
            ("Public Const CSV_MAX_BYTES", f"As Long = {form['max_bytes']}", "Largest file, in bytes"),
            ("Public Const CSV_MAX_RECORDS", f"As Long = {form['max_records']}", "Most records after the header"),
            ("Public Const CSV_MAX_TEXT_LENGTH", f"As Long = {form['max_text_length']}",
             "Longest value, in UTF-16 code units"),
            ("Public Const CSV_MAX_DIGITS", f"As Long = {form['max_digits']}", "Most significant digits of a number"),
            ("Public Const CSV_DELIMITER", f"As String = {vba_text(form['delimiter'])}", "Between two fields"),
            ("Public Const CSV_QUOTE", f"As String = {vba_text(form['quote'])}", "Around a quoted field"),
            ("Public Const CSV_FORMULA_PREFIXES", f"As String = {vba_text(''.join(form['formula_prefixes']))}",
             "First characters a text cannot have"),
            ("Public Const CSV_LIST_SEPARATOR", f"As String = {vba_text(SEPARATOR)}",
             "Between the items of a list of this module"),
            ("Public Const CSV_KINDS", f"As String = {vba_text(SEPARATOR.join(i['kind'] for i in files))}",
             "Kinds of file, in the order of the workbook"),
        ]),
    ]
    procedures = [
        _data_function(
            "CsvSheetName", "ByVal kind As String", "String", "RETURN THE SHEET OF A KIND",
            ["Returns the input sheet that the files of a kind fill."], kind_input,
            ["The name of the sheet, or an empty text for an unknown kind."],
            _select("CsvSheetName", "kind", "Return the input sheet of the kind",
                    [(item["kind"], vba_text(item["sheet"])) for item in files], "vbNullString")),
        _data_function(
            "CsvColumnNames", "ByVal kind As String", "String", "RETURN THE COLUMNS OF A KIND",
            ["Returns the columns of the files of a kind, in the order of the input sheet."], kind_input,
            ["The names as a list, or an empty text for an unknown kind."],
            _select("CsvColumnNames", "kind", "Return the column names of the kind",
                    [(item["kind"], vba_text(SEPARATOR.join(c["name"] for c in item["columns"]))) for item in files],
                    "vbNullString")),
        _data_function(
            "CsvColumnTypes", "ByVal kind As String", "String", "RETURN THE COLUMN TYPES OF A KIND",
            ["Returns the type of each column of a kind: T for a text, N for a number, C for a code",
             "of a fixed list."], kind_input,
            ["One letter per column, in the order of CsvColumnNames, or an empty text."],
            _select("CsvColumnTypes", "kind", "Return one type letter per column of the kind",
                    [(item["kind"], vba_text("".join(TYPE_LETTERS[c["type"]] for c in item["columns"])))
                     for item in files], "vbNullString")),
        _data_function(
            "CsvColumnRequired", "ByVal kind As String", "String", "RETURN THE REQUIRED COLUMNS OF A KIND",
            ["Returns, for each column of a kind, whether every record needs a value: Y or N."], kind_input,
            ["One letter per column, in the order of CsvColumnNames, or an empty text."],
            _select("CsvColumnRequired", "kind", "Return one letter per column of the kind",
                    [(item["kind"], vba_text("".join("Y" if c["required"] else "N" for c in item["columns"])))
                     for item in files], "vbNullString")),
        _data_function(
            "CsvAllowedValues", "ByVal kind As String, ByVal columnName As String", "String",
            "RETURN THE VALUES OF A CODE COLUMN",
            ["Returns the values a code column of a kind admits."],
            [*kind_input, "", "columnName", "  Name of the column, as in CsvColumnNames"],
            ["The values as a list, or an empty text when the column is not a code of the kind."],
            _select("CsvAllowedValues", "kind & CSV_LIST_SEPARATOR & columnName",
                    "Return the values of the code column", allowed, "vbNullString")),
        _data_function(
            "CsvErrorMessage", "ByVal code As String", "String", "RETURN THE MESSAGE OF A FINDING",
            ["Returns the message of a finding, with a name in braces where the reader puts a value."],
            code_input, ["The message, or an empty text for an unknown code."],
            _select("CsvErrorMessage", "code", "Return the message of the code",
                    [(code, vba_text(error["message"])) for code, error in contract["errors"].items()],
                    "vbNullString")),
        _data_function(
            "CsvErrorIsStructural", "ByVal code As String", "Boolean", "TELL A STRUCTURAL FINDING",
            ["Tells whether a finding is structural: the file cannot be staged."], code_input,
            ["True for a structural finding; False for a finding of one value or an unknown code."],
            _select("CsvErrorIsStructural", "code", "Return whether the code is structural",
                    [(code, "True" if error["structural"] else "False") for code, error in contract["errors"].items()],
                    "False")),
    ]
    lines = [*header, "", *_group("PUBLIC DATA")]
    for index, procedure in enumerate(procedures):
        if index:
            lines.append("")
        lines += procedure
    return _text_file(lines)


# ------------------------------------------------------------------ TEST_CsvData


def utf16_units(text: str) -> list[int]:
    data = text.encode("utf-16-le")
    return [int.from_bytes(data[index:index + 2], "little") for index in range(0, len(data), 2)]


def _feed(value: int, item: int) -> int:
    return (value * HASH_FACTOR + item) % HASH_MODULUS


def _feed_text(value: int, text: str) -> int:
    units = utf16_units(text)
    value = _feed(value, len(units))
    for unit in units:
        value = _feed(value, unit + 1)
    return value


def values_hash(result: csv_contract.ReadResult) -> int:
    """A number that changes with any value or line of the kept records; TEST_Csv computes the same."""
    value = HASH_START
    for line, record in zip(result.lines, result.records, strict=True):
        value = _feed(value, line)
        for item in record:
            value = _feed_text(value, item)
    return value


def messages_hash(result: csv_contract.ReadResult) -> int:
    """A number that changes with any message of the findings; TEST_Csv computes the same."""
    value = HASH_START
    for finding in result.findings:
        value = _feed_text(value, finding.message)
    return value


def case_bytes(case: dict[str, Any]) -> bytes:
    return bytes.fromhex(case["hex"]) if "hex" in case else case["text"].encode("utf-8")


def variant_bytes(data: bytes, code: int) -> bytes:
    if code == 1:
        return b"\xef\xbb\xbf" + data
    if code == 2:
        return data.replace(b"\n", b"\r\n")
    return data


def case_variants(case: dict[str, Any]) -> list[tuple[str, int]]:
    return list(VARIANTS) if case.get("variants", True) else [VARIANTS[0]]


def _assign(name: str, text: str) -> list[str]:
    """Statements that put a long text into a variable, a piece per line."""
    pieces = [text[index:index + CHUNK] for index in range(0, len(text), CHUNK)] or [""]
    lines = [f"        {name} = {vba_text(pieces[0])}"]
    lines += [f"        {name} = {name} & {vba_text(piece)}" for piece in pieces[1:]]
    return lines


def _assign_lines(name: str, items: list[str]) -> list[str]:
    """Statements that put texts into a variable, one per line of the text."""
    if not items:
        return [f"        {name} = vbNullString"]
    lines = [f"        {name} = {vba_text(items[0])}"]
    lines += [f"        {name} = {name} & vbLf & {vba_text(item)}" for item in items[1:]]
    return lines


def _case_lines(case: dict[str, Any], contract: dict[str, Any]) -> list[str]:
    """The statements that add one case to the collection."""
    data = case_bytes(case)
    lines = [f"    'Case {case['name']}", *_assign("FileBytes", data.hex().upper())]
    names = []
    for index, (label, code) in enumerate(case_variants(case), start=1):
        result = csv_contract.read_bytes(variant_bytes(data, code), case["kind"], contract,
                                         max_bytes=case.get("max_bytes"), max_records=case.get("max_records"))
        found = [finding.text() for finding in result.findings]
        if found != case["expected"]:
            raise ValueError(f"{case['name']} ({label}): the reference reader finds {found}")
        if "first_record" in case and result.records[0] != case["first_record"]:
            raise ValueError(f"{case['name']} ({label}): the first record is {result.records[0]}")
        lines += _assign_lines("Expected", found)
        names.append(f"Variant{index}")
        lines.append(f"        Variant{index} = Array({code}, Expected, {result.accepted}, {result.readable}, "
                     f"{len(result.records)}, {values_hash(result)}, {messages_hash(result)})")
    first = ",".join("".join(f"{unit:04X}" for unit in utf16_units(value)) for value in case.get("first_record", []))
    lines += _assign("FirstRecord", first)
    lines.append(f"        Items.Add Array({vba_text(case['name'])}, {vba_text(case['kind'])}, "
                 f"{case.get('max_bytes', -1)}, {case.get('max_records', -1)}, FileBytes, FirstRecord, "
                 f"Array({', '.join(names)}))")
    return lines


def _parts(cases: list[dict[str, Any]], contract: dict[str, Any]) -> list[list[str]]:
    """The statements of the cases, split so that no procedure is too large for Excel."""
    parts: list[list[str]] = [[]]
    size = 0
    for case in cases:
        lines = _case_lines(case, contract)
        length = sum(len(line) for line in lines)
        if parts[-1] and size + length > PART_SIZE:
            parts.append([])
            size = 0
        parts[-1] += lines
        size += length
    return parts


def _part_procedure(number: int, lines: list[str]) -> list[str]:
    name = f"AddCsvCases{number}"
    return _procedure(f"Private Sub {name}(ByVal Items As Collection)", f"ADD THE CASES, PART {number}", [
        ("PURPOSE", [f"Adds part {number} of the cases to the collection."]),
        ("WHY THIS EXISTS", ["Excel limits the size of a procedure, so the cases are split into parts."]),
        ("INPUTS", ["Items", "  Receives one Array per case, in the form CsvCases describes"]),
        ("RETURNS", ["Nothing"]),
        ("BEHAVIOR", ["Builds the data from literals written by the generator."]),
        ("ERROR POLICY", ["None"]),
        ("DEPENDENCIES", ["None"]),
        ("NOTES", ["Generated: do not edit by hand."]),
    ], [
        *_section("DECLARE"),
        f'    Const PROC_NAME             As String = "TEST_CsvData.{name}"',
        "",
        "    Dim FileBytes               As String   'Bytes of the file, two hexadecimal digits each",
        "    Dim Expected                As String   'Findings of a variant, one per line",
        "    Dim FirstRecord             As String   'Values of the first record, or an empty text",
        "    Dim Variant1                As Variant  'The file as written",
        "    Dim Variant2                As Variant  'The file with a byte order mark",
        "    Dim Variant3                As Variant  'The file with CRLF line ends",
        "",
        *_section("BUILD THE DATA"),
        *lines,
    ])


def render_data(contract: dict[str, Any], cases: list[dict[str, Any]]) -> str:
    parts = _parts(cases, contract)
    checks = sum(len(case_variants(case)) for case in cases)
    header = [
        'Attribute VB_Name = "TEST_CsvData"', "", "Option Explicit", "",
        "'", EQUALS, "' MODULE: TEST_CsvData", RULE,
        *_fields([
            ("PURPOSE", [
                "Holds the cases of the CSV reader for TEST_Csv: the bytes of each file and, for the file",
                "as written, with a byte order mark and with CRLF line ends, what the reference reader",
                "finds in it.",
            ]),
            ("WHY THIS EXISTS", [
                "The reader of the workbook and the reference reader must find the same in every file;",
                "the expected findings must not come from the VBA under test, so the reference reader",
                "computes them and this module carries them.",
            ]),
            ("INPUTS", ["None at module level"]),
            ("RETURNS", ["Nothing at module level"]),
            ("BEHAVIOR", ["CsvCases returns the cases; the module changes no workbook state."]),
            ("ERROR POLICY", ["None: data only."]),
            ("DEPENDENCIES", ["None."]),
            ("NOTES", [
                "GENERATED by tools/build_csv_modules.py from tests/csv/cases.json and the reference",
                "reader of tools/csv_contract.py; do not edit by hand.",
                "",
                "Development build only: tools/Build-Workbook.ps1 -Production leaves this module out.",
                "",
                "The module also runs in LibreOffice Calc with VBA support for the automated tests. It",
                "needs no references beyond the defaults.",
            ]),
            ("PUBLIC SURFACE", [
                "CSV_CASE_CHECKS: the files the cases hold, counting each variant.",
                "CSV_HASH_START, CSV_HASH_FACTOR, CSV_HASH_MODULUS: the numbers of the checksum of the",
                "  values and of the messages.",
                "CsvCases: one Array per case: name, kind, limit in bytes and limit in records (-1 for",
                "  the limit of the format), bytes of the file as hexadecimal digits, values of the first",
                "  record as UTF-16 code units in hexadecimal digits separated by commas (empty when the",
                "  case does not give them), and an Array of variants. A variant is Array(0 as written, 1",
                "  with a byte order mark or 2 with CRLF line ends; findings, one CODE|line|record|column",
                "  per line; accepted; readable; records kept; checksum of the values; checksum of the",
                "  messages).",
            ]),
            ("STATE OWNERSHIP", ["None."]),
        ]),
        EQUALS, "",
        *_section("PUBLIC CONSTANTS"),
        f"    Public Const CSV_CASE_CHECKS    As Long = {checks}       'Files of the cases, counting each variant",
        f"    Public Const CSV_HASH_START     As Long = {HASH_START}         'Checksum before the first item",
        f"    Public Const CSV_HASH_FACTOR    As Long = {HASH_FACTOR}        'Factor of the checksum",
        f"    Public Const CSV_HASH_MODULUS   As Long = {HASH_MODULUS}   'Modulus of the checksum",
    ]
    cases_procedure = _procedure("Public Function CsvCases() As Collection", "RETURN THE CASES", [
        ("PURPOSE", ["Returns the cases of the CSV reader."]),
        ("WHY THIS EXISTS", ["TEST_Csv reads every case through the reader and compares what it finds."]),
        ("INPUTS", ["None"]),
        ("RETURNS", ["One Array per case, in the form the module header describes."]),
        ("BEHAVIOR", ["Collects the parts of the cases in the order of tests/csv/cases.json."]),
        ("ERROR POLICY", ["None"]),
        ("DEPENDENCIES", [", ".join(f"AddCsvCases{number}" for number in range(1, len(parts) + 1))]),
        ("NOTES", ["Generated: do not edit by hand."]),
    ], [
        *_section("DECLARE"),
        '    Const PROC_NAME             As String = "TEST_CsvData.CsvCases"',
        "",
        "    Dim Items                   As New Collection   'The cases, one Array per entry",
        "",
        *_section("BUILD THE DATA"),
        "    'Add the cases of every part",
        *(f"        AddCsvCases{number} Items" for number in range(1, len(parts) + 1)),
        "",
        *_section("RETURN VALUE"),
        "    'Return the collection",
        "        Set CsvCases = Items",
    ])
    lines = [*header, "", *_group("PUBLIC DATA"), *cases_procedure, *_group("PRIVATE DATA")]
    for number, part in enumerate(parts, start=1):
        if number > 1:
            lines.append("")
        lines += _part_procedure(number, part)
    return _text_file(lines)


# ------------------------------------------------------------------ command


def rendered() -> dict[Path, str]:
    contract = csv_contract.load_contract()
    cases = json.loads(CASES.read_text(encoding="utf-8"))["cases"]
    return {SCHEMA: render_schema(contract), DATA: render_data(contract, cases)}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true", help="exit 1 if a module is stale")
    args = parser.parse_args(argv)
    stale = 0
    for path, text in rendered().items():
        name = path.relative_to(REPO_ROOT).as_posix()
        current = path.read_bytes().decode("cp1252") if path.exists() else None
        if current == text:
            print(f"{name} is current")
        elif args.check:
            print(f"{name} is stale: run python3 tools/build_csv_modules.py", file=sys.stderr)
            stale += 1
        else:
            path.write_bytes(text.encode("cp1252"))
            print(f"wrote {name}")
    return 1 if stale else 0


if __name__ == "__main__":
    raise SystemExit(main())
