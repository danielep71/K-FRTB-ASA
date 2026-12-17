"""CSV format of the six input files, and a reference reader (#524).

The import of a portfolio from CSV files runs in three steps: a file is read
and staged as text, the staged rows are validated, and only validated rows are
committed to the input sheets. This module fixes the format of the files.

docs/csv/contract.json is generated from the input contracts of
docs/contracts.json, so the columns of a file are the columns of its input
sheet, in the same order and with the same keys. Run without arguments, the
module checks that the file is current; with --write it writes it.

docs/csv/templates holds the blank template of each kind, its header line
alone, as the CSV templates command of the workbook writes it, and
docs/csv/examples a filled example of each kind: the sample portfolio of the
input sheets of src/workbook/FRTB_Template.xlsx (#529). They are written and
checked with the contract.

read_bytes is the reference reader: it returns the findings of a file and the
raw text of its records. The VBA reader must return exactly the same findings.
It checks the form of every field (encoding, quoting, header, numbers, codes
of a fixed list, required values); the rules that need the parameters or the
other fields of a row (a bucket of a risk class, a vertex, a sub-type) belong
to the validation of the staged rows, with the codes the run logs.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import math
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
CONTRACTS = ROOT / "docs" / "contracts.json"
OUTPUT = ROOT / "docs" / "csv" / "contract.json"
TEMPLATE_BOOK = ROOT / "src" / "workbook" / "FRTB_Template.xlsx"
TEMPLATES = ROOT / "docs" / "csv" / "templates"
EXAMPLES = ROOT / "docs" / "csv" / "examples"
APP_NAME = "K-FRTB-ASA"
# The tables of the input sheets: the header in row 5 and the rows from row 6, from column C
SHEET_HEADER_ROW, SHEET_FIRST_COLUMN = 5, 3

# One file per input sheet, in the order of the workbook
FILES = (("Delta", "In_Delta"), ("Vega", "In_Vega"), ("Curvature", "In_Curvature"),
         ("DRC", "In_DRC"), ("DRC_SEC", "In_DRC_SEC"), ("RRAO", "In_RRAO"))

FORMAT: dict[str, Any] = {
    "encoding": "UTF-8, with or without a byte order mark",
    "delimiter": ";",
    "decimal_separator": ".",
    "quote": '"',
    "line_end": "CRLF or LF; the last line end is optional",
    "header": "one line, matched by name and case; every column exactly once, in any order",
    "max_bytes": 64 * 1024 * 1024,
    "max_records": 100_000,
    "max_text_length": 500,
    "max_digits": 15,
    "formula_prefixes": ["=", "+", "-", "@"],
}

# The finding codes: structural ones stop the file from being staged, the
# others leave its rows readable so they can be staged and corrected
ERRORS: dict[str, dict[str, Any]] = {
    "CSV-TOO-LARGE": {"structural": True, "message": "The file has {size} bytes; the limit is {limit}"},
    "CSV-ENCODING": {"structural": True, "message": "{detail}"},
    "CSV-SYNTAX": {"structural": True, "message": "{detail}"},
    "CSV-EMPTY": {"structural": True, "message": "The file has no header line"},
    "CSV-DELIMITER": {"structural": True,
                      "message": "The header is one field that holds a comma or a tab: the delimiter must be a semicolon"},
    "CSV-HEADER-DUPLICATE": {"structural": True, "message": "Column {column} appears more than once in the header"},
    "CSV-HEADER-UNKNOWN": {"structural": True, "message": "Column {column} is not a column of the {kind} file"},
    "CSV-HEADER-MISSING": {"structural": True, "message": "Column {column} is missing from the header"},
    "CSV-TOO-MANY-RECORDS": {"structural": True, "message": "The file has {count} records; the limit is {limit}"},
    "CSV-FIELD-COUNT": {"structural": True, "message": "The record has {count} fields; the header has {expected}"},
    "CSV-BLANK-RECORD": {"structural": False, "message": "The record is blank"},
    "CSV-CONTROL": {"structural": False, "message": "The value holds a control character, such as a line break"},
    "CSV-TOO-LONG": {"structural": False, "message": "The value has {length} characters; the limit is {limit}"},
    "CSV-REQUIRED": {"structural": False, "message": "A value is required"},
    "CSV-SPACES": {"structural": False, "message": "The value has spaces before or after it"},
    "CSV-FORMULA": {"structural": False, "message": "A text cannot start with =, +, - or @"},
    "CSV-NUMBER": {"structural": False,
                   "message": "'{value}' is not a number of the format: a point as decimal separator, "
                              "no thousands separator, no leading zero or plus sign, at most 15 significant digits"},
    "CSV-CODE": {"structural": False, "message": "'{value}' is not one of {allowed}"},
}

# What stops a read or a stage without a finding: the reader and the staging step of the workbook raise
# these messages
FAILURES: list[dict[str, str]] = [
    {"when": "The kind is not one of the files, with the same case",
     "message": "Unknown kind of CSV file '{kind}': the kinds are {kinds}"},
    {"when": "The file cannot be opened or read; the reason is the message of the system or the one below",
     "message": "Cannot read the file '{path}': {reason}"},
    {"when": "The read does not end at the size taken before it; it is a reason of the message above",
     "message": "the file does not end where its size says: it has 4 GiB or more, or it changed while it was read"},
    {"when": "The staging step is asked for a kind that is not the kind of the file read last, or for a file with a "
             "structural finding",
     "message": "No file of the kind {kind} is read: nothing can be staged"},
    {"when": "A value to stage is longer than a cell holds; nothing is written",
     "message": "The value of CSV line {line}, column {column}, has {length} characters: a cell holds at most {limit}"},
    {"when": "A staged cell does not read back as the text of the file; the rows of before are put back",
     "message": "{sheet} did not keep the value of CSV line {line}, column {column}, as the text of the file"},
    {"when": "A test asked the next write of a staging sheet to fail; the rows of before are put back",
     "message": "A test asked this write of a staging sheet to fail"},
    {"when": "A committed cell does not read back as the value written; every input sheet written is put back",
     "message": "{cell} does not read as it was written"},
    {"when": "A row below the committed rows still holds a value or a formula; every input sheet written is put back",
     "message": "{sheet}: a row below the committed rows still holds a value or a formula"},
    {"when": "A test asked the next commit to fail after its first write; the input sheet written is put back",
     "message": "A test asked this commit to fail after its first write"},
    {"when": "A test asked the read-back of the next commit to find a difference; every input sheet written is put "
             "back",
     "message": "A test asked the read-back of {sheet} to find a difference"},
    {"when": "A test asked the write-back of a failed commit to fail; the rollback field of the outcome says so",
     "message": "A test asked this write-back to fail"},
]

NUMBER_FORM = re.compile(r"-?(0|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?")


def csv_column(column: dict[str, Any]) -> dict[str, Any]:
    """The CSV form of one column of an input contract.

    A code of a fixed list (and a flag) is checked against the list; a code
    whose values depend on the risk class or on a parameter table is read as
    text here and checked by the validation of the staged rows, as are the
    values required only on some rows."""
    values = column.get("values") or {}
    kind = column["type"]
    if kind in {"code", "flag"} and "list" in values:
        csv_type, allowed = "code", list(values["list"])
    elif kind == "number":
        csv_type, allowed = "number", None
    else:
        csv_type, allowed = "text", None
    item: dict[str, Any] = {"name": column["field"], "sheet_header": column["caption"], "type": csv_type,
                            "required": column["presence"] == "Required"}
    if allowed is not None:
        item["allowed"] = allowed
    later = []
    if column["presence"] not in {"Required", "Optional"}:
        later.append(f"presence: {column['presence']}")
    if kind in {"code", "flag"} and "list" not in values and values:
        later.append("values: " + ("by risk class" if "by_risk_class" in values else values.get("table", "")))
    if kind == "number" and str(column.get("sign", "")).startswith("Zero or more"):
        later.append(f"sign: {column['sign']}")
    if later:
        item["validated_later"] = later
    return item


def build_contract(contracts: dict[str, Any]) -> dict[str, Any]:
    """docs/csv/contract.json from the input contracts."""
    by_sheet = {item["sheet"]: item for item in contracts["inputs"]}
    files = []
    for kind, sheet in FILES:
        columns = [csv_column(column) for column in by_sheet[sheet]["columns"]]
        files.append({"kind": kind, "sheet": sheet, "columns": columns})
    return {
        "generated_from": "docs/contracts.json by tools/csv_contract.py --write",
        "format": FORMAT,
        "files": files,
        "errors": ERRORS,
        "failures": FAILURES,
    }


def contract_text(contract: dict[str, Any]) -> str:
    return json.dumps(contract, indent=2, ensure_ascii=False) + "\n"


def load_contract() -> dict[str, Any]:
    contract: dict[str, Any] = json.loads(OUTPUT.read_text(encoding="utf-8"))
    return contract


# ------------------------------------------------------------------ reader


@dataclass(frozen=True)
class Finding:
    code: str
    line: int          # physical line of the file, 0 for the whole file
    record: int        # 0 for the header or the whole file, 1 for the first data record
    column: str        # CSV column name, empty when the finding is not about one field
    message: str

    def text(self) -> str:
        return f"{self.code}|{self.line}|{self.record}|{self.column}"


@dataclass
class ReadResult:
    kind: str
    accepted: bool = False
    readable: bool = False
    records: list[list[str]] = field(default_factory=list)   # raw text, in the column order of the sheet
    lines: list[int] = field(default_factory=list)           # physical line of each kept record
    findings: list[Finding] = field(default_factory=list)


class _SyntaxStop(Exception):
    def __init__(self, line: int, detail: str) -> None:
        super().__init__(detail)
        self.line = line
        self.detail = detail


def _message(code: str, **values: Any) -> str:
    return str(ERRORS[code]["message"]).format(**values)


def _bare_carriage_return(text: str, i: int) -> bool:
    """True when the character at i is a carriage return without a line feed."""
    return text[i] == "\r" and text[i + 1:i + 2] != "\n"


def _quoted_step(text: str, i: int, line: int, value: list[str]) -> tuple[int, int, bool]:
    """Read one character of a quoted field: the next index, the line and
    whether the field is closed."""
    ch = text[i]
    if ch == '"':
        if text[i + 1:i + 2] == '"':
            value.append('"')
            return i + 2, line, False
        return i + 1, line, True
    if _bare_carriage_return(text, i):
        raise _SyntaxStop(line, "A carriage return without a line feed")
    value.append(ch)
    return i + 1, line + (ch == "\n"), False


def _parse(text: str, keep: int) -> tuple[list[tuple[int, list[str]]], int]:
    """The first keep records of the text with the physical line each starts
    on, and the number of records of the whole text.

    Quoting as in RFC 4180: a quoted field may hold the delimiter, a doubled
    quote and line ends. A quote inside an unquoted field, text after a closing
    quote, a carriage return without a line feed, also inside a quoted field,
    and an unclosed quote stop the parse. Records after the first keep are
    parsed and counted but not kept, so a file of many short records cannot
    hold more than the record limit in memory."""
    records: list[tuple[int, list[str]]] = []
    count = 0
    fields: list[str] = []
    value: list[str] = []
    line = 1
    start = 1
    i = 0
    n = len(text)
    quoted = False        # inside a quoted field
    was_quoted = False    # the current field was quoted and is closed
    quote_line = 0
    while i < n:
        ch = text[i]
        if quoted:
            i, line, closed = _quoted_step(text, i, line, value)
            quoted, was_quoted = not closed, closed
            continue
        if ch == ";":
            fields.append("".join(value))
            value, was_quoted = [], False
            i += 1
            continue
        if _bare_carriage_return(text, i):
            raise _SyntaxStop(line, "A carriage return without a line feed")
        if ch == "\r":
            i += 1
            ch = "\n"
        if ch == "\n":
            fields.append("".join(value))
            count += 1
            if count <= keep:
                records.append((start, fields))
            fields, value, was_quoted = [], [], False
            line += 1
            start = line
            i += 1
            continue
        if was_quoted:
            raise _SyntaxStop(line, "Text after the closing quote of a field")
        if ch == '"':
            if value:
                raise _SyntaxStop(line, "A quote inside a field that does not start with a quote")
            quoted = True
            quote_line = line
            i += 1
            continue
        value.append(ch)
        i += 1
    if quoted:
        raise _SyntaxStop(quote_line, "A quoted field is not closed")
    if value or fields or was_quoted:
        fields.append("".join(value))
        count += 1
        if count <= keep:
            records.append((start, fields))
    return records, count


def _significant_digits(text: str) -> int:
    mantissa = re.split("[eE]", text.lstrip("-"))[0].replace(".", "").lstrip("0")
    return len(mantissa) or 1


def utf16_length(text: str) -> int:
    """The length of a text as VBA counts it, in UTF-16 code units."""
    return len(text.encode("utf-16-le")) // 2


def number_problem(text: str) -> bool:
    """True when the text is not a number of the format."""
    if not NUMBER_FORM.fullmatch(text) or _significant_digits(text) > FORMAT["max_digits"]:
        return True
    number = float(text)
    mantissa = re.split("[eE]", text)[0]
    if number == 0:
        # A mantissa with a digit above zero that reads as zero is below the smallest number
        return any(ch in "123456789" for ch in mantissa)
    return not math.isfinite(number) or not 1e-307 <= abs(number) <= 9.99e307


def _field_finding(column: dict[str, Any], value: str) -> tuple[str, dict[str, Any]] | None:
    """The first finding of one field, in the order of the format, or None."""
    if any(ord(ch) < 32 or ord(ch) == 127 for ch in value):
        return "CSV-CONTROL", {}
    length = utf16_length(value)
    if length > FORMAT["max_text_length"]:
        return "CSV-TOO-LONG", {"length": length, "limit": FORMAT["max_text_length"]}
    if value == "":
        return ("CSV-REQUIRED", {}) if column["required"] else None
    kind = column["type"]
    if kind == "text":
        return ("CSV-FORMULA", {}) if value[0] in FORMAT["formula_prefixes"] else None
    if value != value.strip(" "):
        return "CSV-SPACES", {}
    if kind == "number":
        return ("CSV-NUMBER", {"value": value}) if number_problem(value) else None
    if value not in column["allowed"]:
        return "CSV-CODE", {"value": value, "allowed": ", ".join(column["allowed"])}
    return None


def _sorted(findings: list[Finding], order: dict[str, int]) -> list[Finding]:
    return sorted(findings, key=lambda f: (f.record, f.line, order.get(f.column, 0), f.code))


def file_spec(contract: dict[str, Any], kind: str) -> dict[str, Any]:
    for item in contract["files"]:
        if item["kind"] == kind:
            return dict(item)
    raise KeyError(f"unknown CSV kind {kind!r}")


def _decode(data: bytes) -> tuple[str | None, Finding | None]:
    """The text of the file, or the finding that stops it before the parse."""
    body = data[3:] if data.startswith(b"\xef\xbb\xbf") else data
    try:
        text = body.decode("utf-8", errors="strict")
    except UnicodeDecodeError as error:
        line = body[:error.start].count(b"\n") + 1
        return None, _finding("CSV-ENCODING", line, detail="The file is not valid UTF-8")
    if text.startswith("\ufeff"):
        return None, _finding("CSV-ENCODING", 1, detail="The file starts with a second byte order mark")
    if "\x00" in text:
        line = text[:text.index("\x00")].count("\n") + 1
        return None, _finding("CSV-ENCODING", line, detail="The file holds a NUL character")
    return text, None


def _finding(code: str, line: int = 0, record: int = 0, where: str = "", **values: Any) -> Finding:
    """A finding at a line, a record and the column named by where; values fill its message."""
    return Finding(code, line, record, where, _message(code, **values))


def _header_findings(header: list[str], line: int, names: list[str], kind: str) -> list[Finding]:
    """The findings of the header line: duplicate, unknown and missing columns."""
    findings: list[Finding] = []
    seen: set[str] = set()
    for name in header:
        if name in seen:
            findings.append(_finding("CSV-HEADER-DUPLICATE", line, 0, name if name in names else "", column=name))
        elif name not in names:
            findings.append(_finding("CSV-HEADER-UNKNOWN", line, 0, "", column=name, kind=kind))
        seen.add(name)
    findings.extend(_finding("CSV-HEADER-MISSING", line, 0, name, column=name) for name in names if name not in seen)
    return findings


def _read_records(result: ReadResult, body: list[tuple[int, list[str]]], header: list[str],
                  columns: list[dict[str, Any]]) -> None:
    """Check every record and keep its values in the column order of the contract."""
    names = [column["name"] for column in columns]
    position = {name: header.index(name) for name in names}
    for number, (line, fields) in enumerate(body, start=1):
        if all(value == "" for value in fields):
            result.findings.append(_finding("CSV-BLANK-RECORD", line, number))
            continue
        if len(fields) != len(header):
            result.findings.append(_finding("CSV-FIELD-COUNT", line, number, count=len(fields), expected=len(header)))
            continue
        values = [fields[position[name]] for name in names]
        for column, value in zip(columns, values):
            problem = _field_finding(column, value)
            if problem:
                code, details = problem
                result.findings.append(_finding(code, line, number, column["name"], **details))
        result.records.append(values)
        result.lines.append(line)


def _first_stop(data: bytes, kind: str, names: list[str], limit_bytes: int,
                limit_records: int) -> tuple[list[tuple[int, list[str]]], list[Finding]]:
    """The records of the file, or the structural findings that stop it before its records."""
    if len(data) > limit_bytes:
        return [], [_finding("CSV-TOO-LARGE", size=len(data), limit=limit_bytes)]
    text, problem = _decode(data)
    if problem or text is None:
        return [], [problem] if problem else []
    try:
        records, count = _parse(text, limit_records + 1)
    except _SyntaxStop as error:
        return [], [_finding("CSV-SYNTAX", error.line, detail=error.detail)]
    if not records or (len(records[0][1]) == 1 and records[0][1][0] == ""):
        return [], [_finding("CSV-EMPTY", 1 if records else 0)]
    header_line, header = records[0]
    if len(header) == 1 and ("," in header[0] or "\t" in header[0]):
        return [], [_finding("CSV-DELIMITER", header_line)]
    findings = _header_findings(header, header_line, names, kind)
    if not findings and count - 1 > limit_records:
        findings = [_finding("CSV-TOO-MANY-RECORDS", count=count - 1, limit=limit_records)]
    return records, findings


def read_bytes(data: bytes, kind: str, contract: dict[str, Any] | None = None,
               max_bytes: int | None = None, max_records: int | None = None) -> ReadResult:
    """Read one file of the given kind and return its findings and records."""
    contract = contract or load_contract()
    columns = file_spec(contract, kind)["columns"]
    names = [column["name"] for column in columns]
    order = {name: index + 1 for index, name in enumerate(names)}
    limit_bytes = FORMAT["max_bytes"] if max_bytes is None else max_bytes
    limit_records = FORMAT["max_records"] if max_records is None else max_records
    result = ReadResult(kind=kind)
    records, stops = _first_stop(data, kind, names, limit_bytes, limit_records)
    if stops:
        result.findings = _sorted(stops, order)
        return result
    _read_records(result, records[1:], records[0][1], columns)
    result.findings = _sorted(result.findings, order)
    result.readable = not any(ERRORS[f.code]["structural"] for f in result.findings)
    result.accepted = not result.findings
    if not result.readable:
        result.records, result.lines = [], []
    return result


def read_file(path: Path, kind: str, contract: dict[str, Any] | None = None) -> ReadResult:
    """Read a file; a file above the size limit is refused before a byte is read."""
    size = path.stat().st_size
    if size > FORMAT["max_bytes"]:
        file_spec(contract or load_contract(), kind)
        message = _message("CSV-TOO-LARGE", size=size, limit=FORMAT["max_bytes"])
        return ReadResult(kind=kind, findings=[Finding("CSV-TOO-LARGE", 0, 0, "", message)])
    return read_bytes(path.read_bytes(), kind, contract)


def template_text(contract: dict[str, Any], kind: str) -> str:
    """The blank template of a kind: the names of its columns, separated by semicolons, and a line feed."""
    return ";".join(column["name"] for column in file_spec(contract, kind)["columns"]) + "\n"


def _field_text(value: object) -> str:
    """A value of an input sheet as the text of a CSV field."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() and abs(value) < 1e15 else repr(value)
    return str(value)


def example_text(contract: dict[str, Any], kind: str, book: Any) -> str:
    """The example of a kind: the template, then the rows of the sample on its input sheet."""
    spec = file_spec(contract, kind)
    columns = spec["columns"]
    sheet = book[spec["sheet"]]
    header = [sheet.cell(SHEET_HEADER_ROW, SHEET_FIRST_COLUMN + i).value for i in range(len(columns))]
    if header != [column["sheet_header"] for column in columns]:
        raise ValueError(f"{spec['sheet']}: the header of the sheet is not the one of the contract: {header}")
    out = io.StringIO()
    writer = csv.writer(out, delimiter=";", lineterminator="\n")
    writer.writerow(column["name"] for column in columns)
    for row in sheet.iter_rows(min_row=SHEET_HEADER_ROW + 1, min_col=SHEET_FIRST_COLUMN,
                               max_col=SHEET_FIRST_COLUMN + len(columns) - 1, values_only=True):
        if row[0] not in (None, ""):
            writer.writerow(_field_text(value) for value in row)
    return out.getvalue()


def sample_files(contract: dict[str, Any]) -> dict[Path, str]:
    """The templates and the examples, by path."""
    import openpyxl

    book = openpyxl.load_workbook(TEMPLATE_BOOK, data_only=True)
    files: dict[Path, str] = {}
    for kind, _ in FILES:
        files[TEMPLATES / f"{APP_NAME}_{kind}_template.csv"] = template_text(contract, kind)
        files[EXAMPLES / f"{APP_NAME}_{kind}_example.csv"] = example_text(contract, kind, book)
    return files


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--write", action="store_true",
                        help="write docs/csv/contract.json, the templates and the examples")
    parser.add_argument("--read", nargs=2, metavar=("KIND", "FILE"), help="print the findings of a file")
    args = parser.parse_args(argv)
    if args.read:
        kind, path = args.read
        result = read_file(Path(path), kind)
        for finding in result.findings:
            print(f"{finding.text()}  {finding.message}")
        print(f"accepted={result.accepted} readable={result.readable} records={len(result.records)}")
        return 0 if result.accepted else 1
    contract = build_contract(json.loads(CONTRACTS.read_text(encoding="utf-8")))
    files = {OUTPUT: contract_text(contract), **sample_files(contract)}
    if args.write:
        for folder in (TEMPLATES, EXAMPLES):
            folder.mkdir(parents=True, exist_ok=True)
            for old in folder.glob("*.csv"):
                if old not in files:
                    old.unlink()
        for path, text in files.items():
            path.write_text(text, encoding="utf-8", newline="\n")
            print(f"Wrote {path.relative_to(ROOT).as_posix()}")
        return 0
    stale = [path for path, text in files.items()
             if not path.is_file() or path.read_bytes() != text.encode("utf-8")]
    stale += [path for folder in (TEMPLATES, EXAMPLES) for path in sorted(folder.glob("*")) if path not in files]
    if stale:
        names = ", ".join(path.relative_to(ROOT).as_posix() for path in stale)
        print(f"{names}: not current: run python tools/csv_contract.py --write", file=sys.stderr)
        return 1
    print(f"PASS: {OUTPUT.relative_to(ROOT).as_posix()}, the templates and the examples match docs/contracts.json "
          "and the template workbook")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
