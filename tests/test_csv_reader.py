"""The CSV reader of the workbook against the reference reader (#525)."""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import build_csv_modules  # noqa: E402
import contracts  # noqa: E402
import csv_contract  # noqa: E402
import lo_runner  # noqa: E402
import sheet_access  # noqa: E402
import vba_lint  # noqa: E402
from conftest import require_libreoffice  # noqa: E402

CASES = json.loads(build_csv_modules.CASES.read_text(encoding="utf-8"))["cases"]
READER = ROOT / "src" / "modules" / "CORE_CsvReader.bas"
MACRO = "TEST_Csv.Test_CsvReader_Report"

#: Conversions of VBA that follow the regional settings or accept more than the format does
CONVERSIONS = {"cdbl", "csng", "ccur", "cdec", "cint", "clng", "cdate", "cvar", "val", "isnumeric", "isdate", "format",
               "format$", "str", "str$"}
#: Ways to let Excel open or parse a file
EXCEL_READERS = {"querytables", "opentext", "texttocolumns", "input", "line"}


def code_names(path: Path) -> set[str]:
    """The identifiers of the code of a module, without its comments and string literals."""
    text = path.read_bytes().decode("cp1252")
    return {name.lower() for line in text.splitlines() for name in re.findall(r"[A-Za-z_]\w*\$?", vba_lint.strip_code(line))}


def file_checks() -> int:
    return sum(len(build_csv_modules.case_variants(case)) for case in CASES)


def test_the_generated_modules_are_current() -> None:
    assert build_csv_modules.main(["--check"]) == 0


def test_a_module_that_differs_from_the_format_fails_the_check(tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
                                                               capsys: pytest.CaptureFixture[str]) -> None:
    stale = tmp_path / "CORE_CsvSchema.bas"
    text = build_csv_modules.SCHEMA.read_bytes().decode("cp1252")
    limit = str(csv_contract.FORMAT["max_records"])
    assert text.count(f"As Long = {limit} ") == 1
    stale.write_bytes(text.replace(f"As Long = {limit} ", f"As Long = {limit}0 ").encode("cp1252"))
    current = tmp_path / "TEST_CsvData.bas"
    current.write_bytes(build_csv_modules.DATA.read_bytes())
    monkeypatch.setattr(build_csv_modules, "SCHEMA", stale)
    monkeypatch.setattr(build_csv_modules, "DATA", current)
    monkeypatch.setattr(build_csv_modules, "REPO_ROOT", tmp_path)
    assert build_csv_modules.main(["--check"]) == 1
    captured = capsys.readouterr()
    assert "CORE_CsvSchema.bas is stale" in captured.err and "TEST_CsvData.bas is current" in captured.out
    # The check does not write: the module is still the stale one
    assert f"As Long = {limit}0 " in stale.read_bytes().decode("cp1252")


def test_the_schema_module_holds_the_format() -> None:
    contract = csv_contract.load_contract()
    text = build_csv_modules.SCHEMA.read_bytes().decode("cp1252")
    form = contract["format"]
    for name, key in (("CSV_MAX_BYTES", "max_bytes"), ("CSV_MAX_RECORDS", "max_records"),
                      ("CSV_MAX_TEXT_LENGTH", "max_text_length"), ("CSV_MAX_DIGITS", "max_digits")):
        assert re.search(rf"Public Const {name}\s+As Long = {form[key]}\s", text), name
    assert 'CSV_DELIMITER          As String = ";"' in text
    assert f'= "{"".join(form["formula_prefixes"])}"' in text
    for item in contract["files"]:
        assert f'"{"|".join(column["name"] for column in item["columns"])}"' in text, item["kind"]
        assert f'"{item["sheet"]}"' in text
        for column in item["columns"]:
            if "allowed" in column:
                assert f'Case "{item["kind"]}|{column["name"]}"' in text
                assert f'"{"|".join(column["allowed"])}"' in text
    for code, error in contract["errors"].items():
        assert f'Case "{code}"' in text
        assert '"' + error["message"].replace('"', '""') + '"' in text, code


def test_every_case_and_variant_is_in_the_test_module() -> None:
    text = build_csv_modules.DATA.read_bytes().decode("cp1252")
    assert re.search(rf"Public Const CSV_CASE_CHECKS\s+As Long = {file_checks()}\s", text)
    for case in CASES:
        assert f"'Case {case['name']}\r\n" in text
        assert text.count(f'Items.Add Array("{case["name"]}", "{case["kind"]}", ') == 1


def test_the_checksums_change_with_a_value_a_line_and_a_message() -> None:
    def read(text: str) -> csv_contract.ReadResult:
        return csv_contract.read_bytes(text.encode("utf-8"), "RRAO")

    base = read("ID;Category;GrossNotional;Comment\nR1;EXOTIC;10;ab\nR2;EXOTIC;x;\n")
    other_value = read("ID;Category;GrossNotional;Comment\nR1;EXOTIC;10;ba\nR2;EXOTIC;x;\n")
    moved_field = read("ID;Category;GrossNotional;Comment\nR1;EXOTIC;10a;b\nR2;EXOTIC;x;\n")
    other_line = read("ID;Category;GrossNotional;Comment\n\nR1;EXOTIC;10;ab\nR2;EXOTIC;x;\n")
    other_message = read("ID;Category;GrossNotional;Comment\nR1;EXOTIC;10;ab\nR2;EXOTIC;y;\n")
    values = build_csv_modules.values_hash
    messages = build_csv_modules.messages_hash
    assert len({values(base), values(other_value), values(moved_field), values(other_line)}) == 4
    assert messages(base) != messages(other_message)
    assert values(base) == values(read("ID;Category;GrossNotional;Comment\nR1;EXOTIC;10;ab\nR2;EXOTIC;x;\n"))
    assert 0 <= values(base) < build_csv_modules.HASH_MODULUS


def test_a_case_the_reference_reads_differently_stops_the_generator() -> None:
    contract = csv_contract.load_contract()
    case: dict[str, Any] = dict(next(case for case in CASES if case["name"] == "required_blank"))
    case["expected"] = []
    with pytest.raises(ValueError, match="the reference reader finds"):
        build_csv_modules.render_data(contract, [case])


def test_the_reader_converts_nothing_and_opens_no_workbook() -> None:
    """The acceptance of #525: no conversion of VBA and no reader of Excel in the two modules."""
    for path in (READER, build_csv_modules.SCHEMA):
        names = code_names(path)
        assert not names & CONVERSIONS, (path.name, sorted(names & CONVERSIONS))
        assert not names & EXCEL_READERS, (path.name, sorted(names & EXCEL_READERS))
        assert not names & sheet_access.HOST_NAMES, (path.name, sorted(names & sheet_access.HOST_NAMES))
    # The reader takes the file as bytes
    text = READER.read_bytes().decode("cp1252")
    assert "For Binary Access Read As #FileNumber" in text
    assert "FileSize = FileLen(path)" in text
    assert text.index("FileSize = FileLen(path)") < text.index("Open path For Binary")


def test_the_reader_multiplies_bytes_as_long() -> None:
    """In Excel a byte masked with an Integer literal is an Integer, and its product overflows above 32767.

    LibreOffice does not: there the test of the cases passes either way, so the source is checked as text.
    """
    text = READER.read_bytes().decode("cp1252")
    products = [line.strip() for line in text.splitlines()
                if not line.lstrip().startswith("'") and "fileBytes(" in line and " * " in line]
    assert len(products) == 4
    for line in products:
        # Every mask is a Long literal, and every factor is one or is above the Integer range
        assert not re.search(r"&H[0-9A-F]+(?![0-9A-F&])", line), line
        factors = re.findall(r"\* (\d+)(&?)", line)
        assert factors and all(suffix == "&" or int(digits) > 32767 for digits, suffix in factors), line


def test_the_errors_the_reader_raises_are_the_failures_of_the_format() -> None:
    bodies = {name: lines for name, lines in contracts.procedure_bodies(ROOT).items()
              if name.split(".")[0] in contracts.OTHER_CONTRACTS}
    raised = sorted({item["message"] for item in contracts.raised(bodies)})
    assert raised == sorted(contracts.PLACEHOLDER.sub("{}", item["message"]) for item in csv_contract.FAILURES)
    assert csv_contract.load_contract()["failures"] == csv_contract.FAILURES


def test_the_two_modules_are_ascii_with_crlf_line_ends() -> None:
    for path in (READER, build_csv_modules.SCHEMA, build_csv_modules.DATA, ROOT / "tests" / "modules" / "TEST_Csv.bas"):
        data = path.read_bytes()
        assert data.isascii(), path.name
        assert b"\r\n" in data and b"\n" not in data.replace(b"\r\n", b""), path.name
        # A physical line of VBA holds at most 1023 characters
        assert max(len(line) for line in data.split(b"\r\n")) < 1024, path.name


def test_the_vba_reader_finds_what_the_reference_reader_finds(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Every case, as written, with a byte order mark and with CRLF line ends, read in LibreOffice.

    TEST_Csv reads each file from an array of bytes and from a file on disk, and compares the findings, the
    flags, the records and the checksums of the values and of the messages with those of the reference reader,
    which tools/build_csv_modules.py wrote into TEST_CsvData. It also checks the values that Excel would
    convert, such as 1E5 and a leading zero.
    """
    require_libreoffice()
    files = tmp_path / "files"
    files.mkdir()
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    errors = lo_runner.run(tmp_path / "csv-reader.xlsx", [MACRO],
                           expected_results={MACRO: f"PASS: {file_checks()} files"})
    assert errors == []
    # The test deletes every file it writes
    assert list(files.iterdir()) == []
