"""The staging step of the CSV import (#526) and the validation of the staged rows (#527)."""

from __future__ import annotations

import re
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import lo_runner  # noqa: E402
import vba_lint  # noqa: E402
from conftest import require_libreoffice  # noqa: E402

STAGING = ROOT / "src" / "modules" / "CORE_Staging.bas"
TEST_MODULE = ROOT / "tests" / "modules" / "TEST_Staging.bas"
MACRO = "TEST_Staging.Test_Staging_Report"
CHECKS = 277
KINDS = {"Delta": "Import_Delta", "Vega": "Import_Vega", "Curvature": "Import_Curvature", "DRC": "Import_DRC",
         "DRC_SEC": "Import_DRC_SEC", "RRAO": "Import_RRAO"}

#: Conversions of VBA that follow the regional settings or accept more than the format does
CONVERSIONS = {"cdbl", "csng", "ccur", "cdec", "cint", "val", "isdate", "cdate", "format", "str", "str$"}


def code_names(path: Path) -> set[str]:
    """The identifiers of the code of a module, without its comments and string literals."""
    text = path.read_bytes().decode("cp1252")
    return {name.lower() for line in text.splitlines() for name in re.findall(r"[A-Za-z_]\w*\$?", vba_lint.strip_code(line))}


def test_the_modules_are_ascii_with_crlf_line_ends() -> None:
    for path in (STAGING, TEST_MODULE):
        data = path.read_bytes()
        assert data.isascii(), path.name
        assert b"\r\n" in data and b"\n" not in data.replace(b"\r\n", b""), path.name


def test_the_staging_writes_text_and_converts_no_value() -> None:
    """Values reach the sheet as the text of the file: no conversion that depends on the settings.

    CDbl appears once, for the fingerprint of a cell that a person typed as a number; a load writes texts only.
    """
    names = code_names(STAGING)
    assert names & CONVERSIONS <= {"cdbl"}
    text = STAGING.read_text(encoding="cp1252")
    assert text.count("CDbl(") == 1
    # The cells are set to text before the values are written
    write = text[text.index("Private Sub WriteStagedRows("):text.index("Private Sub CheckStagedRows(")]
    assert write.index(".NumberFormat = TEXT_FORMAT") < write.index(".Value = rowValues")


def test_the_silent_import_never_replaces_edited_rows() -> None:
    main = (ROOT / "src" / "modules" / "M_Main.bas").read_text(encoding="cp1252")
    body = main[main.index("Public Function ImportCsv_Silent("):main.index("Public Sub ImportDeltaCsv(")]
    assert "ImportCsvFile(kind, path, False)" in body
    assert "StageCsvRead" not in body


def test_the_silent_validation_shows_no_dialog() -> None:
    """ValidateStaging_Silent returns the outcome as one text; the command alone shows messages (#527)."""
    main = (ROOT / "src" / "modules" / "M_Main.bas").read_text(encoding="cp1252")
    body = main[main.index("Public Function ValidateStaging_Silent("):main.index("Public Sub ValidateStaging(")]
    assert "ExecuteStagingValidation()" in body
    assert "MsgBox" not in body


def test_the_staging_sheets_are_built_and_the_staging_is_checked(tmp_path: Path,
                                                                 monkeypatch: pytest.MonkeyPatch) -> None:
    """TEST_Staging stages small files in LibreOffice and checks every cell, the block, the status and the rollback,
    then validates staged rows: the outcome, the statuses, the lines of Log, the marks and what makes it out of date."""
    require_libreoffice()
    files = tmp_path / "files"
    files.mkdir()
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    out = tmp_path / "staging.xlsx"
    errors = lo_runner.run(out, ["M_Setup.BuildWorkbook", MACRO], expected_results={MACRO: f"PASS: {CHECKS} checks"})
    assert errors == []
    # The test deletes its file and leaves the staging sheets empty
    assert list(files.iterdir()) == []
    book = openpyxl.load_workbook(out)
    names = book.sheetnames
    assert names[names.index("In_RRAO") + 1:names.index("In_RRAO") + 7] == list(KINDS.values())
    for kind, sheet in KINDS.items():
        ws = book[sheet]
        assert [ws.cell(row, 3).value for row in range(5, 10)] == ["File", "Loaded", "Records", "Status", "Fingerprint"]
        assert ws["D8"].value == "EMPTY", sheet
        # The fingerprint of the last validation has its label, and an emptied sheet has none (#527)
        assert ws["E9"].value == "Validation", sheet
        assert ws["F9"].value is None, sheet
        assert ws["C11"].value == "CSV line", sheet
        # A cleared row keeps the text format of its cells, and no value
        assert all(cell.value is None for row in ws.iter_rows(min_row=12) for cell in row), sheet
        assert ws.protection.sheet, sheet
