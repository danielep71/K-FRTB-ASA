"""The staging step of the CSV import (#526), the validation of the staged rows (#527) and their commit (#528)."""

from __future__ import annotations

import csv
import math
import re
import shutil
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
CHECKS = 353
SAMPLE = "TEST_Staging.Test_CommitSample_Report"
TEMPLATES_MACRO = "TEST_Staging.Test_CsvTemplates_Report"
EXAMPLES = ROOT / "docs" / "csv" / "examples"
TEMPLATES = ROOT / "docs" / "csv" / "templates"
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
    write = re.sub(r" _\n\s+", " ", text[text.index("Private Sub WriteStagedRows("):text.index("Private Sub CheckStagedRows(")])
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


def test_the_silent_commit_shows_no_dialog() -> None:
    """CommitStaging_Silent returns the outcome as one text; the command alone asks and shows messages (#528)."""
    main = (ROOT / "src" / "modules" / "M_Main.bas").read_text(encoding="cp1252")
    body = main[main.index("Public Function CommitStaging_Silent("):main.index("Public Sub CommitStaging(")]
    assert "ExecuteStagingCommit()" in body
    assert "MsgBox" not in body
    # The command asks first, with Cancel as the default button
    command = main[main.index("Public Sub CommitStaging("):main.index("Private Function ExecuteStagingCommit(")]
    assert "CommitPlanText()" in command and "DEFAULT_SECOND" in command


def test_the_commit_writes_no_formula_and_converts_no_value() -> None:
    """A committed value is a number, a flag or a text after its mark, never a formula (#528)."""
    text = STAGING.read_text(encoding="cp1252")
    commit = text[text.index("Private Function CommitValue("):text.index("Private Function FilledInputRows(")]
    assert ".Formula" not in commit
    assert "TEXT_MARK & text" in commit


def test_the_staging_sheets_are_built_and_the_staging_is_checked(tmp_path: Path,
                                                                 monkeypatch: pytest.MonkeyPatch) -> None:
    """TEST_Staging stages small files in LibreOffice and checks every cell, the block, the status and the rollback,
    then validates staged rows: the outcome, the statuses, the lines of Log, the marks and what makes it out of date,
    and commits them: the refusals, the rollback of each fault, the rows written, the statuses and the outputs."""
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


INPUT_SHEETS = ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO")


def sheet_rows(book: openpyxl.Workbook, name: str) -> list[tuple[object, ...]]:
    """The rows of a table from its first data row (row 6, column C) that hold an ID."""
    rows = book[name].iter_rows(min_row=6, min_col=3, values_only=True)
    return [row for row in rows if row and row[0] not in (None, "")]


def cell_values(book: openpyxl.Workbook, name: str) -> list[list[object]]:
    """The values of a sheet from column C, without the empty cells at the end of a row and the empty rows at the end."""
    rows: list[list[object]] = []
    for row in book[name].iter_rows(min_col=3, values_only=True):
        values: list[object] = list(row)
        while values and values[-1] in (None, ""):
            values.pop()
        rows.append(values)
    while rows and not rows[-1]:
        rows.pop()
    return rows


def same_value(actual: object, expected: object) -> bool:
    """A text is the same text; a number is the same within the tolerance of the regression."""
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        return math.isclose(float(actual), float(expected), rel_tol=1e-9, abs_tol=1e-6)
    return actual == expected


def csv_columns() -> dict[str, list[str]]:
    """The columns of each kind of file, in the order of CsvColumnNames."""
    schema = (ROOT / "src" / "modules" / "CORE_CsvSchema.bas").read_text(encoding="cp1252")
    body = schema[schema.index("Public Function CsvColumnNames("):]
    found = re.findall(r'Case "(\w+)"\s+CsvColumnNames = "([^"]+)"', body)
    return {kind: names.split("|") for kind, names in found[:len(KINDS)]}


def test_the_sample_imported_validated_and_committed_gives_the_result_of_the_sample(
        lo_default_run: openpyxl.Workbook, lo_default_path: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """The example files of docs/csv/examples, staged, validated and committed, fill the input sheets as the
    sample typed by hand, and the run gives the regression total (#528); the commands of the ribbon are enabled
    as the flow can go on, and the workbook writes the templates of docs/csv/templates (#529)."""
    files = tmp_path / "files"
    files.mkdir()
    columns = csv_columns()
    assert list(columns) == list(KINDS)
    for kind, names in columns.items():
        example = EXAMPLES / f"K-FRTB-ASA_{kind}_example.csv"
        with example.open(encoding="utf-8", newline="") as handle:
            assert next(csv.reader(handle, delimiter=";")) == names, kind
        shutil.copy(example, files / example.name)
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    out = tmp_path / "committed.xlsx"
    macros = ["M_Main.ClearInputs", SAMPLE, TEMPLATES_MACRO, "M_Main.RunFRTB_Silent",
              "TEST_Regression.Test_RunRegression_Silent"]
    counts = "; ".join(f"{kind.lower()}={len(sheet_rows(lo_default_run, sheet))}" for kind, sheet in zip(KINDS, INPUT_SHEETS))
    widths = ",".join(str(len(names)) for names in columns.values())
    errors = lo_runner.run(out, macros, input_book=lo_default_path,
                           expected_results={SAMPLE: f"PASS: RESULT=COMMITTED; {counts}", TEMPLATES_MACRO: f"PASS: columns={widths}"})
    assert errors == []
    # The templates the workbook writes are the ones of docs/csv/templates, and nothing is left of an unknown kind
    for kind in columns:
        name = f"K-FRTB-ASA_{kind}_template.csv"
        assert (files / name).read_bytes() == (TEMPLATES / name).read_bytes(), kind
    assert not (files / "K-FRTB-ASA_Gamma_template.csv").exists()
    result = openpyxl.load_workbook(out, data_only=True)
    for name in INPUT_SHEETS:
        assert cell_values(result, name) == cell_values(lo_default_run, name), name
    expected = {r[0]: r[1] for r in sheet_rows(lo_default_run, "Out_Summary")}
    actual = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert set(actual) == set(expected)
    # The time of the run differs from one run to the next (#611)
    assert all(same_value(actual[k], v) for k, v in expected.items() if k != "LAST_RUN")
    statuses = {r[4] for r in sheet_rows(result, "Test_Expected") if r[4] in ("PASS", "FAIL")}
    assert statuses == {"PASS"}
    # The staging sheets say the rows were committed
    for sheet in KINDS.values():
        assert result[sheet]["D8"].value == "COMMITTED", sheet


def test_clear_csv_import_empties_the_import_sheets_and_keeps_the_inputs(
        lo_default_run: openpyxl.Workbook, lo_default_path: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """After a CSV import and its commit, Clear CSV import empties every Import_ sheet and its block, and leaves
    the input sheets with the committed rows (#671)."""
    files = tmp_path / "files"
    files.mkdir()
    for kind in KINDS:
        example = EXAMPLES / f"K-FRTB-ASA_{kind}_example.csv"
        shutil.copy(example, files / example.name)
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    out = tmp_path / "staging_cleared.xlsx"
    counts = "; ".join(f"{kind.lower()}={len(sheet_rows(lo_default_run, sheet))}" for kind, sheet in zip(KINDS, INPUT_SHEETS))
    errors = lo_runner.run(out, ["M_Main.ClearInputs", SAMPLE, "M_Main.ClearAllStaging"], input_book=lo_default_path,
                           expected_results={SAMPLE: f"PASS: RESULT=COMMITTED; {counts}"})
    assert errors == []
    result = openpyxl.load_workbook(out, data_only=True)
    for sheet in KINDS.values():
        ws = result[sheet]
        assert [ws.cell(row, 4).value for row in range(5, 10)] == [None, None, None, "EMPTY", None], sheet
        assert ws["F9"].value is None, sheet
        assert all(cell.value is None for row in ws.iter_rows(min_row=12) for cell in row), sheet
    for name in INPUT_SHEETS:
        assert len(sheet_rows(result, name)) == len(sheet_rows(lo_default_run, name)), name


def test_the_clear_import_button_empties_only_the_sheet_it_is_on() -> None:
    """The button of every Import_ sheet runs one macro, which takes the kind from the sheet shown, asks with
    Cancel as the default and clears that kind alone; a silent run opens no dialog (#671)."""
    setup = (ROOT / "src" / "modules" / "M_Setup.bas").read_text(encoding="cp1252")
    buttons = setup[setup.index("Public Function SheetButtons("):]
    buttons = buttons[:buttons.index("End Function")]
    assert buttons.count('Array("Clear import", "ClearStagingSheet")') == len(KINDS)
    main = (ROOT / "src" / "modules" / "M_Main.bas").read_text(encoding="cp1252")
    body = main[main.index("Public Sub ClearStagingSheet("):main.index("Public Sub GoToSheet(")]
    code = [ln.strip() for ln in body.splitlines() if ln.strip() and not ln.strip().startswith("'")]
    assert code.index("If mSilent Then Exit Sub") < next(i for i, ln in enumerate(code) if ln.startswith("If MsgBox("))
    assert "ClearStaging Kind" in code and "ClearStaging CStr(Kinds(KindIndex))" not in code


PARAMETER_SHEETS = ("Control", "P_General", "P_GIRR", "P_CSR", "P_CSR_SEC", "P_EQ", "P_COM", "P_FX", "P_DRC", "P_RRAO")


def test_clear_portfolio_data_leaves_no_row_of_the_portfolio(
        lo_default_run: openpyxl.Workbook, lo_default_path: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """After a CSV import, a run and a regression test, Clear portfolio data empties the input and Import_ sheets,
    the block of each Import_ sheet, the outputs, Log and the comparison on Test_Expected, and leaves the settings
    and the parameters as they were (#599)."""
    files = tmp_path / "files"
    files.mkdir()
    for kind in KINDS:
        example = EXAMPLES / f"K-FRTB-ASA_{kind}_example.csv"
        shutil.copy(example, files / example.name)
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    out = tmp_path / "cleared.xlsx"
    macros = ["M_Main.ClearInputs", SAMPLE, "M_Main.RunFRTB_Silent", "TEST_Regression.Test_RunRegression_Silent",
              "M_Main.ClearPortfolioData"]
    counts = "; ".join(f"{kind.lower()}={len(sheet_rows(lo_default_run, sheet))}" for kind, sheet in zip(KINDS, INPUT_SHEETS))
    errors = lo_runner.run(out, macros, input_book=lo_default_path,
                           expected_results={SAMPLE: f"PASS: RESULT=COMMITTED; {counts}"})
    assert errors == []
    # The files the workbook read are outside it and stay
    assert all((files / f"K-FRTB-ASA_{kind}_example.csv").exists() for kind in KINDS)
    result = openpyxl.load_workbook(out, data_only=True)
    for name in INPUT_SHEETS:
        assert sheet_rows(result, name) == [], name
    for sheet in KINDS.values():
        ws = result[sheet]
        assert [ws.cell(row, 4).value for row in range(5, 10)] == [None, None, None, "EMPTY", None], sheet
        assert ws["F9"].value is None, sheet
        assert all(cell.value is None for row in ws.iter_rows(min_row=12) for cell in row), sheet
    # The outputs and Log hold no result and no finding, and the state of the outputs is NONE
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC"):
        assert [r for r in sheet_rows(result, name) if isinstance(r[1], (int, float))] == [], name
    assert any(v == "No results yet: press Run FRTB-ASA." for row in cell_values(result, "Results") for v in row)
    assert result["Results"]["I1"].value == "Outputs: NONE"
    assert result["Out_Summary"]["E1"].value == "Outputs: NONE"
    assert result["Results"]["D1"].value in (None, "")
    assert [row[0] for row in sheet_rows(result, "Log")] == ["No results yet: press Run FRTB-ASA."]
    # Test_Expected holds the expected values again, without a comparison or its result line
    expected = sheet_rows(result, "Test_Expected")
    assert [row[:2] for row in expected] == [row[:2] for row in sheet_rows(lo_default_run, "Test_Expected")]
    values = [row for row in expected if isinstance(row[1], (int, float))]
    assert values and all(row[2:5] == (None, None, None) for row in values), [row[:5] for row in expected][:4]
    texts = [str(v) for row in cell_values(result, "Test_Expected") for v in row if isinstance(v, str)]
    assert any(text.startswith("Expected results of the sample portfolio") for text in texts)
    assert not any("PASS" in text or "FAIL" in text for text in texts)
    # The settings and the parameters stay
    for name in PARAMETER_SHEETS:
        assert cell_values(result, name) == cell_values(lo_default_run, name), name
