"""The unattended Excel checks of TEST_Acceptance, run in LibreOffice (#274).

LibreOffice runs every check that does not depend on Excel's window or fonts;
those report SKIPPED here and run on the Windows host through
tools/Check-FRTB-Excel.ps1. The data module the checks read is generated from
the independent reference and must be current.
"""

from __future__ import annotations

import re
import shutil
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

import lo_runner

REPO_ROOT = Path(__file__).resolve().parents[1]
HOST_INDEPENDENT = ("SAMPLE_RUN", "FAILED_RUN", "CLEAR_OUTPUTS", "NUMERIC_TEXT", "UNDEFINED_SUB_TYPES",
                    "NO_DATES", "INVALID_ROW_VARIANT")
EXCEL_ONLY = ("FROZEN_PANES", "AUTOFILTERS", "CONTROL_DESCRIPTIONS", "DISPLAYED_VALUES", "SHEET_VIEW", "DATA_VALIDATION",
              "HEADER_NOTES", "NAVIGATION", "KEY_HIGHLIGHTS", "PROTECTION", "BUTTONS", "BUTTON_CLICKS", "PRESS_FEEDBACK")


def test_the_acceptance_data_is_current():
    result = subprocess.run(
        [sys.executable, str(REPO_ROOT / "tools" / "build_acceptance_data.py"), "--check"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 0, result.stdout + result.stderr


@pytest.fixture(scope="module")
def acceptance_report(lo_default_path, tmp_path_factory):
    out = tmp_path_factory.mktemp("lo-acceptance") / "acceptance.xlsx"
    errors = lo_runner.run(out, ["TEST_Acceptance.Test_RunAcceptance_Silent"], input_book=lo_default_path)
    assert errors == [], errors
    ws = openpyxl.load_workbook(out, data_only=True)["Acceptance"]
    rows = {r[0]: (r[1], r[2]) for r in ws.iter_rows(min_row=5, min_col=3, max_col=5, values_only=True) if r[0]}
    return ws["C2"].value, rows


def test_every_host_independent_check_passes(acceptance_report):
    result, rows = acceptance_report
    assert result == "RESULT=PASS", rows
    for name in HOST_INDEPENDENT:
        assert rows[name][0] == "PASS", (name, rows[name])


def test_the_excel_only_checks_are_skipped_outside_excel(acceptance_report):
    _, rows = acceptance_report
    assert set(rows) == set(HOST_INDEPENDENT) | set(EXCEL_ONLY)
    for name in EXCEL_ONLY:
        assert rows[name][0] == "SKIPPED", (name, rows[name])



def test_a_check_that_raises_reports_its_error_number_and_description(lo_default_path, tmp_path):
    """A check that raises is a FAIL line with the number and the description of its error: the
    handler of RunCheck reads them before it closes the write windows, which clears Err (#668).
    Without README, NO_DATES cannot read every managed sheet and raises."""
    book = tmp_path / "no-readme.xlsx"
    wb = openpyxl.load_workbook(lo_default_path)
    del wb["README"]
    wb.save(book)
    out = tmp_path / "acceptance.xlsx"
    errors = lo_runner.run(out, ["TEST_Acceptance.Test_RunAcceptance_Silent"], input_book=book)
    assert errors == [], errors
    ws = openpyxl.load_workbook(out, data_only=True)["Acceptance"]
    rows = {r[0]: (r[1], r[2]) for r in ws.iter_rows(min_row=5, min_col=3, max_col=5, values_only=True) if r[0]}
    result, detail = rows["NO_DATES"]
    match = re.fullmatch(r"Error (-?\d+): (.+)", str(detail))
    assert result == "FAIL" and match, (result, detail)
    assert int(match[1]) != 0 and match[2] == "Sheet not found: README", detail

def test_the_log_names_the_row_and_the_reference_of_every_finding(lo_default_path, tmp_path):
    """After the invalid-row variant, the Log carries the sheet row and the ID of each rejected row,
    and the obligor of an obligor finding, with the messages unchanged (#350)."""
    out = tmp_path / "variant.xlsx"
    errors = lo_runner.run(out, ["TEST_Acceptance.Test_RunAcceptance_Silent"], input_book=lo_default_path)
    assert errors == [], errors
    wb = openpyxl.load_workbook(out, data_only=True)
    header = [c.value for c in wb["Log"][5]][2:7]
    assert header == ["Level", "Source", "Message", "Row", "Reference"]
    findings = [r for r in wb["Log"].iter_rows(min_row=6, min_col=3, max_col=7, values_only=True) if r[0] in ("ERROR", "WARN")]
    assert len(findings) == 24, findings  # 22 errors and 2 warnings, one of them a parameter (#534)
    for level, source, message, row, reference in findings:
        if " row " in str(source):
            sheet, _, number = str(source).rpartition(" row ")
            number_of_row = int(number)
            assert row == number_of_row, (source, row)
            ids = [c.value for c in wb[sheet]["C"]]  # column C holds the ID of an input row
            expected_id = ids[number_of_row - 1]
            assert reference == (str(expected_id) if expected_id not in (None, "") else None), (source, reference)
        else:
            assert reference, (level, source, message)  # an obligor-level finding names the obligor


def test_every_finding_has_a_code_a_field_and_an_origin(lo_default_path, tmp_path):
    """After the invalid-row variant, each finding of the Log carries a stable code, the input
    column it is about and the part of the run that found it, as the findings of the reference
    template do (#346); the origin is the part of the code before its first hyphen."""
    out = tmp_path / "variant.xlsx"
    errors = lo_runner.run(out, ["TEST_Acceptance.Test_RunAcceptance_Silent"], input_book=lo_default_path)
    assert errors == [], errors
    wb = openpyxl.load_workbook(out, data_only=True)
    assert [c.value for c in wb["Log"][5]][7:10] == ["Code", "Field", "Origin"]
    rows = list(wb["Log"].iter_rows(min_row=6, min_col=3, max_col=10, values_only=True))
    findings = [r for r in rows if r[0] in ("ERROR", "WARN")]
    assert len(findings) == 24, findings
    for _level, source, message, _row, _reference, code, field, origin in findings:
        assert code and origin == str(code).split("-")[0] and origin in ("SBM", "DRC", "RRAO", "PARAM"), (message, code)
        assert field, (message, code)
        # The field is the caption the input sheet shows over that column
        sheet = str(source).rpartition(" row ")[0] or str(source)
        if sheet.startswith("In_"):
            assert field in [c.value for c in wb[sheet][5]], (message, field)
    info = [r for r in rows if r[0] == "INFO"]
    assert info and all(str(r[5]).startswith("RUN-") and r[7] == "RUN" for r in info), info


def test_every_log_call_names_its_code():
    """Each LogMessage call of the engine passes a code whose origin is a known part of the run
    (#346): the 51 of the run and its checks, two of them for CSR_SEC_NCTP (#538), and the 3 of
    Validate inputs. CSR_SEC_CTP (#539) removed the code of a risk class not implemented, and the
    securitization DRC (#540) added 15: 13 for its rows and 2 for its groups. The validation of the
    staged rows (#527) added 3 with the origin IMPORT, and their commit (#528) 4 more. The check of a
    cross-currency basis over its own currency (#533) added 2, in delta and in vega. The comparison of
    the parameters with their delivered values (#534) added 5 in CORE_Params. The map of the codes
    read as a currency or a commodity (#640) added 3: the metal in GIRR or FX, the mapped code, and
    the code also in CURRENCIES. The line of the treatments of a run (#669) added 1."""
    import re
    calls = []
    for module in ("CORE_SBM", "CORE_DRC", "CORE_RRAO", "M_Main", "CORE_Util", "CORE_Params"):
        text = (REPO_ROOT / "src" / "modules" / f"{module}.bas").read_text(encoding="cp1252").replace("\r", "")
        text = re.sub(r" _\n\s*", " ", text)
        calls += [line for line in text.splitlines() if re.match(r"\s*(If .* Then )?LogMessage \"", line.strip())]
    assert len(calls) == 87
    codes = [re.search(r'findingCode:="([A-Z-]+)"', call) for call in calls]
    assert all(codes), [c for c, m in zip(calls, codes) if not m]
    assert all(m.group(1).split("-")[0] in ("SBM", "DRC", "RRAO", "RUN", "PARAM", "IMPORT") for m in codes if m)


def test_validate_inputs_logs_the_findings_and_leaves_the_results(lo_default_path, tmp_path):
    """Validate inputs reads every input row as a run does and rewrites Log, without calculating:
    the sample portfolio has no finding, and Results keeps the figures of the last run (#346)."""
    before = openpyxl.load_workbook(lo_default_path, data_only=True)
    results_before = [[c.value for c in row] for row in before["Results"].iter_rows(min_row=5, max_row=20)]
    out = tmp_path / "validated.xlsx"
    errors = lo_runner.run(out, ["M_Main.ValidateInputs_Silent"], input_book=lo_default_path)
    assert errors == [], errors
    wb = openpyxl.load_workbook(out, data_only=True)
    rows = [r for r in wb["Log"].iter_rows(min_row=6, min_col=3, max_col=10, values_only=True) if r[0]]
    assert [r[5] for r in rows] == ["RUN-VALIDATION-STARTED", "RUN-VALIDATION-FINISHED"], rows
    assert "nothing was calculated" in str(rows[-1][2]) and "0 error(s)" in str(rows[-1][2])
    assert [[c.value for c in row] for row in wb["Results"].iter_rows(min_row=5, max_row=20)] == results_before


def test_the_user_flow_runs_every_command_from_the_sample_to_the_portfolio_data_cleared(
        lo_default_path: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """#600: the flow of a user as one sequence, with the workbook checked after each command; the
    status on Cover, the application settings, the protection, the opening on Cover and the export are checked in Excel."""
    files = tmp_path / "files"
    files.mkdir()
    for example in sorted((REPO_ROOT / "docs" / "csv" / "examples").glob("K-FRTB-ASA_*_example.csv")):
        shutil.copy(example, files / example.name)
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    macro = "TEST_Acceptance.Test_UserFlow_Report"
    expected = ("PASS: 15 steps, from the sample run to the portfolio data cleared; the status on Cover, the application "
                "settings, the protection, the opening on Cover and the export are Excel only")
    errors = lo_runner.run(tmp_path / "flow.xlsx", [macro], input_book=lo_default_path, expected_results={macro: expected})
    assert errors == [], errors


def test_the_user_flow_checks_each_step_as_the_issue_lists_it() -> None:
    module = (REPO_ROOT / "tests" / "modules" / "TEST_Acceptance.bas").read_text(encoding="cp1252")
    flow = module[module.index("Private Function RunUserFlow("):module.index("Private Function FlowProblems(")]
    steps = ["sample run", "parameter changed", "run with the parameter", "parameters restored", "run as delivered",
             "inputs cleared", "files imported", "files validated", "rows committed", "run of the imported files",
             "input changed", "failed run", "refused commit", "run after the change", "results exported",
             "portfolio data cleared"]
    places = [flow.index(f'StepName = "{step}"') for step in steps]
    assert places == sorted(places)
    assert flow.count("FlowProblems(StepName, ") == len(steps)
    checks = module[module.index("Private Function FlowProblems("):module.index("Private Function ParameterCell(")]
    for text in ("RefreshOutputsState()", 'GetSheet(SH_COVER).Range("U30")', "ButtonBlocked()", "Application.ScreenUpdating",
                 "Application.EnableEvents", "Application.Calculation", ".ProtectContents", "ThisWorkbook.ProtectStructure"):
        assert text in checks, text
