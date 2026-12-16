"""Synthetic runtime regressions for issues #41, #45, #48 and #85; no locale-dependent expectations."""

import openpyxl

import build_template
import frtb_reference as ref
import lo_runner
from conftest import require_libreoffice
from test_vba_engine import FIRST_COL, log_rows, reconcile, sheet_rows
from test_vba_engine import set_table_value as _set_table_value

OUTPUT_SHEETS = ("Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC", "Log")
NO_RESULTS = "No results yet: press Run FRTB-ASA."


def assert_empty_state(result, name, note):
    """The sheet shows the template's headers in row 5 and only the note below them."""
    template = openpyxl.load_workbook(build_template.TEMPLATE)[name]
    columns = range(FIRST_COL, FIRST_COL + 14)               # C:P, which covers the Out_DRC bucket table
    assert [result[name].cell(5, c).value for c in columns] == [template.cell(5, c).value for c in columns], name
    assert result[name].cell(5, FIRST_COL).fill.fgColor.rgb == template.cell(5, FIRST_COL).fill.fgColor.rgb, name
    rows = sheet_rows(result, name)
    assert len(rows) == 1 and str(rows[0][0]).startswith(note), (name, rows)
    assert result[name].cell(6, FIRST_COL).font.i, name


def test_clear_outputs_restores_the_template_placeholders(lo_default_path, tmp_path):
    out = tmp_path / "cleared.xlsx"
    assert lo_runner.run(out, ["M_Main.ClearOutputs"], input_book=lo_default_path) == []
    result = openpyxl.load_workbook(out)
    for name in OUTPUT_SHEETS:
        assert_empty_state(result, name, NO_RESULTS)


def test_shared_numeric_validation_and_conversion(tmp_path):
    require_libreoffice()
    assert lo_runner.run(
        tmp_path / "numeric-contract.xlsx",
        ["TEST_Numeric.Test_NumericContracts_Silent"],
        expected_results={"TEST_Numeric.Test_NumericContracts_Silent": 1},
    ) == []


def test_invariant_numeric_text_preserves_reconciled_outputs(lo_default_path, tmp_path):
    wb = openpyxl.load_workbook(lo_default_path)
    ws = wb["P_FX"]
    row = next(row for row in ws.iter_rows() if row[2].value == "RW")
    row[3].value = str(row[3].value)
    source = tmp_path / "numeric-text.xlsx"
    wb.save(source)
    out = tmp_path / "numeric-text-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert log_rows(result, "ERROR") == []
    assert reconcile(result) == []


def test_a_run_that_stops_after_a_step_leaves_no_output_of_that_step(lo_default_path, tmp_path):
    """The vega step stops after the delta step has written rows to Out_Buckets: every output is empty again.

    The rules that stop a run, each with its message, are in docs/contracts.json and run in test_contracts.py;
    this test keeps the look of the empty sheets, which those tests do not read.
    """
    wb = openpyxl.load_workbook(lo_default_path)
    _set_table_value(wb, "P_General", "VEGA_RW", "GIRR", 1, "XX")
    source = tmp_path / "bad-table.xlsx"
    wb.save(source)
    out = tmp_path / "failed-run.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    errors = log_rows(result, "ERROR")
    assert len(errors) == 1 and errors[0][1] == "RunFRTB" and "No vega risk weight for GIRR" in errors[0][2], errors
    # The input book holds the default run's results; a failed run must not leave them behind
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC"):
        assert_empty_state(result, name, NO_RESULTS)
    assert_empty_state(result, "Results", "Run failed (see the Log sheet): ")


def test_reference_numeric_text_matches_the_vba_contract():
    for text, value in {"0.5": 0.5, ".5": 0.5, "1.": 1.0, "-1.25e2": -125.0, "+2E-1": 0.2, " 0.5 ": 0.5}.items():
        assert ref._number(text) == value, text
    for text in ["abc", "0,5", "1,000", "1.2junk", "1e", "1e309", "1 2", "$1", "NaN", "inf", "1_000", "&H10", "1%", "", ".", "\t1"]:
        assert ref._number(text) is None, text
    assert ref._number(True) is None and ref._number(7) == 7.0
