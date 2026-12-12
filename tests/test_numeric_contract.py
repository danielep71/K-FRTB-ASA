"""Synthetic runtime regressions for issues #41, #45, #48 and #85; no locale-dependent expectations."""

import openpyxl
import pytest

import build_template
import frtb_reference as ref
import lo_runner
from conftest import require_libreoffice
from test_vba_engine import FIRST_COL, log_rows, reconcile, sheet_rows
from test_vba_engine import set_table_value as _set_table_value

OUTPUT_SHEETS = ("Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Log")
NO_RESULTS = "No results yet: press Run FRTB-SA."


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


@pytest.mark.parametrize("invalid", ["abc", "", "0,5", "0.5junk", "1e309"])
def test_required_parameter_aborts_and_logs_context(lo_default_path, tmp_path, invalid):
    wb = openpyxl.load_workbook(lo_default_path)
    ws = wb["P_FX"]
    row = next(row for row in ws.iter_rows() if row[2].value == "RW")
    row[3].value = invalid
    source = tmp_path / "bad-parameter.xlsx"
    wb.save(source)
    out = tmp_path / "failed-run.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    errors = log_rows(result, "ERROR")
    assert any("Invalid numeric parameter RW (P_FX)" in str(row) for row in errors), errors
    assert not any("Finished with" in str(row) for row in log_rows(result, "INFO"))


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


INVALID_TABLE_VALUES = {
    "blank-risk-weight": ("P_CSR", "CSR_BUCKETS", 1, 6, None,
                          "[CSR_BUCKETS] data row 1, column 6 (P_CSR): blank"),
    "text-risk-weight": ("P_CSR", "CSR_BUCKETS", 1, 6, "0,5",
                         "[CSR_BUCKETS] data row 1, column 6 (P_CSR): '0,5'"),
    "blank-correlation": ("P_EQ", "EQ_GAMMA", 1, 3, None,
                          "[EQ_GAMMA] data row 1, column 3 (P_EQ): blank"),
    "text-vega-weight": ("P_General", "VEGA_RW", "GIRR", 3, "100pct",
                         "[VEGA_RW] data row 1, column 3 (P_General): '100pct'"),
    "vertex-list": ("P_General", "VERTICES", "GIRR_TENORS", 2, "0.25,0.5,1,2,3,5,10,15,20,3O",
                    "Invalid number '3O' in GIRR_TENORS (P_General)"),
    "vertex-blank-entry": ("P_General", "VERTICES", "CSR_TENORS", 2, "0.5,1,,5,10",
                           "Blank entry in CSR_TENORS (P_General)"),
    "vertex-trailing-comma": ("P_General", "VERTICES", "COM_TENORS", 2, "0.25,0.5,1,2,3,5,10,15,20,30,",
                              "Blank entry in COM_TENORS (P_General)"),
    "vertex-empty": ("P_General", "VERTICES", "VEGA_MATURITIES", 2, None,
                     "Missing list VEGA_MATURITIES (P_General)"),
    "inflation-factor": ("P_GIRR", "GIRR_PARAMS", "INFLATION_RISK_FACTOR", 2, "ISSUER",
                         "[GIRR_PARAMS] (P_GIRR): INFLATION_RISK_FACTOR must be CURRENCY or CURVE"),
    "inflation-factor-blank": ("P_GIRR", "GIRR_PARAMS", "INFLATION_RISK_FACTOR", 2, None,
                               "[GIRR_PARAMS] (P_GIRR): INFLATION_RISK_FACTOR must be CURRENCY or CURVE"),
    "gamma-pair-one-currency": ("P_GIRR", "GIRR_GAMMA_PAIRS", "EUR", 2, "eur",
                                "[GIRR_GAMMA_PAIRS] data row 1 (P_GIRR): a row names two different currencies"),
    "gamma-pair-text": ("P_GIRR", "GIRR_GAMMA_PAIRS", "EUR", 3, "80%",
                        "[GIRR_GAMMA_PAIRS] data row 1, column 3 (P_GIRR): '80%'"),
    "first-order-crosses-missing": ("P_FX", "FX_PARAMS", "FIRST_ORDER_CROSSES", 1, "CROSSES",
                                    "[FX_PARAMS] (P_FX): FIRST_ORDER_CROSSES is missing"),
    "pair-weight-not-a-pair": ("P_FX", "FX_RW_PAIRS", "EUR/DKK", 1, "EURDKK",
                               "[FX_RW_PAIRS] data row 1 (P_FX): the pair 'EURDKK' is not two different currencies"),
    "pair-weight-method": ("P_FX", "FX_RW_PAIRS", "EUR/DKK", 2, "HALF",
                           "[FX_RW_PAIRS] data row 1 (P_FX): the method must be RW or DIVISOR"),
    "pair-weight-negative": ("P_FX", "FX_RW_PAIRS", "EUR/DKK", 3, -0.0225,
                             "[FX_RW_PAIRS] data row 1 (P_FX): the risk weight is negative"),
    "equity-any-maturity-missing": ("P_DRC", "DRC_PARAMS", "EQUITY_ANY_MATURITY", 1, "ANY_MATURITY",
                                    "[DRC_PARAMS] (P_DRC): EQUITY_ANY_MATURITY is missing"),
    "text-rrao-multiplier": ("P_RRAO", "RRAO_RW", "BERMUDAN", 3, "zero",
                             "[RRAO_RW] data row 4, column 3 (P_RRAO): 'zero'"),
    "sbm-multiplier-missing": ("P_General", "AGGREGATION", "SBM_MULTIPLIER", 1, "MULTIPLIER",
                               "Missing parameter SBM_MULTIPLIER (P_General)"),
    "sbm-multiplier-zero": ("P_General", "AGGREGATION", "SBM_MULTIPLIER", 2, 0,
                            "[AGGREGATION] (P_General): SBM_MULTIPLIER must be greater than zero"),
    "market-risk-multiplier-blank": ("Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, None,
                                     "Invalid numeric parameter MARKET_RISK_MULTIPLIER (Control)"),
    "market-risk-multiplier-negative": ("Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, -1,
                                        "[SETTINGS] (Control): MARKET_RISK_MULTIPLIER must be greater than zero"),
    "commodity-bucket-label": ("P_COM", "COM_BUCKETS", "3A", 1, "A3",
                               "[COM_BUCKETS] data row 4 (P_COM): the bucket 'A3' is not a number or a number "
                               "followed by letters"),
    "commodity-bucket-repeats": ("P_COM", "COM_BUCKETS", "3A", 1, 3,
                                 "[COM_BUCKETS] data row 4 (P_COM): the bucket 3 repeats"),
    "commodity-tenor-divisor": ("P_COM", "COM_BUCKETS", "3A", 5, 0,
                                "[COM_BUCKETS] data row 4 (P_COM): the divisor of the tenor correlation is not positive"),
    "commodity-spot-vertex": ("P_COM", "COM_PARAMS", "SPOT_VERTEX", 2, 0.3,
                              "[COM_PARAMS] (P_COM): SPOT_VERTEX must be 0 or a vertex of COM_TENORS"),
    "commodity-gamma-row": ("P_COM", "COM_GAMMA", "3B", 1, "3C",
                            "[COM_BUCKETS] (P_COM): bucket 3B has no row in COM_GAMMA"),
    "commodity-gamma-row-repeats": ("P_COM", "COM_GAMMA", "3B", 1, "3A",
                                    "[COM_GAMMA] data row 5 (P_COM): the bucket 3A repeats"),
    # Fails in the vega step, after the delta step has written Out_Buckets rows
    "partial-outputs": ("P_General", "VEGA_RW", "GIRR", 1, "XX", "No vega risk weight for GIRR"),
}


@pytest.mark.parametrize("case", sorted(INVALID_TABLE_VALUES))
def test_invalid_table_value_stops_the_run_and_clears_outputs(case, lo_default_path, tmp_path):
    sheet, tag, key, column, value, message = INVALID_TABLE_VALUES[case]
    wb = openpyxl.load_workbook(lo_default_path)
    _set_table_value(wb, sheet, tag, key, column, value)
    source = tmp_path / "bad-table.xlsx"
    wb.save(source)
    out = tmp_path / "failed-run.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    errors = log_rows(result, "ERROR")
    assert len(errors) == 1 and errors[0][1] == "RunFRTB" and message in errors[0][2], errors
    # The input book holds the default run's results; a failed run must not leave them behind
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC"):
        assert_empty_state(result, name, NO_RESULTS)
    assert_empty_state(result, "Results", "Run failed (see the Log sheet): ")


def test_reference_numeric_text_matches_the_vba_contract():
    for text, value in {"0.5": 0.5, ".5": 0.5, "1.": 1.0, "-1.25e2": -125.0, "+2E-1": 0.2, " 0.5 ": 0.5}.items():
        assert ref._number(text) == value, text
    for text in ["abc", "0,5", "1,000", "1.2junk", "1e", "1e309", "1 2", "$1", "NaN", "inf", "1_000", "&H10", "1%", "", ".", "\t1"]:
        assert ref._number(text) is None, text
    assert ref._number(True) is None and ref._number(7) == 7.0


@pytest.mark.parametrize("key,clear_row", [(1, False), (7, False), (13, False), (7, True)])
def test_blank_parameter_key_or_internal_gap_fails(lo_default_path, tmp_path, key, clear_row):
    wb = openpyxl.load_workbook(lo_default_path)
    ws = wb["P_EQ"]
    tag_row = next(r for r in range(1, ws.max_row + 1)
                   if str(ws.cell(r, FIRST_COL).value).startswith("[EQ_GAMMA]"))
    row = tag_row + 1 + key
    for column in range(FIRST_COL, FIRST_COL + (14 if clear_row else 1)):
        ws.cell(row, column).value = None
    source = tmp_path / "blank-key.xlsx"
    wb.save(source)
    out = tmp_path / "blank-key-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    message = f"Blank {'data row' if clear_row else 'key'} in [EQ_GAMMA] data row {key} (P_EQ)"
    errors = log_rows(result, "ERROR")
    assert len(errors) == 1 and message in errors[0][2], errors
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC"):
        assert_empty_state(result, name, NO_RESULTS)
    assert_empty_state(result, "Results", "Run failed (see the Log sheet): ")
