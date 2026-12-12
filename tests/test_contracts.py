"""The input and output contracts against the template, the VBA engine and the reference (#474).

docs/contracts.json names every input column, the rules that reject a row and
every output column. tools/contracts.py compares it with the VBA source; the
tests here compare it with what happens:

* the template's data validation is the cell rule of each column;
* the reference skips every example row a rule rejects, and reads an accepted
  or kept row as its plain equivalent;
* the VBA engine, run in LibreOffice on the sample with every example row
  added, logs each row with its code, field and message and nothing else, and
  agrees with the reference; Validate inputs logs the same lines;
* a run writes the columns and rows of the output contracts.
"""

from __future__ import annotations

from typing import Any

import openpyxl
import pytest

import acceptance_cases as cases
import build_template
import contracts
import frtb_reference as ref
import input_validation as iv
import lo_runner
from regulatory_defaults import build_params
from test_numeric_contract import NO_RESULTS
from test_vba_engine import FIRST_COL, FIRST_DATA_ROW, close, log_rows, reconcile, sheet_rows

DATA = contracts.load(contracts.ROOT)
INPUTS: dict[str, dict[str, Any]] = {sheet["sheet"]: sheet for sheet in DATA["inputs"]}
OUTPUTS: dict[str, dict[str, Any]] = {output["sheet"]: output for output in DATA["outputs"]}
REFERENCE_INPUT = {"In_Delta": "delta", "In_Vega": "vega", "In_Curvature": "curvature", "In_DRC": "drc",
                   "In_RRAO": "rrao"}
#: A row that would be logged if the run read it: it sits below a blank row
BELOW_THE_GAP: dict[str, list[Any]] = {
    "In_Delta": ["GAP", "RATES", "EUR", "NAME_X", None, 5, 1000],
    "In_Vega": ["GAP", "RATES", "EUR", "NAME_X", None, 1, 5, 1000],
    "In_Curvature": ["GAP", "RATES", "EUR", "NAME_X", None, 1000, 800, None],
    "In_DRC": ["GAP", "OBLIGOR_GAP", "BANK", "CQS2", "SENIOR", 1000, 1000, 1, None],
    "In_RRAO": ["GAP", "STRUCTURED", 1000],
}
BUCKET_NOTES = {"UP", "DOWN", "OTHER", "ALT_SB"}


def rejections() -> list[tuple[str, dict[str, Any], dict[str, Any]]]:
    """(sheet, rule, case) for every example row group that breaks a rule."""
    return [(sheet["sheet"], rule, case) for sheet in DATA["inputs"] for rule in sheet["rules"]
            for case in rule["cases"]]


def case_id(item: tuple[str, dict[str, Any], dict[str, Any]]) -> str:
    sheet, rule, case = item
    return f"{sheet}-{rule['code']}-{case['rows'][0][0]}"


# --------------------------------------------------------------------------
# The template's data validation
# --------------------------------------------------------------------------
def test_cell_rules_follow_the_contract():
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    stored = {(rule.sheet, "".join(letter for letter in rule.sqref.split(":")[0] if letter.isalpha())): rule
              for rule in iv.read_rules(build_template.TEMPLATE) if rule.sheet in INPUTS}
    seen = set()
    for name, sheet in INPUTS.items():
        for position, column in enumerate(sheet["columns"]):
            letter = openpyxl.utils.get_column_letter(FIRST_COL + position)
            rule = stored.get((name, letter))
            expected = (column["validation"]["kind"], column["validation"]["alert"])
            assert ((rule.kind, rule.alert) if rule else ("none", "")) == expected, (name, column["field"])
            assert (rule is None) == ((name, column["caption"]) in iv.UNVALIDATED), (name, column["field"])
            if rule:
                seen.add((name, letter))
            values = column["values"] or {}
            if "list" in values:
                assert rule is not None
                assert rule.formula == ",".join(values["list"]), (name, column["field"])
            if "by_risk_class" in values:
                assert {key: list(names) for key, names in iv.SUBTYPES[name].items()} == values["by_risk_class"]
            if "table" in values:
                table_sheet, tag = values["table"].split(".")
                first, last = iv.table_rows(wb[table_sheet], tag)
                assert rule is not None
                assert rule.formula == f"{table_sheet}!$C${first}:$C${last}", (name, column["field"])
    assert seen == set(stored), "a cell rule on a column the contract does not have"


def test_vocabularies_are_those_of_the_reference_and_the_cell_rules():
    for name in ("In_Delta", "In_Vega", "In_Curvature"):
        risk_class = next(column for column in INPUTS[name]["columns"] if column["field"] == "RiskClass")
        assert tuple(risk_class["values"]["list"]) == ref.RISK_CLASSES == iv.RISK_CLASSES
    flag = next(column for column in INPUTS["In_Curvature"]["columns"] if column["field"] == "RefReportingCcy")
    assert tuple(flag["values"]["list"]) == iv.FLAGS


# --------------------------------------------------------------------------
# The reference
# --------------------------------------------------------------------------
def reference_result(sheet: str | None = None, rows: list[list[Any]] | None = None) -> dict[str, Any]:
    """The reference's result for the rows of one sheet alone, with the default parameters."""
    inputs: dict[str, list[list[Any]]] = {key: [] for key in REFERENCE_INPUT.values()}
    if sheet is not None and rows is not None:
        width = len(INPUTS[sheet]["columns"]) - 1
        inputs[REFERENCE_INPUT[sheet]] = [list(row) + [None] * (width - len(row)) for row in rows]
    return ref.run(build_params(), inputs)


def same(a: Any, b: Any) -> bool:
    if isinstance(a, dict):
        return isinstance(b, dict) and a.keys() == b.keys() and all(same(a[key], b[key]) for key in a)
    if isinstance(a, (tuple, list)):
        return len(a) == len(b) and all(same(x, y) for x, y in zip(a, b))
    if isinstance(a, bool) or isinstance(a, str) or a is None:
        return bool(a == b)
    return bool(close(a, b))


@pytest.mark.parametrize("item", rejections(), ids=case_id)
def test_reference_follows_each_rule(item):
    sheet, rule, case = item
    result = reference_result(sheet, case["rows"])
    if rule["effect"] == contracts.KEPT:
        assert same(result, reference_result(sheet, case["equivalent"]))
        assert not same(result, reference_result()), "the equivalent rows add nothing either"
    else:
        assert same(result, reference_result()), "the reference used a row the rule rejects"


@pytest.mark.parametrize("sheet, accepted", [(sheet["sheet"], accepted) for sheet in DATA["inputs"]
                                             for accepted in sheet["accepted"]],
                         ids=lambda value: value["what"][:40] if isinstance(value, dict) else value)
def test_reference_reads_an_accepted_row_as_its_equivalent(sheet, accepted):
    result = reference_result(sheet, accepted["rows"])
    assert same(result, reference_result(sheet, accepted["equivalent"]))
    assert not same(result, reference_result()), "the rows add nothing"


# --------------------------------------------------------------------------
# The VBA engine
# --------------------------------------------------------------------------
def expected_lines(placed: dict[tuple[str, int], int]) -> list[tuple[Any, ...]]:
    """The Log lines of every example row, given the sheet row of the first row of each case."""
    lines = []
    for number, (sheet, rule, case) in enumerate(rejections()):
        first = placed[(sheet, number)]
        logged = case["logged"]
        caption = {column["field"]: column["caption"] for column in INPUTS[sheet]["columns"]}
        row = None if logged["row"] is None else first + logged["row"]
        source = sheet if row is None else f"{sheet} row {row}"
        if "warned" in case:
            # A warning keeps the row, and a rule after it rejects it: the row has both lines
            warned = case["warned"]
            lines.append(("WARN", source, warned["message"], row, logged["reference"] or None, warned["code"],
                          caption[warned["field"]], warned["code"].split("-")[0]))
        lines.append((rule["level"], source, logged["message"], row, logged["reference"] or None, rule["code"],
                      caption[logged["field"]], rule["code"].split("-")[0]))
    return lines


def findings(wb) -> list[tuple[Any, ...]]:
    """The Log lines that are not lines of the run itself."""
    return [tuple(row[:8]) for row in log_rows(wb) if not str(row[5]).startswith("RUN-")]


@pytest.fixture(scope="module")
def contract_book(lo_default_path, tmp_path_factory):
    """The default workbook with every example row below the sample, and the sheet row of each case."""
    wb = openpyxl.load_workbook(lo_default_path)
    placed: dict[tuple[str, int], int] = {}
    numbered = list(enumerate(rejections()))
    for name, sheet in INPUTS.items():
        ws = wb[name]
        row = cases.first_free_row(ws)
        groups: list[tuple[int | None, list[list[Any]]]] = [(number, case["rows"])
                                                            for number, (owner, _, case) in numbered if owner == name]
        groups += [(None, accepted["rows"]) for accepted in sheet["accepted"]]
        for number, rows in groups:
            if number is not None:
                placed[(name, number)] = row
            for values in rows:
                for column, value in enumerate(values, start=FIRST_COL):
                    ws.cell(row, column).value = value
                row += 1
        for column, value in enumerate(BELOW_THE_GAP[name], start=FIRST_COL):
            ws.cell(row + 1, column).value = value
    path = tmp_path_factory.mktemp("contracts") / "contracts-in.xlsx"
    wb.save(path)
    return path, placed


@pytest.fixture(scope="module")
def contract_run(contract_book, tmp_path_factory):
    path, placed = contract_book
    out = tmp_path_factory.mktemp("contracts-run") / "contracts-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=path) == []
    return openpyxl.load_workbook(out, data_only=True), placed


def test_engine_logs_each_example_row_with_its_rule_and_nothing_else(contract_run):
    wb, placed = contract_run
    assert findings(wb) == expected_lines(placed)
    summary = dict(row[:2] for row in sheet_rows(wb, "Out_Summary"))
    levels = [line[0] for line in expected_lines(placed)]
    assert (summary["ERRORS"], summary["WARNINGS"]) == (levels.count("ERROR"), levels.count("WARN"))
    run_lines = [row[5] for row in log_rows(wb) if str(row[5]).startswith("RUN-")]
    assert run_lines == ["RUN-STARTED", "RUN-FINISHED"]


def test_engine_and_reference_agree_on_the_example_rows(contract_run):
    wb, _ = contract_run
    assert reconcile(wb) == []


def test_validate_inputs_logs_the_same_lines_and_calculates_nothing(contract_book, contract_run, lo_default_run,
                                                                    tmp_path):
    path, placed = contract_book
    out = tmp_path / "validated.xlsx"
    assert lo_runner.run(out, ["M_Main.ValidateInputs_Silent"], input_book=path) == []
    wb = openpyxl.load_workbook(out, data_only=True)
    assert findings(wb) == expected_lines(placed)
    run_lines = [row[5] for row in log_rows(wb) if str(row[5]).startswith("RUN-")]
    assert run_lines == ["RUN-VALIDATION-STARTED", "RUN-VALIDATION-FINISHED"]
    # The other outputs are those of the default run the book came from, not of its new rows
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC"):
        assert sheet_rows(wb, name) == sheet_rows(lo_default_run, name), name
    assert sheet_rows(wb, "Out_Summary") != sheet_rows(contract_run[0], "Out_Summary")


# --------------------------------------------------------------------------
# The outputs
# --------------------------------------------------------------------------
def table_rows(wb, sheet: str, table: dict[str, Any]) -> list[tuple[Any, ...]]:
    """The data rows of an output table: from row 6 down to the first blank first cell."""
    first = openpyxl.utils.column_index_from_string(table["first_column"])
    width = max(len(table["columns"]), 1)
    rows = []
    for row in wb[sheet].iter_rows(min_row=FIRST_DATA_ROW, min_col=first, max_col=first + width - 1, values_only=True):
        if row[0] in (None, ""):
            break
        rows.append(row)
    return rows


@pytest.mark.parametrize("sheet", sorted(OUTPUTS))
def test_a_run_writes_the_columns_of_the_contract(lo_default_run, sheet):
    for table in OUTPUTS[sheet]["tables"]:
        if not table["columns"]:
            continue
        first = openpyxl.utils.column_index_from_string(table["first_column"])
        shown = [lo_default_run[sheet].cell(5, first + offset).value for offset in range(len(table["columns"]) + 1)]
        assert shown == [column["caption"] for column in table["columns"]] + [None], (sheet, table["name"])
        rows = table_rows(lo_default_run, sheet, table)
        assert rows, (sheet, table["name"])
        for position, column in enumerate(table["columns"]):
            values = [row[position] for row in rows]
            if column["blank"] == "Never":
                assert all(value not in (None, "") for value in values), (sheet, column["field"])
            if column["type"] == "number":
                assert all(value is None or isinstance(value, (int, float)) for value in values), (sheet, column["field"])


def test_out_summary_has_the_items_of_the_contract(lo_default_run):
    items = OUTPUTS["Out_Summary"]["tables"][0]["items"]
    rows = sheet_rows(lo_default_run, "Out_Summary")
    assert [row[0] for row in rows] == [item["key"] for item in items]
    for row, item in zip(rows, items):
        assert isinstance(row[1], str if item["type"] == "code" else (int, float)), item["key"]
    result = ref.run(ref.params_from_workbook(lo_default_run), ref.inputs_from_workbook(lo_default_run))
    assert list(result["summary"]) == [item["key"] for item in items if item["key"] not in ("ERRORS", "WARNINGS")]


def test_results_has_the_rows_of_the_contract(lo_default_run):
    capital, requirement = OUTPUTS["Results"]["tables"]
    rows = table_rows(lo_default_run, "Results", capital)
    classes = [(rc, component) for rc in ref.RISK_CLASSES for component in ref.COMPONENTS]
    assert [row[:2] for row in rows] == [*classes, ("SBM total", None)]
    summary = dict(row[:2] for row in sheet_rows(lo_default_run, "Out_Summary"))
    ws = lo_default_run["Results"]
    heading = FIRST_DATA_ROW + len(rows) + 1
    assert ws.cell(heading, FIRST_COL).value == requirement["name"]
    for offset, item in enumerate(requirement["items"], start=1):
        key = item["meaning"].split("`")[1]
        assert ws.cell(heading + offset, FIRST_COL).value == item["key"]
        value = ws.cell(heading + offset, FIRST_COL + 2).value
        assert value == summary[key] if item["type"] == "code" else close(value, summary[key]), item["key"]
    note = ws.cell(heading + len(requirement["items"]) + 2, FIRST_COL).value
    assert str(note).startswith("Last run ") and note.endswith("0 error(s), 0 warning(s) on Log")


def test_output_rows_and_codes_are_those_of_the_contract(lo_default_run, contract_run):
    rows = sheet_rows(lo_default_run, "Out_RiskClass")
    keys = [(rc, component, scenario) for rc in ref.RISK_CLASSES for component in ref.COMPONENTS
            for scenario in ref.SCENARIOS]
    assert [row[:3] for row in rows] == keys
    assert all(row[3] >= 0 and row[5] in ("Y", "N") for row in rows)
    for row in sheet_rows(lo_default_run, "Out_Buckets"):
        assert row[:3] in keys and row[4] >= 0 and row[6] >= 1, row
        assert set(str(row[7] or "").split(";")) - {""} <= BUCKET_NOTES, row
    drc_buckets = table_rows(lo_default_run, "Out_DRC", OUTPUTS["Out_DRC"]["tables"][1])
    first, last = iv.table_rows(openpyxl.load_workbook(build_template.TEMPLATE)["P_DRC"], "DRC_BUCKETS")
    assert [row[0] for row in drc_buckets] == ["CORP", "SOV", "LGM"] and last - first + 1 == len(drc_buckets)
    assert all(0 <= row[3] <= 1 and row[6] >= 0 for row in drc_buckets)
    codes = {rule["code"] for sheet in DATA["inputs"] for rule in sheet["rules"]}
    codes |= {line["code"] for line in DATA["run_findings"]}
    for wb in (lo_default_run, contract_run[0]):
        for row in log_rows(wb):
            assert row[0] in ("INFO", "WARN", "ERROR") and row[5] in codes and row[7] == row[5].split("-")[0], row
            assert (row[3] is None) == (" row " not in row[1]), row


def test_the_empty_note_is_the_one_the_other_tests_expect():
    assert DATA["empty"]["no_results"] == NO_RESULTS
