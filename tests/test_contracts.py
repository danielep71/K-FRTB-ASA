"""The contracts against the template, the VBA engine and the reference (#474).

docs/contracts.json names every input column, the rules that reject a row,
every table of settings and parameters with the rules that stop the run, and
every output column. tools/contracts.py compares it with the VBA source; the
tests here compare it with what happens:

* the template's data validation is the cell rule of each column;
* the reference skips every example row a rule rejects, and reads an accepted
  or kept row as its plain equivalent;
* the VBA engine, run in LibreOffice on the sample with every example row
  added, logs each row with its code, field and message and nothing else, and
  agrees with the reference; Validate inputs logs the same lines;
* every example of a table of settings or parameters, run in LibreOffice on
  the default workbook, stops the run with the message of its rule, or
  finishes and agrees with the reference;
* a run writes the columns and rows of the output contracts.
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

import openpyxl
import pytest

import acceptance_cases as cases
import build_template
import contracts
import frtb_reference as ref
import input_validation as iv
import lo_runner
import traceability
from regulatory_defaults import build_params
from test_numeric_contract import NO_RESULTS
from test_vba_engine import FIRST_COL, FIRST_DATA_ROW, close, log_rows, reconcile, sheet_rows

DATA = contracts.load(contracts.ROOT)
INPUTS: dict[str, dict[str, Any]] = {sheet["sheet"]: sheet for sheet in DATA["inputs"]}
OUTPUTS: dict[str, dict[str, Any]] = {output["sheet"]: output for output in DATA["outputs"]}
REFERENCE_INPUT = {"In_Delta": "delta", "In_Vega": "vega", "In_Curvature": "curvature", "In_DRC": "drc",
                   "In_DRC_SEC": "drc_sec", "In_RRAO": "rrao"}
#: A row that would be logged if the run read it: it sits below a blank row
BELOW_THE_GAP: dict[str, list[Any]] = {
    "In_Delta": ["GAP", "RATES", "EUR", "NAME_X", None, 5, 1000],
    "In_Vega": ["GAP", "RATES", "EUR", "NAME_X", None, 1, 5, 1000],
    "In_Curvature": ["GAP", "RATES", "EUR", "NAME_X", None, 1000, 800, None],
    "In_DRC": ["GAP", "OBLIGOR_GAP", "BANK", "CQS2", "SENIOR", 1000, 1000, 1, None],
    "In_DRC_SEC": ["GAP", "NCTP", "POOL_GAP", "A", "CORPORATE", None, 0.2, None, 1000, 1, None],
    "In_RRAO": ["GAP", "STRUCTURED", 1000],
}
BUCKET_NOTES = {"UP", "DOWN", "OTHER", "ALT_SB", "ADDED"}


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


def figures(result: dict[str, Any]) -> dict[str, Any]:
    """The result without its completeness, which counts the rows left out (#640)."""
    return {key: value for key, value in result.items() if key != "completeness"}


@pytest.mark.parametrize("item", rejections(), ids=case_id)
def test_reference_follows_each_rule(item):
    sheet, rule, case = item
    result = reference_result(sheet, case["rows"])
    empty = figures(reference_result())
    if rule["effect"] == contracts.KEPT:
        equivalent = reference_result(sheet, case["equivalent"])
        assert same(figures(result), figures(equivalent))
        assert not same(figures(result), empty), "the equivalent rows add nothing either"
        assert result["completeness"] == equivalent["completeness"]
    else:
        assert same(figures(result), empty), "the reference used a row the rule rejects"
        assert result["completeness"]["RESULT_STATUS"] == "INCOMPLETE" and result["completeness"]["REJECTED_ROWS"] > 0


@pytest.mark.parametrize("sheet, accepted", [(sheet["sheet"], accepted) for sheet in DATA["inputs"]
                                             for accepted in sheet["accepted"]],
                         ids=lambda value: value["what"][:40] if isinstance(value, dict) else value)
def test_reference_reads_an_accepted_row_as_its_equivalent(sheet, accepted):
    result = reference_result(sheet, accepted["rows"])
    assert same(result, reference_result(sheet, accepted["equivalent"]))
    assert not same(figures(result), figures(reference_result())), "the rows add nothing"
    assert result["completeness"] == {"RESULT_STATUS": "COMPLETE", "REJECTED_ROWS": 0}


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
    assert run_lines == ["RUN-STARTED", "RUN-TREATMENT", "RUN-FINISHED"]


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
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC"):
        assert sheet_rows(wb, name) == sheet_rows(lo_default_run, name), name
    assert sheet_rows(wb, "Out_Summary") != sheet_rows(contract_run[0], "Out_Summary")


# --------------------------------------------------------------------------
# The settings and the parameters
# --------------------------------------------------------------------------
PARAMETERS: dict[str, Any] = DATA["parameters"]
#: The run raises its own errors with this number; the host's errors have a positive one
STOPPED = "Error -2147219456: "
RUN_OUTPUTS = ("Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC")
#: A cleared data row is cleared over this many columns, more than any table has
CLEARED_COLUMNS = 20
LOG_ROWS = 200


def parameter_examples() -> list[dict[str, Any]]:
    """Every example of the settings and the parameters: its edits, a name, its kind and the table they default to."""
    found: list[dict[str, Any]] = []
    for number, rule in enumerate(PARAMETERS["stops"], start=1):
        found += [{**case, "name": f"every-table-{number}.{position}", "kind": "stop", "place": ("", "")}
                  for position, case in enumerate(rule["cases"], start=1)]
    for table in PARAMETERS["tables"]:
        place = (table["sheet"], table["table"])
        for number, rule in enumerate(table["rules"], start=1):
            found += [{**case, "name": f"{place[1]}-{number}.{position}", "kind": "stop", "place": place}
                      for position, case in enumerate(rule["cases"], start=1)]
        found += [{**item, "name": f"{place[1]}-accepted-{position}", "kind": "accepted", "place": place}
                  for position, item in enumerate(table["accepted"], start=1)]
    return found


EXAMPLES = parameter_examples()


def examples(kind: str) -> list[dict[str, Any]]:
    return [example for example in EXAMPLES if example["kind"] == kind]


def example_name(example: dict[str, Any]) -> str:
    return str(example["name"])


def edited(path, edits: list[dict[str, Any]], place: tuple[str, str]):
    """The workbook with the edits of an example: cells of a table set to a value, or data rows of it cleared."""
    wb = openpyxl.load_workbook(path)
    for edit in edits:
        ws = wb[edit.get("sheet", place[0])]
        header = iv.table_rows(ws, edit.get("table", place[1]))[0] - 1
        if "clear" in edit:
            for row in range(edit["clear"][0], edit["clear"][1] + 1):
                for column in range(FIRST_COL, FIRST_COL + CLEARED_COLUMNS):
                    ws.cell(header + row, column).value = None
        else:
            ws.cell(header + edit["row"], FIRST_COL + edit["column"] - 1).value = edit["value"]
    return wb


def _document_cells(doc, edits: list[dict[str, Any]], place: tuple[str, str]) -> Iterator[Any]:
    """(sheet, cell, new value) for every cell the edits touch, in the open LibreOffice document."""
    for edit in edits:
        ws = doc.Sheets.getByName(edit.get("sheet", place[0]))
        tag = f"[{edit.get('table', place[1])}]"
        column = ws.getCellRangeByPosition(FIRST_COL - 1, 0, FIRST_COL - 1, 999).getDataArray()
        header = next(row for row, (cell,) in enumerate(column) if isinstance(cell, str) and cell.startswith(tag)) + 1
        if "clear" in edit:
            for row in range(edit["clear"][0], edit["clear"][1] + 1):
                for offset in range(CLEARED_COLUMNS):
                    yield ws, ws.getCellByPosition(FIRST_COL - 1 + offset, header + row), None
        else:
            yield ws, ws.getCellByPosition(FIRST_COL - 2 + edit["column"], header + edit["row"]), edit["value"]


def _content(cell) -> tuple[str, Any]:
    """What a cell of the document holds, in the form _write puts back."""
    kind = cell.getType().value
    if kind == "TEXT":
        return kind, cell.getString()
    return (kind, cell.getValue()) if kind == "VALUE" else (kind, cell.getFormula())


def _write(ws, cell, kind: str, value: Any) -> None:
    """Write text, a number, a formula or nothing to a cell; a protected sheet is opened for the write only."""
    protected = ws.isProtected()
    if protected:
        ws.unprotect("")
    if kind == "TEXT":
        cell.setString(value)
    elif kind == "VALUE":
        cell.setValue(value)
    else:
        cell.setFormula(value)
    if protected:
        ws.protect("")


def _log(doc) -> list[tuple[Any, ...]]:
    """The lines of the Log of the document, with None for an empty cell, as log_rows gives them."""
    rows = doc.Sheets.getByName("Log").getCellRangeByPosition(
        FIRST_COL - 1, FIRST_DATA_ROW - 1, FIRST_COL + 6, FIRST_DATA_ROW + LOG_ROWS).getDataArray()
    return [tuple(None if value == "" else value for value in row) for row in rows if row[0] != ""]


def _first_cells(doc) -> dict[str, tuple[Any, ...]]:
    """The first cell of the first two data rows of every output of a run."""
    cells = {}
    for name in RUN_OUTPUTS:
        rows = doc.Sheets.getByName(name).getCellRangeByPosition(
            FIRST_COL - 1, FIRST_DATA_ROW - 1, FIRST_COL - 1, FIRST_DATA_ROW).getDataArray()
        cells[name] = tuple(row[0] for row in rows)
    return cells


@pytest.fixture(scope="module")
def parameter_runs(lo_default_path, tmp_path_factory):
    """What every example of the settings and the parameters does, from one LibreOffice session.

    The session opens the default workbook once. For each example it writes the
    edits to the cells of the document, runs, reads the Log and the outputs,
    and puts the cells back, so that every example starts from the default
    workbook: test_the_examples_leave_the_default_workbook_as_it_was checks
    it. A session per example gives the same lines and takes five times as
    long.
    """
    from com.sun.star.beans import PropertyValue  # noqa: PLC0415 - only available where LibreOffice is installed

    folder = tmp_path_factory.mktemp("parameters")
    excel = PropertyValue()
    excel.Name, excel.Value = "FilterName", "Calc MS Excel 2007 XML"
    runs: dict[str, Any] = {}

    def session(doc) -> None:
        macros = [doc.getScriptProvider().getScript(
            f"vnd.sun.star.script:Standard.M_Main.{name}?language=Basic&location=document")
            for name in ("RunFRTB_Silent", "ValidateInputs_Silent")]
        for example in EXAMPLES:
            record: dict[str, Any] = {"before": _first_cells(doc)}
            saved = []
            for ws, cell, value in _document_cells(doc, example["edits"], example["place"]):
                saved.append((ws, cell, _content(cell)))
                if value is None:
                    _write(ws, cell, "EMPTY", "")
                else:
                    _write(ws, cell, *(("TEXT", value) if isinstance(value, str) else ("VALUE", float(value))))
            if example["kind"] == "stop":
                macros[1].invoke((), (), ())
                record["validation"], record["validated"] = _log(doc), _first_cells(doc)
            macros[0].invoke((), (), ())
            record["log"], record["outputs"] = _log(doc), _first_cells(doc)
            if example["kind"] == "accepted":
                record["path"] = folder / f"{example['name']}.xlsx"
                doc.storeToURL(record["path"].as_uri(), (excel,))
            for ws, cell, content in reversed(saved):
                _write(ws, cell, *content)
            runs[example["name"]] = record
        macros[0].invoke((), (), ())

    restored = folder / "restored.xlsx"
    assert lo_runner.run(restored, [], input_book=lo_default_path, post_process=session) == []
    runs["restored"] = openpyxl.load_workbook(restored, data_only=True)
    return runs


def test_cell_rules_of_the_settings_follow_the_contract():
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    first, last = iv.table_rows(wb["Control"], "SETTINGS")
    stored = {}
    for rule in iv.read_rules(build_template.TEMPLATE):
        if rule.sheet == "Control":
            left, top, right, bottom = (int(edge or 0) for edge in openpyxl.utils.range_boundaries(rule.sqref))
            stored.update({(row, column): (rule.kind, rule.alert)
                           for row in range(top, bottom + 1) for column in range(left, right + 1)})
    keys = next(table for table in PARAMETERS["tables"] if table["table"] == "SETTINGS")["keys"]
    assert last - first + 1 == len(keys)
    assert stored == {(first + position, FIRST_COL + 1): (key["validation"]["kind"], key["validation"]["alert"])
                      for position, key in enumerate(keys)}
    assert not [key for table in PARAMETERS["tables"] if table["sheet"] != "Control"
                for key in table["keys"] if "validation" in key], "only the settings have cell rules of their own"


def test_every_table_has_examples_of_what_stops_it_or_says_why_not():
    rules = PARAMETERS["stops"] + [rule for table in PARAMETERS["tables"] for rule in table["rules"]]
    assert all(rule["cases"] or rule["guard"] for rule in rules + PARAMETERS["other_stops"])
    assert [rule["procedure"] for rule in rules if not rule["cases"]] == ["CORE_Params.GirrRiskWeight",
                                                                          "CORE_Params.CsrRiskWeight"]
    assert len({example["name"] for example in EXAMPLES}) == len(EXAMPLES)


# The warnings of the comparison with the delivered parameters (#534)
DELIVERED_CODES = ("PARAM-MODIFIED", "PARAM-ADDED", "PARAM-REMOVED", "PARAM-TABLE-NOT-DELIVERED",
                   "PARAM-DELIVERED-MISSING")


@pytest.mark.parametrize("example", examples("stop"), ids=example_name)
def test_a_table_that_breaks_a_rule_stops_the_run_with_its_message(parameter_runs, example):
    record = parameter_runs[example["name"]]
    message = STOPPED + example["message"]
    # A rule checked once the parameters are loaded stops the run after the line of the treatments
    # (#669) and the comparison with the delivered values, whose warnings stay on the Log (#534)
    log = [line for line in record["log"] if line[5] not in DELIVERED_CODES]
    validation = [line for line in record["validation"] if line[5] not in DELIVERED_CODES]
    assert [line[5] for line in log] in (["RUN-STARTED", "RUN-FAILED"], ["RUN-STARTED", "RUN-TREATMENT", "RUN-FAILED"])
    assert log[-1] == ("ERROR", "RunFRTB", message, None, None, "RUN-FAILED", None, "RUN")
    # The outputs of the run before it do not stay behind
    note = DATA["empty"]["no_results"]
    assert record["outputs"] == {"Results": (DATA["empty"]["failed"] + example["message"], ""),
                                 **{name: (note, "") for name in RUN_OUTPUTS[1:]}}
    assert [line[5] for line in validation] == ["RUN-VALIDATION-STARTED", "RUN-VALIDATION-FAILED"]
    assert validation[1] == ("ERROR", "ValidateInputs", message, None, None, "RUN-VALIDATION-FAILED", None, "RUN")
    assert record["validated"] == record["before"], "Validate inputs changed an output"



@pytest.mark.parametrize("example", examples("accepted"), ids=example_name)
def test_an_accepted_shape_runs_and_agrees_with_the_reference(parameter_runs, lo_default_path, example):
    record = parameter_runs[example["name"]]
    assert record["log"][-1][5] == "RUN-FINISHED"
    logged = example.get("logged")
    expected = [(logged["level"], logged["source"], logged["message"], None, logged["reference"], logged["code"],
                 logged["field"], "PARAM")] if logged else []
    assert [line for line in record["log"] if line[7] == "PARAM" and line[5] not in DELIVERED_CODES] == expected
    result = openpyxl.load_workbook(record["path"], data_only=True)
    assert reconcile(result) == []
    # The edit differs from the delivered values as the reference says, line by line (#534)
    _, differences = ref.parameter_findings(result)
    assert [(line[1], line[2], line[4] or "", line[5], line[6])
            for line in record["log"] if line[5] in DELIVERED_CODES] == differences
    if "same_as" in example:
        results = [ref.run(ref.params_from_workbook(wb), ref.inputs_from_workbook(wb))
                   for wb in (edited(lo_default_path, edits, example["place"])
                              for edits in (example["edits"], example["same_as"]))]
        assert same(results[0], results[1])


def test_the_examples_leave_the_default_workbook_as_it_was(parameter_runs, lo_default_run):
    wb = parameter_runs["restored"]
    for name in traceability.PARAMETER_SHEETS:
        cells = [{cell.coordinate: cell.value for row in book[name].iter_rows() for cell in row if cell.value is not None}
                 for book in (wb, lo_default_run)]
        assert cells[0] == cells[1], name
    assert reconcile(wb) == []
    assert [row[5] for row in log_rows(wb)] == ["RUN-STARTED", "RUN-TREATMENT", "RUN-FINISHED"]
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC"):
        # The time of each run is its own (#611)
        rows = [[row for row in sheet_rows(book, name) if row[0] != "LAST_RUN"] for book in (wb, lo_default_run)]
        assert same(rows[0], rows[1]), name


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
        assert isinstance(row[1], str if item["type"] in ("code", "text") else (int, float)), item["key"]
    result = ref.run(ref.params_from_workbook(lo_default_run), ref.inputs_from_workbook(lo_default_run))
    assert list(result["summary"]) == [item["key"] for item in items
                                       if item["key"] not in ("ERRORS", "WARNINGS", "PARAMETERS", "LAST_RUN",
                                                              "RESULT_STATUS", "REJECTED_ROWS", "COM_SPOT_TENOR",
                                                              "OFFSHORE_CCY_MAP")]
    # The treatments are those of the settings the reference reads (#669)
    p = ref.params_from_workbook(lo_default_run)
    assert (dict(row[:2] for row in rows)["COM_SPOT_TENOR"], dict(row[:2] for row in rows)["OFFSHORE_CCY_MAP"]) == \
        (p.com_spot_tenor, "TRUE" if p.offshore_ccy_map else "FALSE")
    # The completeness of the results is that of the rows the reference leaves out (#640)
    assert {key: dict(row[:2] for row in rows)[key] for key in result["completeness"]} == result["completeness"]
    # The status of the parameters is that of the comparison with the delivered values (#534)
    assert dict(row[:2] for row in rows)["PARAMETERS"] == ref.parameter_findings(lo_default_run)[0]


def test_the_delivered_comparison_covers_the_columns_the_run_reads():
    # #534: each table the comparison walks is a table of the contract, keyed by its first columns, and
    # compares every other column the run reads; a list compares no column and a matrix every column
    import re
    source = (contracts.ROOT / "src" / "modules" / "CORE_Params.bas").read_text(encoding="cp1252")
    config = (contracts.ROOT / "src" / "modules" / "CORE_Config.bas").read_text(encoding="cp1252")
    sheets = dict(re.findall(r'Public Const (SH_\w+)\s+As String = "(\w+)"', config))
    registry = []
    for name, tag, keys, compared in re.findall(
            r'NameTable TableNames, TableCount, (SH_\w+), "(\w+)", "([\d,]*)", "([\d,*]*)"', source):
        columns = compared if compared == "*" else tuple(int(c) for c in compared.split(",") if c)
        registry.append((sheets[name], tag, tuple(int(k) for k in keys.split(",")), columns))
    assert registry == list(ref.PARAMETER_TABLES)
    tables = {(table["sheet"], table["table"]): table for table in DATA["parameters"]["tables"]}
    assert sorted(entry[:2] for entry in registry) == sorted(tables)
    for sheet, tag, keys, compared in registry:
        table = tables[(sheet, tag)]
        read = tuple(number for number, column in enumerate(table["columns"], start=1) if column["read"])
        if table["kind"] == "matrix":
            assert (keys, compared, read) == ((1,), "*", (1, 2)), tag
        elif table["kind"] == "list":
            assert (keys, compared, read) == ((1,), (), (1,)), tag
        else:
            assert tuple(sorted(keys + compared)) == read, tag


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
