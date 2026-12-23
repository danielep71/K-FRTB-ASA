# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The contracts name only what the VBA source and the template have (#474).

The contracts of the repository must pass, and one deliberate defect of each
kind must fail: a contract without its fields, a rule the VBA does not log or
logs with another level, field or message, a Log code no contract names, a
column or a row the workbook does not have, a table of settings or parameters
that the template does not show or the loaders do not read as the contract
says, a message the VBA raises without a rule that stops the run, a name that
does not exist, and a document that no longer matches the contracts.
"""

from __future__ import annotations

import contextlib
import copy
import io
import json
import shutil
import sys
import tempfile
import unittest
import unittest.mock
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import contracts  # noqa: E402
import traceability  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]
DATA = contracts.load(ROOT)
KNOWN = contracts.known_facts(ROOT)


def sheet(data: dict[str, Any], name: str) -> dict[str, Any]:
    found: dict[str, Any] = next(item for item in data["inputs"] + data["outputs"] if item["sheet"] == name)
    return found


def rule(data: dict[str, Any], name: str, code: str) -> dict[str, Any]:
    found: dict[str, Any] = next(item for item in sheet(data, name)["rules"] if item["code"] == code)
    return found


def table(data: dict[str, Any], tag: str) -> dict[str, Any]:
    found: dict[str, Any] = next(item for item in data["parameters"]["tables"] if item["table"] == tag)
    return found


def key(data: dict[str, Any], tag: str, name: str) -> dict[str, Any]:
    found: dict[str, Any] = next(item for item in table(data, tag)["keys"] if item["key"] == name)
    return found


def replace_line(old: str, new: str, procedure: str) -> Any:
    """A change of the VBA code lines: one text of one procedure replaced by another."""
    def change(bodies: dict[str, list[str]]) -> None:
        lines = bodies[procedure]
        assert sum(old in line for line in lines) == 1, old
        bodies[procedure] = [line.replace(old, new) for line in lines]
    return change


def errors(change: Any = None, source: Any = None, template: Any = None) -> list[str]:
    """The errors of the repository's contracts after a change of them, of the VBA code lines or of the template."""
    data = copy.deepcopy(DATA)
    known = dict(KNOWN)
    if change is not None:
        change(data)
    if template is not None:
        known["template"] = {name: dict(cells) for name, cells in KNOWN["template"].items()}
        template(known["template"])
    if source is not None:
        known["bodies"] = {name: list(lines) for name, lines in KNOWN["bodies"].items()}
        source(known["bodies"])
    return contracts.validate(data, known)


class RepositoryContracts(unittest.TestCase):
    def test_the_contracts_of_the_repository_are_sound(self) -> None:
        self.assertEqual(errors(), [])

    def test_the_document_matches_the_contracts(self) -> None:
        self.assertEqual((ROOT / contracts.DOCUMENT).read_text(encoding="utf-8"), contracts.render(DATA))

    def test_every_input_and_output_sheet_has_a_contract(self) -> None:
        self.assertEqual([item["sheet"] for item in DATA["inputs"]],
                         ["In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO"])
        self.assertEqual({item["sheet"] for item in DATA["outputs"]},
                         {"Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC", "Log"})

    def test_every_log_call_of_the_source_has_a_code_of_the_contracts(self) -> None:
        calls = contracts.findings(KNOWN["bodies"])
        named = {item["code"] for name in DATA["inputs"] for item in name["rules"]}
        named |= {line["code"] for line in DATA["run_findings"]}
        self.assertGreater(len(calls), 50)
        self.assertEqual({call["code"] for call in calls}, named)

    def test_every_rule_has_an_example_row_for_each_field_it_names(self) -> None:
        for item in DATA["inputs"]:
            for found in item["rules"]:
                fields = {case["logged"]["field"] for case in found["cases"]}
                self.assertEqual(fields, set(found["fields"]), (item["sheet"], found["code"]))


class Shape(unittest.TestCase):
    def test_a_missing_part_fails(self) -> None:
        self.assertEqual(errors(lambda data: data.pop("empty")), ["docs/contracts.json: missing field empty"])

    def test_a_column_without_a_field_fails(self) -> None:
        self.assertIn("In_Delta.RiskClass: missing field unit",
                      errors(lambda data: sheet(data, "In_Delta")["columns"][1].pop("unit")))

    def test_an_unknown_field_of_a_column_fails(self) -> None:
        self.assertIn("In_Delta.RiskClass: unknown field note",
                      errors(lambda data: sheet(data, "In_Delta")["columns"][1].update(note="x")))

    def test_an_unknown_type_fails(self) -> None:
        self.assertIn("In_Delta.RiskClass: unknown type 'date'",
                      errors(lambda data: sheet(data, "In_Delta")["columns"][1].update(type="date")))

    def test_an_unknown_cell_rule_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            sheet(data, "In_Delta")["columns"][1]["validation"] = {"kind": "list", "alert": "information"}

        self.assertTrue(any("unknown cell rule" in error for error in errors(change)))

    def test_a_column_used_twice_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            columns = sheet(data, "In_RRAO")["columns"]
            columns[2]["field"] = columns[1]["field"]

        self.assertIn("In_RRAO: a column key is used twice", errors(change))

    def test_a_code_of_another_form_fails(self) -> None:
        found = errors(lambda data: rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN").update(code="CATEGORY"))
        self.assertTrue(any("the code is not ORIGIN-WHAT" in error for error in found), found)

    def test_a_code_used_twice_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            rules = sheet(data, "In_RRAO")["rules"]
            rules[1]["code"] = rules[0]["code"]

        self.assertIn("In_RRAO: a code is used twice", errors(change))

    def test_an_error_that_keeps_the_row_fails(self) -> None:
        found = errors(lambda data: rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN").update(effect=contracts.KEPT))
        self.assertTrue(any("does not go with effect" in error for error in found), found)

    def test_a_field_that_is_not_a_column_fails(self) -> None:
        found = errors(lambda data: rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")["fields"].append("Bucket"))
        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN: the fields are not columns of the sheet", found)

    def test_a_rule_without_an_example_row_fails(self) -> None:
        found = errors(lambda data: rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN").update(cases=[]))
        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN: no example row", found)

    def test_an_example_with_a_message_of_another_rule_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")["cases"][0]["logged"]["message"] = "Something else"

        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN case 1: the message is not a message of the rule",
                      errors(change))

    def test_an_example_with_a_field_of_another_rule_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")["cases"][0]["logged"]["field"] = "GrossNotional"

        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN case 1: the field GrossNotional is not a field of the rule",
                      errors(change))

    def test_an_example_wider_than_the_sheet_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")["cases"][0]["rows"][0] += [1, 1, 1]

        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN case 1: a row has more cells than the sheet has columns",
                      errors(change))

    def test_an_equivalent_of_a_skipped_row_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            case = rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")["cases"][0]
            case["equivalent"] = case["rows"]

        found = errors(change)
        self.assertTrue(any("an equivalent goes with a kept row" in error for error in found), found)

    def test_an_example_that_names_an_earlier_rule_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            rules = sheet(data, "In_RRAO")["rules"]
            rules[-1]["cases"][0]["also"] = rules[0]["code"]

        found = errors(change)
        self.assertTrue(any("is not a later rule of the sheet" in error for error in found), found)

    def test_a_warning_before_a_rejection_is_an_earlier_warning_of_the_sheet(self) -> None:
        def cases(data: dict[str, Any]) -> list[dict[str, Any]]:
            found: list[dict[str, Any]] = [case for case in rule(data, "In_Delta", "SBM-QUALIFIER-REQUIRED")["cases"]
                                           if "warned" in case]
            return found

        self.assertEqual(len(cases(DATA)), 1)
        found = errors(lambda data: cases(data)[0]["warned"].update(code="SBM-COM-TENOR"))
        self.assertIn("In_Delta SBM-QUALIFIER-REQUIRED: SBM-COM-TENOR is not an earlier warning of the sheet, "
                      "or the row is kept", found)
        found = errors(lambda data: cases(data)[0]["warned"].update(message="Another text"))
        self.assertIn("In_Delta SBM-QUALIFIER-REQUIRED: the warning is not the field and the message of "
                      "SBM-COM-SPOT-VERTEX", found)
        found = errors(lambda data: cases(data)[0]["warned"].pop("field"))
        self.assertTrue(any("warned: missing field field" in error for error in found), found)

    def test_an_id_used_twice_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            cases = [case for found in sheet(data, "In_RRAO")["rules"] for case in found["cases"]]
            cases[1]["rows"][0][0] = cases[0]["rows"][0][0]

        found = errors(change)
        self.assertTrue(any("is used twice" in error for error in found), found)

    def test_an_output_column_without_its_meaning_fails(self) -> None:
        found = errors(lambda data: sheet(data, "Log")["tables"][0]["columns"][0].pop("meaning"))
        self.assertTrue(any("missing field meaning" in error for error in found), found)

    def test_a_run_line_with_an_unknown_level_fails(self) -> None:
        found = errors(lambda data: data["run_findings"][0].update(level="DEBUG"))
        self.assertTrue(any("unknown level 'DEBUG'" in error for error in found), found)

    def test_contracts_without_inputs_are_not_loaded(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            (Path(folder) / "docs").mkdir()
            (Path(folder) / contracts.CONTRACTS).write_text('{"inputs": []}', encoding="utf-8")
            with self.assertRaises(ValueError):
                contracts.load(Path(folder))


class Findings(unittest.TestCase):
    def test_a_rule_the_source_does_not_log_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            found = rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")
            found["code"] = "RRAO-CATEGORY-OTHER"

        found = errors(change)
        self.assertIn("In_RRAO: the VBA never logs RRAO-CATEGORY-OTHER", found)
        self.assertIn("In_RRAO: no rule for RRAO-CATEGORY-UNKNOWN, which CORE_RRAO.RunRRAO logs", found)

    def test_a_code_no_contract_names_fails(self) -> None:
        def source(bodies: dict[str, list[str]]) -> None:
            bodies["CORE_RRAO.RunRRAO"].append(
                'LogMessage "ERROR", "In_RRAO row " & R, "New rule", R, Id, findingCode:="RRAO-NEW", '
                'findingField:="GrossNotional"')

        self.assertIn("In_RRAO: no rule for RRAO-NEW, which CORE_RRAO.RunRRAO logs", errors(source=source))

    def test_a_code_of_another_procedure_no_contract_names_fails(self) -> None:
        def source(bodies: dict[str, list[str]]) -> None:
            bodies["M_Main.ExecuteRun"].append('LogMessage "INFO", "Run", "Half way", findingCode:="RUN-HALF"')

        self.assertIn("run lines: no line for RUN-HALF, which M_Main.ExecuteRun logs", errors(source=source))

    def test_a_log_call_without_a_code_fails(self) -> None:
        def source(bodies: dict[str, list[str]]) -> None:
            bodies["CORE_RRAO.RunRRAO"].append('If Bad Then LogMessage "ERROR", "In_RRAO row " & R, "New rule", R, Id')

        self.assertIn("CORE_RRAO.RunRRAO: a LogMessage call without one findingCode", errors(source=source))

    def test_another_level_fails(self) -> None:
        def source(bodies: dict[str, list[str]]) -> None:
            name = "CORE_RRAO.RunRRAO"
            bodies[name] = [line.replace('LogMessage "ERROR"', 'LogMessage "WARN"')
                            if "RRAO-CATEGORY-UNKNOWN" in line else line for line in bodies[name]]

        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN: the VBA logs it as WARN", errors(source=source))

    def test_another_field_fails(self) -> None:
        found = errors(lambda data: rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")["fields"].append("GrossNotional"))
        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN: the VBA names the fields Category", found)

    def test_another_message_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            found = rule(data, "In_RRAO", "RRAO-CATEGORY-UNKNOWN")
            found["messages"] = ["Another text"]
            for case in found["cases"]:
                case["logged"]["message"] = "Another text"

        found = errors(change)
        self.assertIn("In_RRAO RRAO-CATEGORY-UNKNOWN: the VBA writes no message 'Another text'", found)
        self.assertTrue(any("no message of the contract is the VBA message" in error for error in found), found)

    def test_a_run_line_the_source_does_not_log_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["run_findings"].append({**data["run_findings"][0], "code": "RUN-PAUSED"})

        self.assertIn("run lines: the VBA never logs RUN-PAUSED", errors(change))

    def test_a_missing_run_line_fails(self) -> None:
        found = errors(lambda data: data["run_findings"].pop(0))
        self.assertTrue(any(error.startswith("run lines: no line for ") for error in found), found)

    def test_a_run_line_of_another_procedure_fails(self) -> None:
        found = errors(lambda data: data["run_findings"][0].update(procedure="M_Main.ExecuteValidation"))
        self.assertTrue(any("the VBA logs it as" in error for error in found), found)

    def test_a_message_matches_its_placeholders(self) -> None:
        pattern = contracts.message_pattern("Row {} of {}: skipped.")
        self.assertTrue(pattern.fullmatch("Row X of X: skipped."))
        self.assertFalse(pattern.fullmatch("Row X of X: kept."))

    def test_a_continued_line_is_one_call(self) -> None:
        lines = contracts.logical_lines('LogMessage "ERROR", "S", _\r\n    "Text " & A & ".", findingCode:="X-Y"\r\n')
        self.assertEqual(contracts.findings({"M.P": lines}),
                         [{"procedure": "M.P", "level": "ERROR", "code": "X-Y", "fields": [], "message": "Text {}."}])


class Workbook(unittest.TestCase):
    def test_another_input_column_fails(self) -> None:
        found = errors(lambda data: sheet(data, "In_RRAO")["columns"][3].update(field="Note"))
        self.assertTrue(any(error.startswith("In_RRAO: M_Setup builds the columns") for error in found), found)

    def test_a_missing_input_column_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            item = sheet(data, "In_Curvature")
            item["columns"].pop()

        found = errors(change)
        self.assertTrue(any(error.startswith("In_Curvature: M_Setup builds the columns") for error in found), found)
        self.assertTrue(any(error.startswith("In_Curvature: the template shows") for error in found), found)

    def test_another_caption_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            column = next(item for item in sheet(data, "In_Delta")["columns"] if item["caption"] != item["field"])
            column["caption"] = "Something else"

        found = errors(change)
        self.assertTrue(any("HeaderCaption shows" in error for error in found), found)
        self.assertTrue(any(error.startswith("In_Delta: the template shows") for error in found), found)

    def test_another_output_column_fails(self) -> None:
        found = errors(lambda data: sheet(data, "Out_RiskClass")["tables"][0]["columns"][0].update(field="Class"))
        self.assertTrue(any(error.startswith("Out_RiskClass: WriteOutputPlaceholder writes") for error in found),
                        found)
        self.assertTrue(any("no procedure writes the columns" in error for error in found), found)

    def test_a_missing_summary_item_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            table = next(item for item in sheet(data, "Out_Summary")["tables"] if item["items"])
            table["items"].pop()

        found = errors(change)
        self.assertTrue(any(error.startswith("Out_Summary Summary: the VBA writes the rows") for error in found),
                        found)

    def test_a_missing_row_of_results_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            table = next(item for item in sheet(data, "Results")["tables"] if item["items"])
            table["items"].pop(0)

        found = errors(change)
        self.assertTrue(any(error.startswith("Results Capital requirement: the VBA writes the rows")
                            for error in found), found)

    def test_rows_no_procedure_is_known_to_write_fail(self) -> None:
        def change(data: dict[str, Any]) -> None:
            sheet(data, "Out_DRC")["tables"][0]["items"] = [{"key": "A", "type": "number", "unit": "", "meaning": "x"}]

        found = errors(change)
        self.assertTrue(any("the check knows no procedure that writes its rows" in error for error in found), found)

    def test_another_note_of_an_empty_output_fails(self) -> None:
        found = errors(lambda data: data["empty"].update(no_results="Nothing yet."))
        self.assertIn("empty: the VBA writes no note 'Nothing yet.'", found)
        self.assertTrue(any("in its first data row" in error for error in found), found)


class ParameterShape(unittest.TestCase):
    def test_parameters_without_their_tables_fail(self) -> None:
        self.assertIn("parameters: missing field tables", errors(lambda data: data["parameters"].pop("tables")))

    def test_an_unknown_kind_of_table_fails(self) -> None:
        self.assertIn("P_General [VEGA_RW]: unknown kind 'grid'",
                      errors(lambda data: table(data, "VEGA_RW").update(kind="grid")))

    def test_a_table_without_a_field_fails(self) -> None:
        self.assertIn("P_General [VEGA_RW]: missing field rows", errors(lambda data: table(data, "VEGA_RW").pop("rows")))

    def test_an_unknown_type_of_column_fails(self) -> None:
        self.assertIn("P_General [VEGA_RW]: unknown type 'ratio'",
                      errors(lambda data: table(data, "VEGA_RW")["columns"][2].update(type="ratio")))

    def test_keys_on_a_table_of_another_kind_fail(self) -> None:
        def change(data: dict[str, Any]) -> None:
            table(data, "VEGA_RW")["keys"] = copy.deepcopy(table(data, "VEGA")["keys"])
        self.assertIn("P_General [VEGA_RW]: keys go with a Code | Value table, and only with one", errors(change))
        self.assertIn("P_General [VEGA]: keys go with a Code | Value table, and only with one",
                      errors(lambda data: table(data, "VEGA").update(keys=[])))

    def test_a_key_used_twice_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            keys = table(data, "FX_PARAMS")["keys"]
            keys.append(copy.deepcopy(keys[0]))
        self.assertIn("P_FX [FX_PARAMS]: a key is used twice", errors(change))

    def test_a_key_of_an_unknown_type_or_cell_rule_fails(self) -> None:
        self.assertIn("P_FX [FX_PARAMS] RW: unknown type 'ratio'",
                      errors(lambda data: key(data, "FX_PARAMS", "RW").update(type="ratio")))
        self.assertIn("P_FX [FX_PARAMS] RW: required is not true or false",
                      errors(lambda data: key(data, "FX_PARAMS", "RW").update(required="yes")))
        found = errors(lambda data: key(data, "SETTINGS", "REPORTING_CCY").update(
            validation={"kind": "list", "alert": "warning"}))
        self.assertTrue(any("REPORTING_CCY: unknown cell rule" in error for error in found), found)

    def test_a_rule_without_examples_and_without_a_reason_fails(self) -> None:
        expected = "Control [SETTINGS] rule 1: a rule has examples, or says why it has none"
        self.assertIn(expected, errors(lambda data: table(data, "SETTINGS")["rules"][0].update(cases=[])))
        self.assertIn(expected, errors(lambda data: table(data, "SETTINGS")["rules"][0].update(guard="Not run")))
        self.assertIn("parameters other_stops 1: a rule has examples, or says why it has none",
                      errors(lambda data: data["parameters"]["other_stops"][0].update(guard=" ")))

    def test_an_example_with_the_message_of_another_rule_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            table(data, "SETTINGS")["rules"][0]["cases"][0]["message"] = "Table [SETTINGS] not found on sheet Control"
        self.assertIn("Control [SETTINGS] rule 1 case 1: the message is not a message of the rule", errors(change))

    def test_a_rule_whose_message_names_another_table_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            found = table(data, "AGGREGATION")["rules"][0]
            found["messages"] = [text.replace("[AGGREGATION]", "[VEGA]") for text in found["messages"]]
        found = errors(change)
        self.assertTrue(any("P_General [AGGREGATION] rule 1: the message" in error
                            and error.endswith("names another table") for error in found), found)

    def test_an_edit_of_another_form_fails(self) -> None:
        def with_edit(edit: dict[str, Any]) -> list[str]:
            return errors(lambda data: table(data, "SETTINGS")["rules"][0]["cases"][0].update(edits=[edit]))
        label = "Control [SETTINGS] rule 1 case 1"
        self.assertIn(f"{label}: an edit is neither a cell with its value nor rows to clear", with_edit({"row": 1}))
        self.assertIn(f"{label}: an edit is not a row from -1, a column from 1 and a value",
                      with_edit({"row": -2, "column": 1, "value": 1}))
        self.assertIn(f"{label}: an edit is not a row from -1, a column from 1 and a value",
                      with_edit({"row": 1, "column": 1, "value": [1]}))
        self.assertIn(f"{label}: clear is not a first and a last data row", with_edit({"clear": [3, 1]}))
        self.assertIn(f"{label}: an edit does not name its sheet and its table",
                      with_edit({"row": 1, "column": 1, "value": 1, "sheet": "Control"}))
        self.assertIn(f"{label}: the edits are not a list of edits",
                      errors(lambda data: table(data, "SETTINGS")["rules"][0]["cases"][0].update(edits=[])))

    def test_an_edit_of_a_rule_of_every_table_names_its_table(self) -> None:
        def change(data: dict[str, Any]) -> None:
            del data["parameters"]["stops"][0]["cases"][0]["edits"][0]["table"]
            del data["parameters"]["stops"][0]["cases"][0]["edits"][0]["sheet"]
        self.assertIn("parameters stops 1 case 1: an edit does not name its sheet and its table", errors(change))

    def test_an_edit_of_a_table_without_a_contract_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["parameters"]["stops"][0]["cases"][0]["edits"][0]["table"] = "EQ_EXTRA"
        self.assertIn("parameters: an edit names P_EQ [EQ_EXTRA], which is not a table of the contracts", errors(change))

    def test_a_table_with_a_list_of_shapes_that_are_not_guarded_fails(self) -> None:
        found = errors(lambda data: table(data, "SETTINGS").update(unguarded=[]))
        self.assertTrue(any(error.startswith("Control [SETTINGS]") and "unguarded" in error for error in found), found)

    def test_an_accepted_shape_with_a_line_the_run_does_not_write_fails(self) -> None:
        expected = "P_EQ [EQ_PARAMS] accepted 1: the logged line is not a line of the run with its level and its message"
        for change in ({"code": "PARAM-NO-SUCH-LINE"}, {"level": "ERROR"}, {"message": "Another message"}):
            with self.subTest(change=change):
                self.assertIn(expected, errors(
                    lambda data, change=change: table(data, "EQ_PARAMS")["accepted"][0]["logged"].update(change)))

    def test_a_table_with_two_contracts_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["parameters"]["tables"].append(copy.deepcopy(table(data, "VEGA")))
        self.assertIn("P_General [VEGA]: the table has two contracts", errors(change))


class ParameterTables(unittest.TestCase):
    def test_every_tagged_table_of_the_template_has_a_contract(self) -> None:
        shown = contracts.template_tables(KNOWN["template"])
        self.assertEqual(len(shown), 38)
        self.assertEqual(set(shown), {(item["sheet"], item["table"]) for item in DATA["parameters"]["tables"]})
        self.assertEqual({sheet for sheet, _ in shown}, set(traceability.PARAMETER_SHEETS))

    def test_a_table_without_a_contract_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["parameters"]["tables"].remove(table(data, "VEGA"))
        found = errors(change)
        self.assertIn("P_General [VEGA]: a table of the template without a contract", found)
        self.assertIn("P_General [VEGA]: a table CORE_Params.LoadGeneral reads without a contract", found)

    def test_a_contract_of_a_table_that_does_not_exist_fails(self) -> None:
        found = errors(lambda data: table(data, "VEGA").update(table="VEGA_ALPHA"))
        self.assertIn("P_General [VEGA_ALPHA]: the template has no such table", found)
        self.assertIn("P_General [VEGA_ALPHA]: no procedure reads the table", found)

    def test_a_table_the_template_lost_fails(self) -> None:
        def template(cells: dict[str, dict[tuple[int, int], str]]) -> None:
            place = next(place for place, text in cells["P_General"].items() if text.startswith("[VEGA]"))
            del cells["P_General"][place]
        self.assertIn("P_General [VEGA]: the template has no such table", errors(template=template))

    def test_another_caption_of_a_table_fails(self) -> None:
        found = errors(lambda data: table(data, "VEGA").update(title="Vega correlations"))
        self.assertIn("P_General [VEGA]: the template shows the caption 'Vega maturity correlation'", found)

    def test_another_header_fails(self) -> None:
        found = errors(lambda data: table(data, "VEGA_RW")["columns"][2].update(caption="Weight"))
        self.assertIn("P_General [VEGA_RW]: the template shows the header ['Risk class', 'Bucket', 'RW', 'Reference']",
                      found)
        found = errors(lambda data: table(data, "EQ_GAMMA")["columns"][0].update(caption="Group"))
        self.assertTrue(any(error.startswith("P_EQ [EQ_GAMMA]: the template shows the header") for error in found))

    def test_a_matrix_is_compared_by_its_first_caption_only(self) -> None:
        self.assertEqual(errors(lambda data: table(data, "EQ_GAMMA")["columns"][1].update(caption="(any)")), [])

    def test_another_loader_fails(self) -> None:
        found = errors(lambda data: table(data, "VEGA").update(procedure="CORE_Params.LoadGirr"))
        self.assertIn("P_General [VEGA]: CORE_Params.LoadGeneral reads the table", found)
        found = errors(lambda data: table(data, "VEGA").update(procedure="CORE_Params.LoadVega"))
        self.assertIn("P_General [VEGA]: no VBA procedure CORE_Params.LoadVega", found)

    def test_a_table_read_in_another_way_fails(self) -> None:
        source = replace_line('ParameterTable(tables, SH_P_GENERAL, "VEGA_RW"',
                              'ParameterKeyValues(tables, SH_P_GENERAL, "VEGA_RW"',
                              "CORE_Params.LoadGeneral")
        self.assertIn("P_General [VEGA_RW]: the VBA does not read the table as its kind says", errors(source=source))

    def test_a_key_the_contract_does_not_have_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            table(data, "FX_PARAMS")["keys"].remove(key(data, "FX_PARAMS", "GAMMA"))
        found = errors(change)
        keys = ["RW", "GAMMA", "SPECIFIED_DIVISOR", "CURVATURE_DIVISOR", "FIRST_ORDER_CROSSES"]
        self.assertIn(f"P_FX [FX_PARAMS]: CORE_Params.LoadFx reads the keys {keys}", found)
        self.assertIn(f"P_FX [FX_PARAMS]: the template has the keys {keys}", found)

    def test_a_key_the_source_no_longer_reads_fails(self) -> None:
        source = replace_line('KVNumber(KeyValues, "GAMMA", SH_P_FX)', "0.6", "CORE_Params.LoadFx")
        keys = ["RW", "SPECIFIED_DIVISOR", "CURVATURE_DIVISOR", "FIRST_ORDER_CROSSES"]
        self.assertIn(f"P_FX [FX_PARAMS]: CORE_Params.LoadFx reads the keys {keys}", errors(source=source))

    def test_a_key_read_as_another_type_fails(self) -> None:
        self.assertIn("P_FX [FX_PARAMS] FIRST_ORDER_CROSSES: the VBA reads it as a flag",
                      errors(lambda data: key(data, "FX_PARAMS", "FIRST_ORDER_CROSSES").update(type="number")))
        self.assertIn("P_General [VERTICES] GIRR_TENORS: the VBA reads it as a list",
                      errors(lambda data: key(data, "VERTICES", "GIRR_TENORS").update(type="code")))
        self.assertIn("Control [SETTINGS] REPORTING_CCY: the VBA reads it as a code",
                      errors(lambda data: key(data, "SETTINGS", "REPORTING_CCY").update(type="flag")))

    def test_a_key_that_is_required_in_another_way_fails(self) -> None:
        self.assertIn("P_FX [FX_PARAMS] FIRST_ORDER_CROSSES: the VBA needs its row",
                      errors(lambda data: key(data, "FX_PARAMS", "FIRST_ORDER_CROSSES").update(required=False)))
        self.assertIn("Control [SETTINGS] FX_CURVATURE_DIVISOR: the VBA does not need its row",
                      errors(lambda data: key(data, "SETTINGS", "FX_CURVATURE_DIVISOR").update(required=True)))
        self.assertIn("P_FX [FX_PARAMS] RW: the VBA needs its row",
                      errors(lambda data: key(data, "FX_PARAMS", "RW").update(required=False)))


class Stops(unittest.TestCase):
    def test_every_error_the_source_raises_is_a_rule(self) -> None:
        written = [item for item in contracts.raised(KNOWN["bodies"])
                   if item["procedure"].split(".")[0] not in contracts.OTHER_CONTRACTS]
        self.assertEqual(len(written), 95)
        self.assertTrue(all(item["message"] for item in written))
        parameters = DATA["parameters"]
        rules = parameters["stops"] + parameters["other_stops"] + [
            found for item in parameters["tables"] for found in item["rules"]]
        self.assertEqual({item["procedure"] for item in written}, {found["procedure"] for found in rules})
        self.assertEqual(sum(len(found["messages"]) for found in rules), 101)

    def test_a_rule_the_source_does_not_raise_fails(self) -> None:
        def change(data: dict[str, Any]) -> None:
            found = table(data, "SETTINGS")["rules"][0]
            found["messages"] = ["[SETTINGS] ({sheet}): MARKET_RISK_MULTIPLIER must be positive"]
            for case in found["cases"]:
                case["message"] = "[SETTINGS] (Control): MARKET_RISK_MULTIPLIER must be positive"
        found = errors(change)
        self.assertIn("stops of CORE_Params.LoadSettings: the VBA writes no message "
                      "'[SETTINGS] ({sheet}): MARKET_RISK_MULTIPLIER must be positive'", found)
        self.assertIn("stops of CORE_Params.LoadSettings: no message of the contract is the VBA message "
                      "'[SETTINGS] ({}): MARKET_RISK_MULTIPLIER must be greater than zero'", found)

    def test_an_error_without_a_rule_fails(self) -> None:
        def source(bodies: dict[str, list[str]]) -> None:
            bodies["CORE_Params.LoadRrao"].append(
                'Err.Raise vbObjectError + ERR_APP, "LoadRrao", "[RRAO_RW] (" & SH_P_RRAO & "): no rows"')
        self.assertIn("stops of CORE_Params.LoadRrao: no message of the contract is the VBA message "
                      "'[RRAO_RW] ({}): no rows'", errors(source=source))

    def test_an_error_of_the_csv_reader_belongs_to_the_csv_contract(self) -> None:
        def source(bodies: dict[str, list[str]]) -> None:
            bodies["CORE_CsvReader.ReadCsvFile"].append(
                'Err.Raise vbObjectError + ERR_APP, PROC_NAME, "The file is in use"')
        self.assertIn("CORE_CsvReader", contracts.OTHER_CONTRACTS)
        self.assertEqual(errors(source=source), [])

    def test_a_rule_of_another_procedure_fails(self) -> None:
        found = errors(lambda data: data["parameters"]["other_stops"][0].update(procedure="CORE_Sheet.FindSheet"))
        self.assertIn("stops of CORE_Sheet.FindSheet: the VBA writes no message 'Sheet not found: {sheet}'", found)
        self.assertIn("stops of CORE_Sheet.GetSheet: no message of the contract is the VBA message "
                      "'Sheet not found: {}'", found)

    def test_an_error_raised_again_is_not_a_rule(self) -> None:
        bodies = {"M.P": ["If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription"]}
        self.assertEqual(contracts.raised(bodies), [])

    def test_a_raised_message_is_read_as_a_template(self) -> None:
        lines = contracts.logical_lines(
            'Err.Raise vbObjectError + ERR_APP, PROC_NAME, _\n    "Blank key in [" & tag & "] data row " & n')
        self.assertEqual(contracts.raised({"M.P": lines}), [{"procedure": "M.P", "message": "Blank key in [{}] data row {}"}])

    def test_the_keys_of_a_table_are_those_read_after_it(self) -> None:
        bodies = {"M.Load": ['Set KeyValues = ParameterKeyValues(tables, SH_P_FX, "FX_PARAMS")',
                             'a = KVNumber(KeyValues, "RW", SH_P_FX)',
                             'If Not KeyExists(KeyValues, "ON") Then',
                             'b = KVBool(KeyValues, "ON", False)',
                             'n = ParseNumberList(KVText(KeyValues, "LIST", vbNullString), items)',
                             'TableData = ParameterTable(tables, SH_P_FX, "FX_PAIRS", RowCount, ColumnCount)']}
        reads = contracts.table_reads(bodies, {"SH_P_FX": "P_FX"})
        self.assertEqual(reads[("P_FX", "FX_PARAMS")], {
            "procedure": "M.Load", "key_value": True,
            "keys": {"RW": {"KVNumber"}, "ON": {"KeyExists", "KVBool"}, "LIST": {"ParseNumberList"}}})
        self.assertEqual(reads[("P_FX", "FX_PAIRS")], {"procedure": "M.Load", "key_value": False, "keys": {}})


class Names(unittest.TestCase):
    def test_an_unknown_procedure_fails(self) -> None:
        found = errors(lambda data: sheet(data, "Out_DRC").update(procedure="CORE_DRC.NoSuchProcedure"))
        self.assertIn("Out_DRC: no VBA procedure CORE_DRC.NoSuchProcedure", found)

    def test_an_unknown_reference_function_fails(self) -> None:
        found = errors(lambda data: sheet(data, "In_RRAO").update(reference="no_such_function"))
        self.assertIn("In_RRAO: no reference function no_such_function", found)


class Document(unittest.TestCase):
    def test_the_document_names_every_code(self) -> None:
        text = contracts.render(DATA)
        for item in DATA["inputs"]:
            for found in item["rules"]:
                self.assertIn(f"`{found['code']}`", text)
        for line in DATA["run_findings"]:
            self.assertIn(f"`{line['code']}`", text)

    def test_the_document_names_every_table_and_every_message_that_stops_the_run(self) -> None:
        text = contracts.render(DATA)
        parameters = DATA["parameters"]
        for item in parameters["tables"]:
            self.assertIn(f"### `{item['sheet']}` `[{item['table']}]`: {item['title']}", text)
            for found in item["keys"]:
                self.assertIn(f"| `{found['key']}` |", text)
            for found in item["accepted"]:
                self.assertIn(f"- {found['what']}.", text)
        rules = parameters["stops"] + parameters["other_stops"] + [
            found for item in parameters["tables"] for found in item["rules"]]
        for found in rules:
            for message in found["messages"]:
                self.assertIn(f"`{message}`", text)
        self.assertNotIn("Not guarded", text)

    def test_the_counts_of_the_parameters_are_those_of_the_contracts(self) -> None:
        counts = contracts.parameter_counts(DATA)
        self.assertEqual(counts["tables"], len(DATA["parameters"]["tables"]))
        self.assertGreaterEqual(counts["cases"], counts["rules"] - 1)
        self.assertIn(f"{counts['tables']} tables of settings and parameters with {counts['rules']} rules",
                      contracts.render(DATA))

    def test_a_pipe_in_a_cell_is_escaped(self) -> None:
        data = copy.deepcopy(DATA)
        sheet(data, "In_RRAO")["columns"][0]["accepts"] = "one | two"
        self.assertIn("one \\| two", contracts.render(data))

    def run_main(self, change: Any = None, arguments: list[str] | None = None) -> tuple[int, str]:
        """main() on a copy of the files it reads, after an optional change of the contracts."""
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for name in (contracts.CONTRACTS, contracts.DOCUMENT, contracts.CSV_CONTRACT, traceability.TEMPLATE,
                         traceability.REFERENCE):
                (root / name).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(ROOT / name, root / name)
            shutil.copytree(ROOT / traceability.MODULES, root / traceability.MODULES)
            if change is not None:
                data = json.loads((root / contracts.CONTRACTS).read_text(encoding="utf-8"))
                change(data)
                (root / contracts.CONTRACTS).write_text(json.dumps(data), encoding="utf-8")
            output = io.StringIO()
            with unittest.mock.patch.object(contracts, "ROOT", root), \
                    contextlib.redirect_stdout(output), contextlib.redirect_stderr(output):
                code = contracts.main(arguments or [])
            return code, output.getvalue()

    def test_the_csv_import_lists_its_entry_points_and_the_findings_of_a_file(self) -> None:
        """The document names the entry points of the CSV import, which must exist, and every finding and
        failure of docs/csv/contract.json (#529)."""
        text = contracts.render(DATA)
        csv_contract = json.loads((ROOT / contracts.CSV_CONTRACT).read_text(encoding="utf-8"))
        section = text.split("## CSV import\n", 1)[1].split("## Empty and failed states", 1)[0]
        for code in csv_contract["errors"]:
            self.assertIn(f"| `{code}` |", section)
        for failure in csv_contract["failures"]:
            self.assertIn(failure["message"].replace("|", "\\|"), section)
        bodies = contracts.procedure_bodies(ROOT)
        self.assertEqual(contracts.import_errors(bodies), [])
        del bodies["M_Main.CommitStaging_Silent"]
        self.assertEqual(contracts.import_errors(bodies),
                         ["the CSV import names M_Main.CommitStaging_Silent, which src/modules does not have"])

    def test_main_passes_on_the_repository(self) -> None:
        code, output = self.run_main()
        self.assertEqual(code, 0, output)
        self.assertIn("PASS: contracts", output)

    def test_main_fails_on_a_stale_document(self) -> None:
        code, output = self.run_main(lambda data: data["inputs"][0].update(title="Another title"))
        self.assertEqual(code, 1)
        self.assertIn("does not match docs/contracts.json", output)

    def test_main_writes_the_document(self) -> None:
        code, output = self.run_main(lambda data: data["inputs"][0].update(title="Another title"), ["--write"])
        self.assertEqual(code, 0, output)

    def test_main_fails_on_a_rule_the_source_does_not_log(self) -> None:
        code, output = self.run_main(lambda data: data["inputs"][0]["rules"][0].update(code="SBM-NO-SUCH-RULE"))
        self.assertEqual(code, 1)
        self.assertIn("the VBA never logs SBM-NO-SUCH-RULE", output)

    def test_main_fails_without_inputs(self) -> None:
        code, output = self.run_main(lambda data: data.update(inputs=[]))
        self.assertEqual(code, 1)
        self.assertIn("no inputs", output)

    def test_main_rejects_another_argument(self) -> None:
        code, _ = self.run_main(arguments=["--fix"])
        self.assertEqual(code, 2)


if __name__ == "__main__":
    unittest.main()
