# SPDX-License-Identifier: MIT
"""The contracts name only what the VBA source and the template have (#474).

The contracts of the repository must pass, and one deliberate defect of each
kind must fail: a contract without its fields, a rule the VBA does not log or
logs with another level, field or message, a Log code no contract names, a
column or a row the workbook does not have, a name that does not exist, and a
document that no longer matches the contracts.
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


def errors(change: Any = None, source: Any = None) -> list[str]:
    """The errors of the repository's contracts after a change of them or of the VBA code lines."""
    data = copy.deepcopy(DATA)
    known = dict(KNOWN)
    if change is not None:
        change(data)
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
                         ["In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_RRAO"])
        self.assertEqual({item["sheet"] for item in DATA["outputs"]},
                         {"Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Log"})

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

    def test_a_pipe_in_a_cell_is_escaped(self) -> None:
        data = copy.deepcopy(DATA)
        sheet(data, "In_RRAO")["columns"][0]["accepts"] = "one | two"
        self.assertIn("one \\| two", contracts.render(data))

    def run_main(self, change: Any = None, arguments: list[str] | None = None) -> tuple[int, str]:
        """main() on a copy of the files it reads, after an optional change of the contracts."""
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for name in (contracts.CONTRACTS, contracts.DOCUMENT, traceability.TEMPLATE, traceability.REFERENCE):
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
