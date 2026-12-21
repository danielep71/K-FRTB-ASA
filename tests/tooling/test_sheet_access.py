# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The calculation modules reach a worksheet only where the plan says (#475).

The plan of the repository must pass, and one deliberate defect of each kind
must fail: a new access in a calculation module, an entry that no longer
reaches a worksheet, a module in no group, a plan out of shape, and a document
that no longer matches.
"""

from __future__ import annotations

import contextlib
import copy
import io
import re
import shutil
import sys
import tempfile
import unittest
import unittest.mock
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import sheet_access  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]

CALC = """\
Option Explicit
Option Private Module

Private mTotal As Double

Public Sub Run()
    Load
    mTotal = Net(1.5, 0.5)
End Sub

Private Sub Load()
    Dim Data As Variant
    Data = ReadRows("In_Delta")
End Sub

Public Function Net(ByVal a As Double, ByVal b As Double) As Double
    Dim Seen As Collection
    Set Seen = New Collection
    Seen.Add a, "A"    'not Range("A1").Value
    If Seen.Count > 0 Then Net = a - b
    If Net < 0 Then Err.Raise vbObjectError + 1, "CALC.Net", "the text names Worksheets and .Value"
End Function
"""

SHEET = """\
Option Explicit
Option Private Module

Public Function ReadRows(ByVal name As String) As Variant
    ReadRows = Sheet(name).UsedRange.Value
End Function

Private Function Sheet(ByVal name As String) As Object
    Set Sheet = ThisWorkbook.Worksheets(name)
End Function

Private Sub Net()
    ActiveSheet.Calculate
End Sub
"""


def modules(**changes: str) -> dict[str, list[sheet_access.Procedure]]:
    """Two small modules: CALC, which calculates and calls SHEET, and SHEET, which holds the sheets."""
    texts = {"CALC": CALC, "SHEET": SHEET}
    texts.update(changes)
    return {name: sheet_access.parse_module(name, text) for name, text in texts.items()}


def plan(**changes: Any) -> dict[str, Any]:
    """A sound plan for modules()."""
    base: dict[str, Any] = {
        "calculation_modules": ["CALC"],
        "other_modules": {"SHEET": "Reads the sheets"},
        "steps": [
            {"id": 1, "title": "The map", "what": "The list", "done": True},
            {"id": 2, "title": "Inputs", "what": "The input layer reads the rows", "done": False},
        ],
        "pending": [
            {"procedure": "CALC.Run", "access": "Calls the loader", "step": 2},
            {"procedure": "CALC.Load", "access": "Reads `In_Delta`", "step": 2},
        ],
    }
    base.update(changes)
    return base


def errors(changed_plan: dict[str, Any] | None = None, **texts: str) -> list[str]:
    return sheet_access.validate(plan() if changed_plan is None else changed_plan, modules(**texts))


class SourceTests(unittest.TestCase):
    def test_host_names_are_found_in_code_and_not_in_strings_or_comments(self) -> None:
        access = sheet_access.analyze(modules())
        self.assertEqual(access.names["CALC.Net"], [])
        self.assertEqual(access.names["CALC.Run"], [])
        self.assertEqual(access.names["SHEET.ReadRows"], [".UsedRange", ".Value"])
        self.assertEqual(access.names["SHEET.Sheet"], ["As Object", "ThisWorkbook", ".Worksheets"])
        self.assertEqual(access.names["SHEET.Net"], ["ActiveSheet", ".Calculate"])

    def test_a_number_with_a_decimal_point_is_not_a_member(self) -> None:
        access = sheet_access.analyze(modules(CALC="Public Function Half() As Double\n    Half = 0.5 * 1.5E3\nEnd Function\n"))
        self.assertEqual(access.names["CALC.Half"], [])

    def test_a_member_inside_a_with_block_is_found(self) -> None:
        text = "Public Sub Paint(ByVal target As Variant)\n    With target\n        .Bold = True\n    End With\nEnd Sub\n"
        self.assertEqual(sheet_access.analyze(modules(CALC=text)).names["CALC.Paint"], [".Bold"])

    def test_a_statement_continued_on_the_next_line_is_read_as_one(self) -> None:
        text = (
            "Public Function ReadCell(ByVal target As _\n    Object) As Variant\n    ReadCell = target\nEnd Function\n"
            "Public Function Total(ByVal source As Variant) As Double\n    Total = source _\n        .Value\nEnd Function\n"
            "Public Function Text() As String\n    Text = \"ends with _\"\n    Text = Text & \"x\" 'a comment _\nEnd Function\n"
        )
        access = sheet_access.analyze(modules(CALC=text))
        self.assertEqual(access.names["CALC.ReadCell"], ["As Object"])
        self.assertEqual(access.names["CALC.Total"], [".Value"])
        self.assertEqual(access.names["CALC.Text"], [])
        self.assertEqual(len(access.procedures), 3 + 1 + 4)

    def test_a_call_qualified_by_its_module_is_a_call_and_not_a_member(self) -> None:
        text = "Public Sub Run()\n    Dim Data As Variant\n    Data = SHEET.ReadRows(\"In_Delta\")\nEnd Sub\n"
        access = sheet_access.analyze(modules(CALC=text))
        self.assertEqual(access.names["CALC.Run"], [])
        self.assertEqual(access.calls["CALC.Run"], {"SHEET.ReadRows"})

    def test_a_procedure_reaches_a_worksheet_through_its_calls(self) -> None:
        access = sheet_access.analyze(modules())
        self.assertEqual(access.through("CALC.Run"), ["CALC.Load"])
        self.assertEqual(access.through("CALC.Load"), ["SHEET.ReadRows"])
        self.assertIn("CALC.Run", access.reaching)

    def test_a_private_procedure_of_another_module_is_not_called(self) -> None:
        # CALC.Net shares its name with the private SHEET.Net, which reaches a worksheet.
        access = sheet_access.analyze(modules())
        self.assertEqual(access.calls["CALC.Run"], {"CALC.Load", "CALC.Net"})
        self.assertNotIn("CALC.Net", access.reaching)

    def test_the_declarations_of_a_module_are_read(self) -> None:
        found = errors(CALC=CALC.replace("Private mTotal As Double", "Private mSheet As Object"))
        self.assertTrue(any(error.startswith("CALC.(declarations) reaches a worksheet") for error in found), found)


class PlanTests(unittest.TestCase):
    def test_the_sound_plan_passes(self) -> None:
        self.assertEqual(errors(), [])

    def test_a_new_access_in_a_calculation_module_fails_with_its_reason(self) -> None:
        found = errors(CALC=CALC.replace("If Seen.Count > 0 Then", "If Cells(1, 1).Value > 0 Then"))
        self.assertEqual(
            found, ["CALC.Net reaches a worksheet and is not on the list: its code names Cells, .Value"]
        )

    def test_a_new_call_to_a_procedure_that_reaches_a_worksheet_fails(self) -> None:
        found = errors(CALC=CALC.replace("Net = a - b", "Net = a - b - UBound(ReadRows(\"X\"))"))
        self.assertEqual(found, ["CALC.Net reaches a worksheet and is not on the list: it calls SHEET.ReadRows"])

    def test_an_entry_that_no_longer_reaches_a_worksheet_fails(self) -> None:
        found = errors(CALC=CALC.replace('Data = ReadRows("In_Delta")', "Data = Array(1, 2)"))
        self.assertIn("CALC.Load no longer reaches a worksheet: take it off the list", found)
        self.assertIn("CALC.Run no longer reaches a worksheet: take it off the list", found)

    def test_an_entry_that_is_not_a_procedure_fails(self) -> None:
        pending = plan()["pending"] + [{"procedure": "CALC.Missing", "access": "Nothing", "step": 2}]
        self.assertIn("CALC.Missing is not a procedure of src/modules", errors(plan(pending=pending)))

    def test_an_entry_of_another_module_fails(self) -> None:
        pending = plan()["pending"] + [{"procedure": "SHEET.ReadRows", "access": "Reads", "step": 2}]
        self.assertIn("SHEET.ReadRows is not a procedure of a calculation module", errors(plan(pending=pending)))

    def test_an_entry_on_a_step_that_is_done_fails(self) -> None:
        pending = copy.deepcopy(plan()["pending"])
        pending[0]["step"] = 1
        self.assertIn("CALC.Run: step 1 is done and the procedure is still on the list", errors(plan(pending=pending)))

    def test_an_entry_on_a_step_that_does_not_exist_fails(self) -> None:
        pending = copy.deepcopy(plan()["pending"])
        pending[1]["step"] = 3
        self.assertIn("CALC.Load: step is the id of a step", errors(plan(pending=pending)))

    def test_an_entry_without_its_text_or_with_other_keys_fails(self) -> None:
        pending = copy.deepcopy(plan()["pending"])
        pending[0]["access"] = " "
        self.assertIn("CALC.Run: access says what the procedure reads or writes", errors(plan(pending=pending)))
        pending = copy.deepcopy(plan()["pending"])
        pending[0]["note"] = "extra"
        self.assertIn("pending entry 1: the keys are procedure, access, step, in this order",
                      errors(plan(pending=pending)))

    def test_a_list_out_of_order_or_with_a_repeat_fails(self) -> None:
        pending = list(reversed(plan()["pending"]))
        self.assertIn("pending is in the order of the modules and, within a module, of the source",
                      errors(plan(pending=pending)))
        pending = plan()["pending"] + [plan()["pending"][1]]
        self.assertIn("a procedure is on the list twice", errors(plan(pending=pending)))

    def test_a_module_in_no_group_in_both_or_unknown_fails(self) -> None:
        self.assertIn("SHEET is neither a calculation module nor another module", errors(plan(other_modules={})))
        both = plan(calculation_modules=["CALC", "SHEET"])
        self.assertIn("SHEET is both a calculation module and another module", errors(both))
        unknown = plan(other_modules={"OTHER": "Nothing", "SHEET": "Reads the sheets"})
        self.assertIn("OTHER is not a module of src/modules", errors(unknown))

    def test_a_step_out_of_shape_fails(self) -> None:
        steps = copy.deepcopy(plan()["steps"])
        steps[1]["id"] = 5
        self.assertIn("step 2: id is 2, and title and what are texts", errors(plan(steps=steps)))
        steps = copy.deepcopy(plan()["steps"])
        steps[1]["done"] = "no"
        self.assertIn("step 2: done is true or false", errors(plan(steps=steps)))
        self.assertEqual(errors(plan(steps=[])), ["steps is a list with at least one step"])

    def test_the_document_names_each_entry_with_how_it_reaches_a_worksheet(self) -> None:
        text = sheet_access.render(plan(), modules())
        self.assertIn("2 procedures of the calculation modules reach a worksheet.", text)
        self.assertIn("| 2. Inputs | The input layer reads the rows | Open | 2 |", text)
        self.assertIn("| `Run` | Calls the loader | Calls: `Load` | 2 |", text)
        self.assertIn("| `Load` | Reads `In_Delta` | Calls: `SHEET.ReadRows` | 2 |", text)
        self.assertIn("| `SHEET` | Reads the sheets |", text)

    def test_the_document_of_an_empty_list_says_so(self) -> None:
        source = modules(CALC=CALC.replace('Data = ReadRows("In_Delta")', "Data = Empty"))
        done = plan(pending=[])
        self.assertEqual(sheet_access.validate(done, source), [])
        text = sheet_access.render(done, source)
        self.assertIn("No procedure of the calculation modules reaches a worksheet.", text)
        self.assertNotIn("0 procedures", text)


class RepositoryTests(unittest.TestCase):
    def test_the_plan_of_the_repository_passes_and_the_document_matches(self) -> None:
        loaded = sheet_access.load(ROOT)
        source = sheet_access.read_modules(ROOT)
        self.assertEqual(sheet_access.validate(loaded, source), [])
        document = (ROOT / sheet_access.DOCUMENT).read_text(encoding="utf-8")
        self.assertEqual(document, sheet_access.render(loaded, source))

    def test_a_done_step_has_no_entry_and_every_calculation_module_is_an_engine_module(self) -> None:
        loaded = sheet_access.load(ROOT)
        self.assertTrue(all(name.startswith("CORE_") for name in loaded["calculation_modules"]))
        self.assertTrue(loaded["steps"][0]["done"])

    def test_the_log_stays_in_memory_and_the_output_layer_writes_it(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][1]["done"])
        self.assertIn("CORE_Output", loaded["other_modules"])
        log = ("ResetLog", "LogMessage", "LogLineCount", "LogLineField", "LogErrorCount", "LogWarningCount")
        self.assertEqual([name for name in log if f"CORE_Util.{name}" in access.reaching], [])
        self.assertIn("CORE_Output.WriteLog", access.reaching)
        self.assertLessEqual({"CORE_Util.LogLineCount", "CORE_Util.LogLineField"}, access.calls["CORE_Output.WriteLog"])
        writers = {key for key, called in access.calls.items() if "CORE_Output.WriteLog" in called}
        self.assertEqual(writers, {"M_Main.ExecuteRun", "M_Main.ExecuteValidation", "M_Main.ExecuteStagingValidation",
                                   "M_Main.ExecuteStagingCommit"})

    def test_the_rrao_works_on_the_rows_the_input_layer_reads(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][2]["done"])
        self.assertIn("CORE_Input", loaded["other_modules"])
        self.assertEqual([key for key in access.reaching if key.startswith("CORE_RRAO.")], [])
        self.assertIn("CORE_Input.ReadInputRows", access.reaching)
        self.assertNotIn("CORE_Util.RowId", access.reaching)

    def test_the_drc_works_on_arrays_and_the_output_layer_writes_out_drc(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][3]["done"])
        self.assertEqual([key for key in access.reaching if key.startswith("CORE_DRC.")], [])
        self.assertIn("CORE_Output.WriteDrcOutput", access.reaching)
        self.assertLessEqual({"CORE_DRC.DrcObligorRows", "CORE_DRC.DrcBucketRows"},
                             access.calls["CORE_Output.WriteDrcOutput"])
        writers = {key for key, called in access.calls.items() if "CORE_Output.WriteDrcOutput" in called}
        self.assertEqual(writers, {"M_Main.ExecuteRun"})

    def test_the_sensitivity_loaders_work_on_arrays_and_the_input_layer_reads_the_flag(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][4]["done"])
        self.assertEqual([entry["procedure"] for entry in loaded["pending"] if entry["step"] == 5], [])
        for name in ("ValidateSBM", "LoadDelta", "LoadVega", "LoadCurvature", "ValidateCommon", "IsNameSubType"):
            self.assertNotIn(f"CORE_SBM.{name}", access.reaching)
        self.assertNotIn("CORE_Util.IsBlankOrBool", access.reaching)
        self.assertNotIn("CORE_Util.ToBool", access.reaching)
        self.assertIn("CORE_Input.ShownFlag", access.calls["CORE_Input.ReadInputRows"])
        self.assertIn(".Text", access.names["CORE_Input.ShownFlag"])
        readers = {key for key, called in access.calls.items() if "CORE_Input.ReadInputRows" in called}
        # The validation of the staged rows reads the input sheets for its fingerprint alone (#527), and
        # the state of the outputs for the fingerprint of the run (#596)
        self.assertEqual(readers, {"M_Main.ExecuteRun", "M_Main.ExecuteValidation",
                                   "CORE_Staging.ValidationFingerprint", "CORE_Staging.RunFingerprint"})

    def test_the_sensitivities_keep_their_rows_and_the_output_layer_writes_them(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][5]["done"])
        self.assertEqual([entry["procedure"] for entry in loaded["pending"] if entry["step"] == 6], [])
        self.assertEqual([key for key in access.reaching if key.startswith("CORE_SBM.")], [])
        for writer, rows in (("WriteSbmBucketOutput", "SbmBucketRows"), ("WriteSbmRiskClassOutput", "SbmRiskClassRows")):
            self.assertIn(f"CORE_Output.{writer}", access.reaching)
            self.assertIn(f"CORE_SBM.{rows}", access.calls[f"CORE_Output.{writer}"])
            callers = {key for key, called in access.calls.items() if f"CORE_Output.{writer}" in called}
            self.assertEqual(callers, {"M_Main.ExecuteRun"})

    def test_the_total_has_a_calculation_module_and_the_output_layer_writes_it(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][6]["done"])
        self.assertIn("CORE_Total", loaded["calculation_modules"])
        self.assertEqual([key for key in access.reaching if key.startswith("CORE_Total.")], [])
        for writer in ("WriteSummaryOutput", "WriteResultsOutput"):
            self.assertIn(f"CORE_Output.{writer}", access.reaching)
            self.assertIn("CORE_Total.TotalRequirement", access.calls[f"CORE_Output.{writer}"])
            callers = {key for key, called in access.calls.items() if f"CORE_Output.{writer}" in called}
            self.assertEqual(callers, {"M_Main.ExecuteRun"})
        runners = {key for key, called in access.calls.items() if "CORE_Total.RunTotal" in called}
        self.assertEqual(runners, {"M_Main.ExecuteRun"})
        # The multipliers are applied in the calculation module alone
        for name in ("CORE_Params.SbmMultiplier", "CORE_Params.MarketRiskMultiplier"):
            users = {key for key, called in access.calls.items() if name in called}
            self.assertEqual(users, {"CORE_Total.RunTotal"})

    def test_the_loaders_work_on_the_tables_the_input_layer_reads(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(loaded["steps"][7]["done"])
        self.assertEqual([key for key in access.reaching if key.startswith("CORE_Params.")], [])
        for name in ("ParameterTable", "ParameterKeyValues"):
            self.assertNotIn(f"CORE_Util.{name}", access.reaching)
        # The input layer reads the tables, and the run and the two validations alone ask for them;
        # the validation of the staged rows also reads them for its fingerprint (#527). The build
        # copies them to the hidden sheet Delivered, and the run and Validate inputs compare them with
        # those copies (#534). The state of the outputs reads them for the fingerprint of the run (#596)
        self.assertIn("CORE_Input.ReadParameterTables", access.reaching)
        runners = {"M_Main.ExecuteRun", "M_Main.ExecuteValidation", "CORE_Staging.ParameterProblem"}
        fingerprint = {"CORE_Staging.ValidationFingerprint", "M_Main.OutputsState"}
        build = {"M_Setup.WriteDeliveredParameters"}
        compared = {"M_Main.ExecuteRun", "M_Main.ExecuteValidation"}
        for name, callers in (("CORE_Input.ReadParameterTables", runners | fingerprint | build),
                              ("CORE_Params.ParameterTableNames",
                               runners | fingerprint | build
                               | {"CORE_Params.DeliveredTableNames", "CORE_Params.CompareDeliveredParameters"}),
                              ("CORE_Params.LoadAllParameters", runners),
                              ("CORE_Params.DeliveredTableNames", compared),
                              ("CORE_Params.CompareDeliveredParameters", compared),
                              ("CORE_Params.ParametersStatus", {"CORE_Output.WriteSummaryOutput"})):
            self.assertEqual({key for key, called in access.calls.items() if name in called}, callers)
        # The tables read are the tables the loaders ask for, in load order
        source = (ROOT / "src/modules/CORE_Params.bas").read_bytes().decode("ascii")
        named = re.findall(r'NameTable TableNames, TableCount, (SH_\w+), "(\w+)"', source)
        asked = re.findall(r'\bParameter(?:Table|KeyValues)\(tables, (SH_\w+), "(\w+)"', source)
        self.assertEqual(named, asked)
        self.assertEqual(len(named), len(set(named)))
        count = re.search(r"Const PARAMETER_TABLES\s+As Long = (\d+)", source)
        assert count is not None
        self.assertEqual(len(named), int(count.group(1)))
        loaders = re.findall(r"^        (Load\w+) tables\r$", source, re.MULTILINE)
        order = [name for name in re.findall(r"^Private Sub (Load\w+)\(ByRef tables As Variant\)", source, re.MULTILINE)]
        self.assertEqual(loaders, order)
        self.assertEqual(len(loaders), 13)

    def test_no_calculation_module_reaches_a_worksheet_and_the_sheet_layer_holds_the_helpers(self) -> None:
        loaded = sheet_access.load(ROOT)
        access = sheet_access.analyze(sheet_access.read_modules(ROOT))
        self.assertTrue(all(step["done"] for step in loaded["steps"]))
        self.assertEqual(loaded["pending"], [])
        calculation = tuple(name + "." for name in loaded["calculation_modules"])
        self.assertEqual([key for key in access.reaching if key.startswith(calculation)], [])
        self.assertIn("CORE_Sheet", loaded["other_modules"])
        # No calculation module calls the sheet layer, the input layer or the output layer
        layers = ("CORE_Sheet.", "CORE_Input.", "CORE_Output.")
        for key, called in access.calls.items():
            if key.startswith(calculation):
                self.assertEqual([name for name in called if name.startswith(layers)], [], key)
        helpers = ("SheetExists", "GetSheet", "TableCell", "ClearTableArea", "WriteTableHeader", "WriteHeaderNotes",
                   "FormatDataRows", "ExtendPrintArea", "FormatBorders", "WriteOutputPlaceholder", "BeginWrite",
                   "EndWrite", "CloseWriteWindows", "SetProtection", "UnlockInputCells", "LiftSheetProtection",
                   "RestoreSheetProtection", "AllowShapeChanges", "ProtectSheet", "KeepsInterfaceOnly")
        for name in helpers:
            self.assertIn(f"CORE_Sheet.{name}", access.reaching)
            self.assertNotIn(f"CORE_Util.{name}", access.procedures)

    def test_a_sheet_read_added_to_the_engine_fails(self) -> None:
        source = sheet_access.read_modules(ROOT)
        text = (ROOT / "src/modules/CORE_Config.bas").read_bytes().decode("ascii")
        text += "\r\nPublic Function FirstCell() As Variant\r\n    FirstCell = Range(\"A1\").Value\r\nEnd Function\r\n"
        source["CORE_Config"] = sheet_access.parse_module("CORE_Config", text)
        found = sheet_access.validate(sheet_access.load(ROOT), source)
        self.assertEqual(
            found, ["CORE_Config.FirstCell reaches a worksheet and is not on the list: its code names Range, .Value"]
        )

    def _run(self, root: Path, arguments: list[str]) -> tuple[int, str]:
        output = io.StringIO()
        with unittest.mock.patch.object(sheet_access, "ROOT", root):
            with contextlib.redirect_stdout(output), contextlib.redirect_stderr(output):
                code = sheet_access.main(arguments)
        return code, output.getvalue()

    def _copy(self, folder: str) -> Path:
        root = Path(folder)
        (root / "docs").mkdir()
        shutil.copytree(ROOT / "src/modules", root / "src/modules")
        for name in (sheet_access.PLAN, sheet_access.DOCUMENT):
            shutil.copy(ROOT / name, root / name)
        return root

    def test_the_command_passes_fails_on_a_stale_document_and_writes_it(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = self._copy(folder)
            code, text = self._run(root, [])
            self.assertEqual(code, 0, text)
            self.assertIn("PASS: worksheet access", text)
            document = root / sheet_access.DOCUMENT
            document.write_text(document.read_text(encoding="utf-8") + "stale\n", encoding="utf-8")
            code, text = self._run(root, [])
            self.assertEqual(code, 1)
            self.assertIn("does not match", text)
            self.assertEqual(self._run(root, ["--write"])[0], 0)
            self.assertEqual(self._run(root, [])[0], 0)

    def test_the_command_fails_on_a_plan_with_a_repeated_key_or_other_keys(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = self._copy(folder)
            plan_file = root / sheet_access.PLAN
            original = plan_file.read_text(encoding="utf-8")
            plan_file.write_text(original.replace('"steps":', '"pending": [],\n  "steps":', 1), encoding="utf-8")
            code, text = self._run(root, [])
            self.assertEqual(code, 1)
            self.assertIn("a key repeats", text)
            plan_file.write_text(original.replace('"steps":', '"stages":', 1), encoding="utf-8")
            code, text = self._run(root, [])
            self.assertEqual(code, 1)
            self.assertIn("the keys are calculation_modules, other_modules, steps, pending", text)

    def test_the_command_rejects_another_argument(self) -> None:
        self.assertEqual(self._run(ROOT, ["--help"])[0], 2)


if __name__ == "__main__":
    unittest.main()
