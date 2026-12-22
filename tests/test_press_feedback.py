"""The pressed look of the sheet buttons and the checks that run them as a click does (#436).

A look needs desktop Excel; these tests read the VBA source and hold the rules that keep the look
from stopping or delaying an operation, and the checks honest about which macro a click runs.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

from test_acceptance import EXCEL_ONLY, HOST_INDEPENDENT

REPO_ROOT = Path(__file__).resolve().parents[1]
MODULE_DIRS = (REPO_ROOT / "src" / "modules", REPO_ROOT / "tests" / "modules")
WORDS = {"seventeen": 17, "eighteen": 18, "nineteen": 19, "twenty": 20, "twenty-one": 21, "twenty-two": 22}


def source(module: str) -> str:
    for folder in MODULE_DIRS:
        path = folder / f"{module}.bas"
        if path.exists():
            return path.read_text(encoding="ascii")
    raise FileNotFoundError(module)


def procedure(module: str, name: str) -> str:
    match = re.search(
        rf"^(?:Public |Private )?(?:Sub|Function) {name}\b.*?^End (?:Sub|Function)", source(module), re.M | re.S
    )
    assert match, f"{module}.{name} not found"
    return match.group(0)


def module_of(name: str) -> str:
    for folder in MODULE_DIRS:
        for path in folder.glob("*.bas"):
            if re.search(rf"^Public Sub {name}\(\)", path.read_text(encoding="ascii"), re.M):
                return path.stem
    raise AssertionError(f"no module has Public Sub {name}()")


def statements(body: str) -> list[str]:
    """The executable lines of a procedure: no header, comments, declarations or labels."""
    lines = []
    for line in body.splitlines()[1:-1]:
        text = line.strip()
        if not text or text.startswith("'") or re.match(r"(Const|Dim)\s", text) or re.match(r"\w+:$", text):
            continue
        lines.append(text)
    return lines


def button_macros() -> list[str]:
    setup = source("M_Setup")
    macros = re.findall(r'Array\("[^"]+", "(\w+)"\)', procedure("M_Setup", "SheetButtons"))
    macros += re.findall(r'\.OnAction = "(\w+)"', setup)
    assert macros, "no button macro found in M_Setup"
    return sorted(set(macros))


def press_offset(module: str) -> float:
    match = re.search(r"Private Const PRESS_OFFSET_POINTS\s+As Double = ([\d.]+)", source(module))
    assert match, f"{module} has no PRESS_OFFSET_POINTS"
    return float(match.group(1))


def test_every_button_macro_shows_the_press_before_its_operation() -> None:
    macros = button_macros()
    assert {"RunFRTB", "ClearOutputs", "Test_RunRegression", "ToggleNavigationBar"} <= set(macros)
    for macro in macros:
        lines = statements(procedure(module_of(macro), macro))
        assert lines[:2] == ["PressFeedback", "If ButtonBlocked() Then Exit Sub"], (macro, lines[:2])


def test_the_run_clears_the_outputs_without_pressing_a_button_again() -> None:
    run = procedure("M_Main", "ExecuteRun")
    assert "ExecuteClear" in statements(run)
    assert not any(re.match(r"(Call )?ClearOutputs\b", line) for line in statements(run))
    assert statements(procedure("M_Main", "ClearOutputs")) == ["PressFeedback", "If ButtonBlocked() Then Exit Sub",
                                                               "ExecuteClear"]


def test_the_press_is_skipped_in_silent_mode_released_on_an_error_and_redrawn_before_its_wait() -> None:
    body = procedure("M_Main", "PressFeedback")
    lines = statements(body)
    assert lines[0] == "On Error GoTo FeedbackFailed"
    assert lines.index("If Not mSilent And Not mPressing Then") < lines.index("Set Target = ClickedShape()")
    order = ["Set Target = ClickedShape()", "mPressing = True", "WasSaved = ThisWorkbook.Saved", "SavedKept = True",
             "AllowShapeChanges Target.Parent", "PressShape Target", "Hold PRESS_HOLD_SECONDS", "ReleaseShape",
             "Hold PRESS_REDRAW_SECONDS", "ThisWorkbook.Saved = WasSaved", "mPressing = False"]
    assert [lines.index(step) for step in order] == sorted(lines.index(step) for step in order)
    # Excel has no Application.ScreenRefresh (a Word method): calling it raised and skipped the redraw wait
    assert not any("ScreenRefresh" in line for line in lines)
    assert "DoEvents" in procedure("M_Main", "Hold")
    handler = body[body.index("FeedbackFailed:"):]
    assert "On Error Resume Next" in handler and "mPressing = False" in handler and "ReleaseShape" in handler
    # A press changes nothing the workbook keeps, so it asks for no save on closing
    assert "If SavedKept Then ThisWorkbook.Saved = WasSaved" in handler


def test_a_second_click_during_the_press_does_nothing() -> None:
    """The waits of a press let Excel run another button's macro inside the first one (#436)."""
    assert statements(procedure("M_Main", "ButtonBlocked")) == ["ButtonBlocked = mPressing Or mBusy"]
    hold = procedure("M_Main", "Hold")
    assert "DoEvents" in hold


def test_a_sheet_that_lost_its_interface_only_protection_gets_it_back_before_the_press() -> None:
    """The option is not saved in the file, so the first click after opening would find the shape locked."""
    lines = statements(procedure("CORE_Sheet", "AllowShapeChanges"))
    assert lines == ["If KeepsInterfaceOnly() Then", "If ws.ProtectContents And Not ws.ProtectionMode Then",
                     "ws.Unprotect vbNullString", "ProtectSheet ws", "End If", "End If"]


def test_the_released_shape_is_forgotten_before_it_is_put_back() -> None:
    lines = statements(procedure("M_Main", "ReleaseShape"))
    assert lines.index("Set mPressedShape = Nothing") < lines.index("Target.Left = mPressedLeft")
    assert statements(procedure("M_Main", "PressShape"))[0] == "ReleaseShape"


def test_the_clicked_shape_comes_from_the_caller_and_a_whole_group_is_not_a_button() -> None:
    body = procedure("M_Main", "ClickedShape")
    assert "CStr(Application.Caller)" in body
    assert ".GroupItems(ShapeName)" in body
    assert "If Found.Type <> MSO_GROUP Then Set ClickedShape = Found" in body


def test_a_message_at_the_end_of_a_button_opens_once_the_macro_has_returned() -> None:
    for module, macro in (("M_Main", "RunFRTB"), ("TEST_Regression", "Test_RunRegression")):
        body = procedure(module, macro)
        assert "MsgBox" not in body, macro
        assert "ShowMessageLater" in body, macro
    later = statements(procedure("M_Main", "ShowMessageLater"))
    assert later[0] == "If mSilent Then Exit Sub"
    assert later[1] == "CancelMessageTimer"
    body = procedure("M_Main", "ShowMessageLater")
    # OnTime rounds to the closest second: a whole second at least the delay ahead never rounds back
    assert "mMessageAt = Date + (Int(Timer + MESSAGE_DELAY_SECONDS) + 1) / SECONDS_PER_DAY" in body
    assert "Application.OnTime mMessageAt, PendingMessageMacro()" in body and "OnTime Now" not in body
    assert "'!ShowPendingMessage\"" in procedure("M_Main", "PendingMessageMacro")
    delay = re.search(r"Private Const MESSAGE_DELAY_SECONDS As Double = ([\d.]+)", source("M_Main"))
    assert delay is not None and float(delay.group(1)) == 0.25
    assert "MsgBox" in procedure("M_Main", "ShowPendingMessage")


def test_a_message_still_waiting_is_cancelled_when_the_workbook_closes() -> None:
    # A timer left behind would make Excel open the closed workbook again to show the message
    assert statements(procedure("M_Main", "Auto_Close")) == ["CancelMessageTimer", "mPendingText = vbNullString"]
    assert re.search(r"^Private Sub Auto_Close\(\)", source("M_Main"), re.M)
    cancel = statements(procedure("M_Main", "CancelMessageTimer"))
    assert cancel == [
        "If mMessageAt = 0 Then Exit Sub",
        "On Error Resume Next",
        "Application.OnTime mMessageAt, PendingMessageMacro(), , False",
        "On Error GoTo 0",
        "mMessageAt = 0",
    ]
    assert "mMessageAt = 0" in statements(procedure("M_Main", "ShowPendingMessage"))


def test_a_click_runs_the_macro_by_name_in_this_workbook_after_checking_its_binding() -> None:
    lines = statements(procedure("TEST_Acceptance", "ClickButton"))
    run = next(line for line in lines if line.startswith("Application.Run"))
    assert "OnAction" not in run
    assert "ThisWorkbook.Name" in run and "MacroOf(button)" in run
    assert lines.index(next(line for line in lines if "BoundHere(button)" in line)) < lines.index(run)


def test_the_press_moves_two_pixels_and_the_checks_expect_the_same() -> None:
    assert press_offset("M_Main") == 2 * 0.75
    assert press_offset("TEST_Acceptance") == press_offset("M_Main")


def test_the_list_of_acceptance_checks_matches_the_source_and_the_header() -> None:
    acceptance = source("TEST_Acceptance")
    constant = re.search(r"ALL_CHECKS\s+As String = (.*?)'Every check", acceptance, re.S)
    assert constant is not None
    declared = "".join(re.findall(r'"([A-Z_,]+)"', constant.group(1))).split(",")
    run_order = re.findall(r'^\s+RunCheck "(\w+)"', procedure("TEST_Acceptance", "RunAll"), re.M)
    cases = re.findall(r'^\s+Case "(\w+)"', procedure("TEST_Acceptance", "RunCheck"), re.M)
    assert declared == run_order == cases
    assert set(declared) == set(HOST_INDEPENDENT) | set(EXCEL_ONLY)
    named = re.findall(r"(?:The|Runs the) (\w+(?:-\w+)?) (?:Check functions|checks in)", acceptance)
    assert len(named) == 3, named
    assert {WORDS[word.lower()] for word in named} == {len(declared)}


def test_export_asks_before_it_exports_outputs_out_of_date() -> None:
    # vbYesNo + vbExclamation + vbDefaultButton2 = 308, so No is the default; 6 is vbYes (#596)
    body = statements(procedure("M_Main", "ExportResults"))
    asked = body.index("If RefreshOutputsState() = OUTPUTS_OUT_OF_DATE Then")
    assert '"Export them anyway?", 308, APP_NAME) <> 6 Then Exit Sub' in body[asked + 2]
    assert asked < next(i for i, line in enumerate(body) if "ExportResultsTo(" in line)


@pytest.mark.parametrize("name", ["ClearInputsAsked", "ClearPortfolioDataAsked", "ResetParametersAsked",
                                  "ClearAllStagingAsked", "ClearStagingSheet"])
def test_the_commands_that_delete_data_ask_with_cancel_as_the_default(name: str) -> None:
    # vbOKCancel + vbExclamation + vbDefaultButton2 = 305, so Cancel is the default; 1 is vbOK (#598, #599)
    joined = " ".join(statements(procedure("M_Main", name))).replace(" _ ", " ")
    asked = re.findall(r"If MsgBox\(.*?Then \w+", joined)
    assert len(asked) == 1
    assert re.search(r", 305, APP_NAME\) (= 1|<> 1) Then ", asked[0]), asked[0]


@pytest.mark.parametrize("name", ["ValidateInputs", "LoadSampleDataAsked", "ResetParametersAsked"])
def test_the_commands_that_change_the_workbook_show_the_state_of_the_outputs(name: str) -> None:
    assert statements(procedure("M_Main", name))[-1] == "RefreshOutputsState"


def test_an_output_sheet_shown_checks_the_state_and_calculates_the_cover() -> None:
    # Workbook_SheetActivate calls it on every sheet; it must not raise and acts on the three that
    # show the state (#596), Cover included (#611). Cover is then calculated, since with manual
    # calculation a change on Control that keeps the state would not reach it (#600)
    assert statements(procedure("M_Main", "OutputSheetShown")) == [
        "On Error Resume Next",
        "If sheetName = SH_RESULTS Or sheetName = SH_OUT_SUMMARY Or sheetName = SH_COVER Then RefreshOutputsState",
        "If sheetName = SH_COVER Then GetSheet(SH_COVER).Calculate",
        "On Error GoTo 0",
    ]
