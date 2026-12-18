"""The production workbook has no test modules, so it offers no regression test (#597).

A production build leaves out tests/modules. The workbook tells the two builds apart by running a
probe of TEST_Regression: without it, the build adds no Run regression test button, the ribbon hides
the Test group, and the command says why instead of raising a Visual Basic error.
"""

from __future__ import annotations

from xml.etree import ElementTree as ET

from test_press_feedback import REPO_ROOT, procedure, statements

NS = "{http://schemas.microsoft.com/office/2009/07/customui}"
QUALIFIED = """Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"""


def test_the_probe_is_a_test_module_procedure_that_does_nothing() -> None:
    assert statements(procedure("TEST_Regression", "Test_RegressionProbe")) == []
    assert "Test_RegressionProbe" not in (REPO_ROOT / "src" / "modules" / "M_Setup.bas").read_text(encoding="ascii")


def test_the_workbook_has_the_regression_test_only_when_the_probe_of_this_workbook_runs() -> None:
    lines = statements(procedure("M_Main", "RegressionTestAvailable"))
    assert lines == ["On Error Resume Next", QUALIFIED + 'Test_RegressionProbe"',
                     "RegressionTestAvailable = (Err.Number = 0)", "Err.Clear", "On Error GoTo 0"]


def test_the_command_runs_the_test_or_explains_without_a_visual_basic_error() -> None:
    lines = statements(procedure("M_Main", "RegressionTestCommand"))
    assert lines[:4] == ["If RegressionTestAvailable() Then", QUALIFIED + 'Test_RunRegression"', "Exit Sub", "End If"]
    assert lines[4].startswith('ShowMessageLater "This workbook has no regression test')
    body = procedure("M_Main", "RegressionTestCommand")
    assert "production workbook" in body and "SH_TEST" in body and "vbInformation" in body
    # Only the command and the test sheet name the macro of the test modules
    main = (REPO_ROOT / "src" / "modules" / "M_Main.bas").read_text(encoding="ascii")
    assert main.count("'!Test_RunRegression\"") == 1


def test_a_production_build_adds_no_test_button() -> None:
    body = procedure("M_Setup", "SheetButtons")
    lines = statements(body)
    assert "HasTest = RegressionTestAvailable()" in lines
    order = ["Case sheetName = SH_CONTROL And HasTest", "SheetButtons = Array(RunItem, ClearItem, TestItem)",
             "Case sheetName = SH_CONTROL", "SheetButtons = Array(RunItem, ClearItem)",
             "Case sheetName = SH_TEST And HasTest", "SheetButtons = Array(TestItem)",
             "Case sheetName = SH_TEST", "SheetButtons = Empty"]
    positions = [lines.index(step) for step in order]
    assert positions == sorted(positions)


def test_the_ribbon_shows_the_test_group_only_with_the_regression_test() -> None:
    root = ET.parse(REPO_ROOT / "src" / "ribbon" / "customUI14.xml").getroot()
    group = root.find(f".//{NS}group[@id='grpTest']")
    assert group is not None and group.get("getVisible") == "Ribbon_HasRegressionTest"
    assert [c.get("id") for c in group] == ["btnTest"]
    assert statements(procedure("M_Main", "Ribbon_Test")) == ["RegressionTestCommand"]


def test_the_test_sheet_and_control_say_that_the_test_is_in_the_development_workbook() -> None:
    setup = (REPO_ROOT / "src" / "modules" / "M_Setup.bas").read_text(encoding="ascii")
    assert "then Run regression test in the development workbook; in the production workbook, compare" in setup
    assert "Clear outputs and, in the development workbook, Run regression test." in setup
