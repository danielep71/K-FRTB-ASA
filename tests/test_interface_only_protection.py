"""Protection for the interface only: the sheets stay protected for the user, and a macro writes without opening them (#349, #353).

Excel alone shows it; here the text of the modules is checked, and the LibreOffice runs of the other tests show that a host
which does not keep the option still works through the unprotect and protect of each write window.
"""

from __future__ import annotations

from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SHEET = (ROOT / "src" / "modules" / "CORE_Sheet.bas").read_text(encoding="cp1252")
ACCEPTANCE = (ROOT / "tests" / "modules" / "TEST_Acceptance.bas").read_text(encoding="cp1252")


def body(text: str, start: str, end: str) -> str:
    return text.split(start, 1)[1].split(end, 1)[0]


def test_a_sheet_is_protected_for_the_interface_only_in_excel_and_the_old_way_elsewhere() -> None:
    sheet = body(SHEET, "Private Sub ProtectSheet", "End Sub")
    excel, other = sheet.split("ElseIf Left$(ws.Name, 3)", 1)
    assert excel.count("UserInterfaceOnly:=True") == 2 and "UserInterfaceOnly" not in other
    assert "If KeepsInterfaceOnly() Then" in excel


def test_the_window_protects_each_sheet_once_and_leaves_it_alone_afterwards() -> None:
    protection = body(SHEET, "Private Sub SetProtection", "End Sub")
    # A sheet already protected for the interface only is skipped; the others are opened, unlocked and protected that way
    assert "If Not (TargetSheet.ProtectContents And TargetSheet.ProtectionMode) Then" in protection
    assert protection.index("ProtectSheet TargetSheet") < protection.index("TargetSheet.ProtectionMode Then")
    # Opening and closing a window do the same, so a sheet made inside a window is protected at its end
    excel_branch = protection.split("If KeepsInterfaceOnly() Then", 1)[1].split("Else\n", 1)[0]
    assert "If Not turnOn Then" not in excel_branch and "TargetSheet.Protect " not in excel_branch
    assert "ThisWorkbook.Protect Structure:=True, Windows:=False" in protection


def test_a_host_that_does_not_keep_the_option_falls_back_to_the_old_way() -> None:
    protection = body(SHEET, "Private Sub SetProtection", "End Sub")
    assert "TargetSheet.Unprotect \"\"\n                                mUiOnlyRefused = True" in protection
    host = body(SHEET, "Private Function KeepsInterfaceOnly", "End Function")
    assert "ThisWorkbook.Worksheets(1).ProtectionMode" in host and "KeepsInterfaceOnly = mHostKnowsMode And Not mUiOnlyRefused" in host
    # LibreOffice calls itself Excel, so the host is not told by its name
    assert "Application.Name" not in host.split("'------------------------------------------------------------------------------\n' DECLARE", 1)[1]


def test_the_acceptance_check_requires_the_interface_only_protection_and_a_script_that_writes() -> None:
    check = body(ACCEPTANCE, "Private Function CheckProtection", "End Function")
    assert "ManagedSheet.ProtectContents And ManagedSheet.ProtectionMode" in check
    assert "If WriteRefused(GetSheet(SH_OUT_SUMMARY).Cells(LAYOUT_HEADER_ROW, LAYOUT_FIRST_COL)) Then" in check
    assert "BeginWrite" in check and "EndWrite" in check


def test_the_template_build_deletes_the_shapes_in_a_macro_not_from_the_script() -> None:
    # A call from outside the workbook is not covered by the protection for the interface only, so the deletion is a macro
    script = (ROOT / "tools" / "Build-Workbook.ps1").read_text(encoding="utf-8")
    assert "$excel.Run($prefix + 'RemoveSheetShapes')" in script
    assert ".Shapes" not in script and "OpenWriteWindow" not in script
    setup = (ROOT / "src" / "modules" / "M_Setup.bas").read_text(encoding="cp1252")
    shapes = body(setup, "Public Sub RemoveSheetShapes", "End Sub")
    assert "BeginWrite" in shapes and "EndWrite" in shapes and ".Delete" in shapes
    assert "OpenWriteWindow" not in setup and "CloseWriteWindow" not in setup


def test_home_is_counted_in_its_sheet_list_and_not_in_its_title() -> None:
    # The title of Home is in column C, so the list is counted from the first table down
    check = body(ACCEPTANCE, "Private Function CheckNavigation", "End Function")
    assert 'Range("C" & LAYOUT_HEADER_ROW & ":C1000")' in check and 'Range("C:C")' not in check


def test_the_key_highlight_probe_names_the_rules_of_a_cell_that_is_not_red() -> None:
    check = body(ACCEPTANCE, "Private Function CheckKeyHighlights", "End Function")
    assert "FormatConditions.Count" in check and "ScreenUpdating" not in check


def test_the_rule_is_added_to_a_sheet_opened_for_it_and_protected_again() -> None:
    # Excel refuses FormatConditions.Add on a sheet protected for the interface only, even from a macro
    setup = (ROOT / "src" / "modules" / "M_Setup.bas").read_text(encoding="cp1252")
    rule = body(setup, "Private Sub MarkDuplicateKeys", "End Sub")
    add = rule.index("Set FormatRule = KeyRange.FormatConditions.Add(")
    assert rule.index("WasLifted = LiftSheetProtection(ws)") < add < rule.index("If WasLifted Then RestoreSheetProtection ws")
    lift = body(SHEET, "Public Function LiftSheetProtection", "End Function")
    assert "ws.Unprotect vbNullString" in lift and "LiftSheetProtection = Not ws.ProtectContents" in lift
    assert "ProtectSheet ws" in body(SHEET, "Public Sub RestoreSheetProtection", "End Sub")


def test_the_sheet_where_the_host_refuses_the_option_is_protected_the_old_way_when_turning_on() -> None:
    # LibreOffice takes the option and does not keep it; found on the first sheet of a closing window,
    # that sheet was left open while the sheets after it were protected (Home in the template)
    protection = body(SHEET, "Private Sub SetProtection", "End Sub")
    refused = protection.split("mUiOnlyRefused = True", 1)[1].split("End If", 1)[0]
    assert "If turnOn Then ProtectSheet TargetSheet" in refused


def test_the_template_build_keeps_the_boxes_of_the_notes() -> None:
    # Excel lists the box of a note among the shapes of its sheet; the header notes belong in the template (#346)
    setup = (ROOT / "src" / "modules" / "M_Setup.bas").read_text(encoding="cp1252")
    shapes = body(setup, "Public Sub RemoveSheetShapes", "End Sub")
    assert "Const MSO_COMMENT           As Long = 4" in shapes
    assert "If SheetItem.Shapes(ShapeIndex).Type <> MSO_COMMENT Then SheetItem.Shapes(ShapeIndex).Delete" in shapes


def test_a_note_already_in_place_is_left_as_it_is() -> None:
    # Load sample data rebuilds the input sheets, whose 40 notes are already there (#425)
    notes = body(SHEET, "Public Sub WriteHeaderNotes", "End Sub")
    compare = "If HasNote <> (Len(NoteText) > 0) Or CurrentText <> NoteText Then"
    assert "If HasNote Then CurrentText = NoteCell.Comment.Text" in notes
    assert notes.index("If HasNote Then CurrentText = NoteCell.Comment.Text") < notes.index(compare)
    # The sheet is opened, and the note removed and added, only for a note that differs
    written = notes.split(compare, 1)[1]
    assert written.index("WasLifted = LiftSheetProtection(ws)") < written.index("NoteCell.ClearComments")
    code = notes.split("\n' WRITE THE NOTES", 1)[1]
    assert "LiftSheetProtection" not in code.split(compare, 1)[0]


def test_a_note_that_cannot_be_read_is_written_again_or_removed() -> None:
    # An error on reading leaves HasNote True and no text: a header that needs a note gets it
    # again, and one that needs none loses whatever note it has (#427)
    notes = body(SHEET, "Public Sub WriteHeaderNotes", "End Sub")
    read = notes.split("HasNote = Not (NoteCell.Comment Is Nothing)", 1)[0].rsplit("For NoteIndex", 1)[1]
    assert "HasNote = True" in read and "CurrentText = vbNullString" in read
    assert "HasNote = False" not in notes


def test_the_acceptance_check_reads_the_notes_before_and_after_load_sample_data() -> None:
    check = body(ACCEPTANCE, "Private Function CheckHeaderNotes", "End Function")
    assert "If Pass = 2 Then LoadSampleData" in check
    assert 'NoteShapes(Pass) = NoteShapes(Pass) & HeaderCell.Comment.Shape.ID & ","' in check
    assert 'If NoteShapes(2) <> NoteShapes(1) Then Problems = Problems & "Load sample data wrote the notes again; "' in check
