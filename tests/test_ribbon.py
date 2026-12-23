"""The FRTB-ASA ribbon tab: its custom UI part, its contract and its callbacks (#353)."""

from __future__ import annotations

import os
import re
import shutil
import struct
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
PART = REPO_ROOT / "src" / "ribbon" / "customUI14.xml"
CONTRACT = REPO_ROOT / "docs" / "ribbon.md"
MAIN = REPO_ROOT / "src" / "modules" / "M_Main.bas"
SETUP = REPO_ROOT / "src" / "modules" / "M_Setup.bas"
SCRIPT = REPO_ROOT / "tools" / "Add-RibbonTab.ps1"
NS = "{http://schemas.microsoft.com/office/2009/07/customui}"
PWSH = os.environ.get("PWSH") or shutil.which("pwsh")
CALLBACK_ATTRIBUTES = ("onLoad", "onAction", "getEnabled", "getPressed", "getVisible")
ICON_DIR = REPO_ROOT / "src" / "ribbon" / "icons"
ICONS = {"btnRun": "run", "btnValidate": "validate", "btnClear": "clear", "btnSample": "sample",
         "btnClearInputs": "clearinputs", "btnClearPortfolio": "clearportfolio", "btnReset": "reset",
         "mnuImport": "import", "btnValidateStaging": "validatestaging", "btnCommitImport": "commit",
         "btnClearImport": "clearimport", "mnuTemplates": "templates",
         "btnExport": "export", "btnTest": "test", "tglNav": "nav", "mnuGoTo": "goto"}


def controls() -> list[ET.Element]:
    """The commands of the tab: its buttons and toggle, without the entries of its menus."""
    root = ET.parse(PART).getroot()
    entries = {id(c) for menu in root.iter(f"{NS}menu") for c in menu}
    return [c for c in root.iter() if c.tag in (f"{NS}button", f"{NS}toggleButton") and id(c) not in entries]


def go_to_entries() -> list[ET.Element]:
    menu = ET.parse(PART).getroot().find(f".//{NS}menu[@id='mnuGoTo']")
    assert menu is not None
    return list(menu)


def contract_rows() -> dict[str, list[str]]:
    rows = {}
    for line in CONTRACT.read_text(encoding="utf-8").splitlines():
        cells = [c.strip().strip("`") for c in line.strip().strip("|").split("|")]
        if len(cells) == 7 and cells[1].startswith(("btn", "tgl")):
            rows[cells[1]] = cells
    return rows


def procedure_bodies(path: Path) -> dict[str, list[str]]:
    text = path.read_text(encoding="cp1252")
    bodies = {}
    for match in re.finditer(r"^Public (?:Sub|Function) (\w+)\(.*?\)[^\r\n]*\r?\n(.*?)^End (?:Sub|Function)", text, re.S | re.M):
        lines = [ln.strip() for ln in match.group(2).splitlines()]
        bodies[match.group(1)] = [ln for ln in lines if ln and not ln.startswith("'")]
    return bodies


def test_the_part_is_valid_and_every_control_has_a_screen_tip():
    root = ET.parse(PART).getroot()
    assert root.tag == f"{NS}customUI"
    assert root.get("onLoad") == "Ribbon_OnLoad"
    found = controls()
    assert [c.get("id") for c in found] == ["btnRun", "btnValidate", "btnClear", "btnSample", "btnClearInputs",
                                             "btnClearPortfolio", "btnReset",
                                             "btnValidateStaging", "btnCommitImport", "btnClearImport", "btnExport", "btnTest", "tglNav"]
    for control in [*found, *root.iter(f"{NS}menu")]:
        assert control.get("screentip") and control.get("supertip"), control.get("id")
    ids = [e.get("id") for e in root.iter() if e.get("id")]
    assert len(ids) == len(set(ids))


def test_the_contract_and_the_part_agree_on_every_control_and_callback():
    rows = contract_rows()
    found = controls()
    assert set(rows) == {c.get("id") for c in found}
    for control in found:
        _, identifier, kind, callback, _, enabled, tip = rows[str(control.get("id"))]
        assert (kind == "toggle button") == (control.tag == f"{NS}toggleButton"), identifier
        assert control.get("onAction") == callback, identifier
        assert control.get("screentip") == tip, identifier
        assert str(control.get("getEnabled", "always")) in enabled, identifier


def test_every_callback_exists_in_m_main_and_calls_only_what_the_contract_names():
    bodies = procedure_bodies(MAIN)
    rows = contract_rows()
    used = {c.get(a) for c in [ET.parse(PART).getroot(), *ET.parse(PART).getroot().iter()] for a in CALLBACK_ATTRIBUTES} - {None}
    assert used <= set(bodies), used - set(bodies)
    for control in controls():
        calls = rows[str(control.get("id"))][4]
        body = bodies[str(control.get("onAction"))]
        assert len(body) == 1 and calls in body[0], (control.get("id"), body)
    # The state callbacks return a state and nothing else; the load callback keeps the object
    assert bodies["Ribbon_IsIdle"] == ["returnedVal = Not mBusy"]
    assert bodies["Ribbon_CanValidateStaging"] == ["returnedVal = Not mBusy And StagingCanValidate()"]
    assert bodies["Ribbon_CanCommit"] == ["returnedVal = Not mBusy And StagingCanCommit()"]
    assert bodies["Ribbon_NavShown"] == ["returnedVal = NavigationVisible()"]
    assert bodies["Ribbon_HasRegressionTest"] == ["returnedVal = RegressionTestAvailable()"]
    assert bodies["Ribbon_OnLoad"] == ["Set mRibbon = ribbon"]
    assert "SetNavigationVisible" in procedure_bodies(SETUP) and "NavigationVisible" in procedure_bodies(SETUP)


def test_a_run_marks_the_workbook_busy_and_idle_again():
    text = MAIN.read_text(encoding="cp1252")
    run = text.split("Private Function ExecuteRun()", 1)[1].split("End Function", 1)[0]
    assert run.index("SetBusy True") < run.index("ExecuteClear") < run.index("SetBusy False")
    assert "mRibbon.Invalidate" in text


@pytest.mark.skipif(not PWSH, reason="PowerShell 7 (pwsh) is not installed")
def test_the_script_adds_the_part_and_one_relationship_and_is_idempotent(tmp_path):
    book = tmp_path / "book.xlsm"
    with zipfile.ZipFile(book, "w") as archive:
        archive.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                         '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                         '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>')
        archive.writestr("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        archive.writestr("xl/workbook.xml", "<workbook/>")
        archive.writestr("xl/vbaProject.bin", b"vba")
    for _ in range(2):
        done = subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-Workbook", str(book)],
                              capture_output=True, text=True, check=False)
        assert done.returncode == 0, done.stdout + done.stderr
    with zipfile.ZipFile(book) as archive:
        names = archive.namelist()
        assert names.count("customUI/customUI14.xml") == 1
        assert archive.read("customUI/customUI14.xml") == PART.read_bytes()
        assert archive.read("xl/vbaProject.bin") == b"vba" and archive.read("xl/workbook.xml") == b"<workbook/>"
        rels = archive.read("_rels/.rels").decode("utf-8")
        assert rels.count("ui/extensibility") == 1 and "officeDocument" in rels
        types = archive.read("[Content_Types].xml").decode("utf-8")
        assert 'Extension="xml"' in types and types.count('Extension="png"') == 1
        # The four icons, one relationship each, in the rels of the part
        for name in ICONS.values():
            assert names.count(f"customUI/images/{name}.png") == 1
            assert archive.read(f"customUI/images/{name}.png") == (ICON_DIR / f"{name}.png").read_bytes()
        part_rels = archive.read("customUI/_rels/customUI14.xml.rels").decode("utf-8")
        assert part_rels.count("/relationships/image") == len(ICONS)
        for name in ICONS.values():
            assert f'Id="{name}"' in part_rels and f'Target="images/{name}.png"' in part_rels


def test_the_build_script_adds_the_tab_after_every_save():
    """Every build has the tab (#346): the script adds it after the save, whatever the switches;
    -Ribbon is still accepted."""
    build = (REPO_ROOT / "tools" / "Build-Workbook.ps1").read_text(encoding="cp1252")
    assert "[switch]$Ribbon" in build and "$Template -and $Ribbon" not in build
    assert build.index("$workbook.SaveAs($OutputPath, 52)") < build.index("Join-Path $PSScriptRoot 'Add-RibbonTab.ps1'")
    assert "if ($exitCode -eq 0) {" in build and "if ($Ribbon -and $exitCode -eq 0)" not in build


def test_the_template_carries_the_tab_as_the_sources_define_it():
    """The committed template has the custom UI part, its icons and the relationships (#346), so a
    build from it has the tab before Add-RibbonTab runs."""
    import sys
    sys.path.insert(0, str(REPO_ROOT / "tools"))
    import ribbon_template
    template = REPO_ROOT / "src" / "workbook" / "FRTB_Template.xlsx"
    assert ribbon_template.problems(template) == []
    assert ribbon_template.icon_names() == list(dict.fromkeys(ICONS.values()))


def test_the_go_to_menu_lists_every_sheet_of_the_bar_in_its_order_and_sections():
    """Each entry opens one sheet through Ribbon_GoTo, whose tag is the sheet name; the entries are the
    sheets of the navigation bar, in its order, under the titles of its sections (#346)."""
    config = (REPO_ROOT / "src" / "modules" / "CORE_Config.bas").read_text(encoding="cp1252")
    names = dict(re.findall(r'Public Const (SH_\w+)\s+As String = "([^"]+)"', config))
    setup = SETUP.read_text(encoding="cp1252")
    bar = [(section, names[constant]) for section, constant in re.findall(r'NavEntry = Array\("([^"]+)", (SH_\w+),', setup)]
    titles = {"START": "Start", "INPUTS": "Inputs", "CSV IMPORT": "CSV import", "PARAMETERS": "Parameters",
              "OUTPUTS": "Outputs", "TESTS & REFERENCE": "Tests and reference"}
    expected: list[tuple[str, str]] = []
    for section, sheet in bar:
        if ("title", titles[section]) not in expected:
            expected.append(("title", titles[section]))
        expected.append(("sheet", sheet))
    found = []
    for entry in go_to_entries():
        if entry.tag == f"{NS}menuSeparator":
            found.append(("title", str(entry.get("title"))))
        else:
            assert entry.tag == f"{NS}button" and entry.get("onAction") == "Ribbon_GoTo", entry.get("id")
            assert entry.get("tag") == entry.get("label"), entry.get("id")
            found.append(("sheet", str(entry.get("tag"))))
    assert found == expected and len(bar) == 33
    # Cover opens the menu, before Home (#611)
    assert bar[:2] == [("START", "Cover"), ("START", "Home")]
    body = procedure_bodies(MAIN)["Ribbon_GoTo"]
    assert body == ["GoToSheet control.Tag"]


def test_the_import_and_template_menus_have_one_entry_per_kind_of_file():
    """The Import CSV and CSV templates menus of the CSV import group list the kinds of the format, in
    its order, and pass the kind as the tag; the commands are enabled as they can run (#529)."""
    schema = (REPO_ROOT / "src" / "modules" / "CORE_CsvSchema.bas").read_text(encoding="cp1252")
    match = re.search(r'Public Const CSV_KINDS\s+As String = "([^"]+)"', schema)
    assert match
    kinds = match.group(1).split("|")
    root = ET.parse(PART).getroot()
    group = root.find(f".//{NS}group[@id='grpImport']")
    assert group is not None and group.get("label") == "CSV import"
    assert [c.get("id") for c in group] == ["mnuImport", "btnValidateStaging", "btnCommitImport", "btnClearImport",
                                          "mnuTemplates"]
    bodies = procedure_bodies(MAIN)
    for menu_id, callback, label, call in (("mnuImport", "Ribbon_ImportCsv", "{} file...", "ImportCsvAsked control.Tag"),
                                           ("mnuTemplates", "Ribbon_Template", "{} template...", "WriteCsvTemplateAsked control.Tag")):
        menu = group.find(f"{NS}menu[@id='{menu_id}']")
        assert menu is not None and menu.get("getEnabled") == "Ribbon_IsIdle"
        assert [e.get("tag") for e in menu] == kinds, menu_id
        assert all(e.get("onAction") == callback and e.get("label") == label.format(e.get("tag")) for e in menu), menu_id
        assert bodies[callback] == [call]
    # Validate staging needs staged rows; Commit import needs every staged sheet VALID
    staging = procedure_bodies(REPO_ROOT / "src" / "modules" / "CORE_Staging.bas")
    assert "STAGING_EMPTY" in " ".join(staging["StagingCanValidate"])
    assert "STAGING_VALID" in " ".join(staging["StagingCanCommit"])
    # A command re-checks when it runs, and a busy workbook refreshes the states
    assert bodies["Ribbon_ValidateStaging"] == ["ValidateStaging"] and bodies["Ribbon_CommitImport"] == ["CommitStaging"]
    # Clear CSV import is enabled as Validate staging is: while idle and when an Import_ sheet holds rows (#671)
    clear = group.find(f"{NS}button[@id='btnClearImport']")
    assert clear is not None and clear.get("getEnabled") == "Ribbon_CanValidateStaging"
    assert bodies["Ribbon_ClearImport"] == ["ClearAllStagingAsked"]


def test_the_tab_is_called_frtb_asa_in_the_part_and_in_the_documents():
    tabs = ET.parse(PART).getroot().findall(f".//{NS}tab")
    assert [tab.get("label") for tab in tabs] == ["FRTB-ASA"]
    for document in (CONTRACT, REPO_ROOT / "docs" / "workbook-guide.md"):
        text = document.read_text(encoding="utf-8")
        assert "**FRTB-ASA** tab" in text or "**FRTB-ASA** ribbon tab" in text, document.name
        assert "**FRTB-SA** tab" not in text and "**FRTB-SA** ribbon tab" not in text, document.name


def png_header(path: Path) -> tuple[int, int, int, int]:
    data = path.read_bytes()
    assert data[:8] == b"\x89PNG\r\n\x1a\n", path.name
    return struct.unpack(">IIBB", data[16:26])


def test_every_command_has_an_icon_of_its_own_and_the_files_and_the_contract_agree():
    root = ET.parse(PART).getroot()
    found = {str(c.get("id")): c for c in root.iter() if c.get("image")}
    assert {i: c.get("image") for i, c in found.items()} == ICONS
    assert all(c.get("imageMso") is None for c in found.values())
    assert len(set(ICONS.values())) == len(ICONS)
    contract = CONTRACT.read_text(encoding="utf-8")
    for control_id, name in ICONS.items():
        # The icon table of the contract names the control, its image and both files
        row = next(ln for ln in contract.splitlines() if ln.startswith(f"| `{control_id}` | `{name}` |"))
        assert f"`{name}.svg`" in row and f"`{name}.png`" in row, control_id
        # 64 by 64 pixels, 8 bits per channel, color type 6 (RGBA), so the corners are transparent
        assert png_header(ICON_DIR / f"{name}.png") == (64, 64, 8, 6), name
        assert (ICON_DIR / f"{name}.svg").read_text(encoding="utf-8").lstrip().startswith("<svg"), name
    assert sorted(p.name for p in ICON_DIR.iterdir()) == sorted(f"{n}.{e}" for n in ICONS.values() for e in ("png", "svg"))


def test_the_icons_share_one_style():
    # A navy tile (#1F3864) with white glyphs, as the contract says: every source draws the tile first
    for name in ICONS.values():
        svg = (ICON_DIR / f"{name}.svg").read_text(encoding="utf-8")
        assert re.search(r'<rect x="1.5" y="1.5" width="29" height="29" rx="6" fill="#1F3864"/>', svg), name
        assert "#FFFFFF" in svg and 'viewBox="0 0 32 32"' in svg, name


def test_the_toggle_hides_column_a_with_the_bar_and_the_bar_is_rebuilt_with_it_shown():
    setup = SETUP.read_text(encoding="cp1252")
    toggle = setup.split("Public Sub SetNavigationVisible", 1)[1].split("End Sub", 1)[0]
    assert "CurrentSheet.Shapes(ShapeIndex).Visible = shown" in toggle
    assert "CurrentSheet.Columns(1).Hidden = Not shown" in toggle
    # The buttons move with their cells, so the toggle moves none; it keeps the Saved flag
    assert "Buttons" not in toggle and "Offset" not in toggle
    assert "WasSaved = ThisWorkbook.Saved" in toggle and "ThisWorkbook.Saved = WasSaved" in toggle
    # A hidden column has no width to place the bar by
    bar = setup.split("Private Sub AddNavigationBar", 1)[1].split("End Sub", 1)[0]
    assert bar.index("ws.Columns(1).Hidden = False") < bar.index("BarWidth = ws.Columns(1).Width - 12")
    # The acceptance check toggles the bar and reads column A and the shapes of every sheet
    acceptance = (REPO_ROOT / "tests" / "modules" / "TEST_Acceptance.bas").read_text(encoding="cp1252")
    check = acceptance.split("Private Function CheckNavigation", 1)[1].split("End Function", 1)[0]
    assert "SetNavigationVisible (ToggleStep = 1)" in check and "Columns(1).Hidden" in check
    # The baseline is the shown bar, whatever state the workbook was saved in
    assert check.index("SetNavigationVisible True") < check.index("NavWidth(SheetIndex) = ")


def test_the_sheet_buttons_are_rounded_rectangles_that_move_with_their_cells():
    setup = SETUP.read_text(encoding="cp1252")
    row = setup.split("Private Sub AddButtonRow", 1)[1].split("End Sub", 1)[0]
    # A shape, not a form control, named btn_ plus its macro, with the macro assigned
    assert "ws.Shapes.AddShape(5," in row and "ws.Buttons.Add" not in row
    assert 'Button.Name = "btn_" & ' in row and "Button.OnAction = " in row
    # It follows its cells when column A is hidden, and keeps its size
    assert "Button.Placement = 2" in row and "Placement = 3" not in row
    # The style: navy run command, light blue others, a navy line, Aptos 11 pt bold
    assert 'IsPrimary = (CStr(ButtonDefs(LBound(ButtonDefs) + Index)(1)) = "RunFRTB")' in row
    assert "IIf(IsPrimary, COLOR_INPUT_HEADER, COLOR_TOTAL_FILL)" in row
    assert "IIf(IsPrimary, COLOR_WHITE, COLOR_INPUT_HEADER)" in row
    assert "Button.Line.Weight = 0.75" in row and "Font.Size = 11" in row and "Font.Bold = -1" in row
    # The shapes are removed by name before they are added again
    removal = setup.split("Private Sub RemoveButtons", 1)[1].split("End Sub", 1)[0]
    assert 'Left$(ws.Shapes(ShapeIndex).Name, 4) = "btn_"' in removal


def test_the_write_window_holds_screen_updating_off_and_gives_it_back_once():
    util = (REPO_ROOT / "src" / "modules" / "CORE_Sheet.bas").read_text(encoding="cp1252")
    begin = util.split("Public Sub BeginWrite", 1)[1].split("End Sub", 1)[0]
    end = util.split("Public Sub EndWrite", 1)[1].split("End Sub", 1)[0]
    # Held before the protection is lifted, so that the unprotecting does not flicker either
    assert begin.index("Application.ScreenUpdating = False") < begin.index("SetProtection False")
    assert "mScreenBeforeWrite = Application.ScreenUpdating" in begin
    # Given back after the protection returns, only when this window held it
    assert end.index("SetProtection True") < end.index("Application.ScreenUpdating = mScreenBeforeWrite")
    assert "If mScreenHeld Then" in end


def test_the_bar_has_start_at_the_top_and_two_triangles_that_toggle_it():
    setup = SETUP.read_text(encoding="cp1252")
    bar = setup.split("Private Sub AddNavigationBar", 1)[1].split("End Sub", 1)[0]
    # START, Cover and Home come first, in the rows that stay in view; the rest starts at the same
    # height on every sheet, below the frozen rows of the sheet that freezes most (#611, #674)
    assert "BarTop = ws.Cells(1, 1).Top + 5" in bar
    assert "If Position = 3 Then BarTop = lowerTop" in bar
    bars = setup.split("Public Sub AddNavigationBars", 1)[1].split("End Sub", 1)[0]
    assert "FirstScrollingRow(CStr(SheetNames(Index))) + 1, 1).Top" in bars
    assert "If SheetTop > LowerTop Then LowerTop = SheetTop" in bars
    assert "AddNavigationBar GetSheet(CStr(SheetNames(Index))), LowerTop" in bars
    assert "For Position = 1 To NAV_COUNT" in bar
    # Two triangles in B1, turned left and right, that follow their cells and run the macro
    assert "ws.Shapes.AddShape(7," in bar and "ws.Cells(1, 2)" in bar
    assert "NavShape.Rotation = IIf(ToggleStep = 0, 270, 90)" in bar and "NavShape.Placement = 2" in bar
    assert 'NavShape.OnAction = "ToggleNavigationBar"' in bar
    assert "NavShape.Name = IIf(ToggleStep = 0, NAV_TOGGLE_HIDE, NAV_TOGGLE_SHOW)" in bar
    assert "NavShape.Visible = IIf(ToggleStep = 0, -1, 0)" in bar
    # The toggle gives the triangle that shows the bar the opposite state
    toggle = setup.split("Public Sub SetNavigationVisible", 1)[1].split("End Sub", 1)[0]
    assert "Name = NAV_TOGGLE_SHOW Then" in toggle and ".Visible = Not shown" in toggle
    # The macro asks for the other state and refreshes the ribbon
    main = procedure_bodies(MAIN)
    assert main["ToggleNavigationBar"][:3] == ["PressFeedback", "If ButtonBlocked() Then Exit Sub",
                                           "SetNavigationVisible Not NavigationVisible()"]
    assert "mRibbon.Invalidate" in " ".join(main["ToggleNavigationBar"])
    config = (REPO_ROOT / "src" / "modules" / "CORE_Config.bas").read_text(encoding="cp1252")
    assert 'NAV_TOGGLE_HIDE As String = "NavToggleHide"' in config and 'NAV_TOGGLE_SHOW As String = "NavToggleShow"' in config
    # Both names start with Nav, so RemoveNavigation clears them with the bar
    assert 'Left$(ws.Shapes(Index).Name, 3) = "Nav"' in setup


def test_the_title_bar_starts_in_the_gutter_and_column_a_stays_black():
    setup = SETUP.read_text(encoding="cp1252")
    frame = setup.split("Private Sub ApplyFrame", 1)[1].split("End Sub", 1)[0]
    assert "ws.Cells(2, 1).Interior.Color = COLOR_BRAND_BAR" in frame
    assert "With ws.Range(ws.Cells(2, LAYOUT_FIRST_COL - 1), ws.Cells(2, lastCol))" in frame


def test_the_toggle_sets_the_bar_in_one_call_and_names_it_as_the_bar_is_built():
    setup = SETUP.read_text(encoding="cp1252")
    toggle = setup.split("Public Sub SetNavigationVisible", 1)[1].split("End Sub", 1)[0]
    # One call for the bar through a range of names, then the triangles; the loop is the fallback
    assert "CurrentSheet.Shapes.Range(NavigationShapeNames(CurrentSheet)).Visible = shown" in toggle
    assert toggle.index("Shapes.Range(") < toggle.index("For ShapeIndex = 1 To CurrentSheet.Shapes.Count")
    assert "CurrentSheet.Shapes(NAV_TOGGLE_HIDE).Visible = shown" in toggle
    assert "CurrentSheet.Shapes(NAV_TOGGLE_SHOW).Visible = Not shown" in toggle
    names = setup.split("Private Function NavigationShapeNames", 1)[1].split("End Function", 1)[0]
    bar = setup.split("Private Sub AddNavigationBar", 1)[1].split("End Sub", 1)[0]
    # The names are built as AddNavigationBar names the shapes it adds
    assert '"NavSection_" & Replace(SectionName, " ", "_")' in names and '"NavSection_" & Replace(SectionName, " ", "_")' in bar
    assert 'IIf(CStr(Entry(1)) = ws.Name, "Nav_Current", "Nav_" & CStr(Entry(1)))' in names
    assert '"Nav_" & CStr(Entry(1)) & "_Mark"' in names and '"Nav_" & CStr(Entry(1)) & "_Mark"' in bar
    assert 'NavShape.Name = IIf(IsCurrent, "Nav_Current", "Nav_" & CStr(Entry(1)))' in bar
    # The triangle sits 2 px (1.5 pt) further right than the first version
    assert "ws.Cells(1, 2).Left + 2.625" in bar


def test_a_build_from_the_template_makes_a_new_workbook_from_it():
    """Excel adds and changes shapes about four times faster in a new workbook than in one opened
    from a file, so the build adds a workbook from the copy of the template (#427)."""
    build = (REPO_ROOT / "tools" / "Build-Workbook.ps1").read_text(encoding="cp1252")
    assert "$workbook = $excel.Workbooks.Add($templateCopy)" in build
    assert "Workbooks.Open(" not in build
    # The copy is made before the workbook, and the source build still starts from an empty one
    assert build.index("Copy-Item -Path $templatePath -Destination $templateCopy") < build.index("Workbooks.Add($templateCopy)")
    assert "$workbook = $excel.Workbooks.Add()" in build


def test_the_bar_sets_each_common_property_once_per_sheet():
    setup = SETUP.read_text(encoding="cp1252")
    bar = setup.split("Private Sub AddNavigationBar", 1)[1].split("End Sub", 1)[0]
    add, fmt = bar.split("' FORMAT", 1)
    # The loop adds each shape with its name, place, caption, link and strip color, and no more
    assert "TextFrame.Characters.Font" not in add and "TextFrame.Margin" not in add
    assert "Line.Visible" not in add and "NavShape.Fill" not in add
    assert "NavShape.TextFrame.Characters.Text = CStr(Entry(1))" in add
    assert "StripShape.Fill.ForeColor.RGB = IIf(IsCurrent, COLOR_BRAND_TEXT, StripColor)" in add
    # Shapes.Range takes an array of String, not of Variant
    for name in ("HeadingNames()", "EntryNames()", "BarNames()"):
        assert re.search(re.escape(name) + r"\s+As String", bar)
    names = setup.split("Private Function NavigationShapeNames", 1)[1].split("End Function", 1)[0]
    assert re.search(r"Dim Names\(\)\s+As String", names)
    # One call per property for all the headings, all the entries and all the lines
    assert "ws.Shapes.Range(BarNames).Line.Visible = 0" in fmt
    headings = fmt.split("With ws.Shapes.Range(HeadingNames)", 1)[1].split("End With", 1)[0]
    entries = fmt.split("With ws.Shapes.Range(EntryNames)", 1)[1].split("End With", 1)[0]
    current = fmt.split('With ws.Shapes("Nav_Current")', 1)[1].split("End With", 1)[0]
    assert ".Fill.Visible = 0" in headings and ".TextFrame2.VerticalAnchor = 4" in headings
    assert ".TextFrame2.TextRange.Font.Size = 7" in headings and ".Font.Bold = -1" in headings
    assert ".TextFrame2.TextRange.Font.Fill.ForeColor.RGB = COLOR_BRAND_TEXT" in headings
    assert ".Fill.ForeColor.RGB = COLOR_NAV_ENTRY" in entries and ".TextFrame2.MarginLeft = 9" in entries
    assert ".TextFrame2.VerticalAnchor = 3" in entries and ".ParagraphFormat.Alignment = 1" in entries
    assert ".TextFrame2.TextRange.Font.Size = 9" in entries and ".Font.Bold = 0" in entries
    assert ".TextFrame2.TextRange.Font.Fill.ForeColor.RGB = COLOR_NAV_TEXT" in entries
    assert ".Fill.ForeColor.RGB = COLOR_TITLE_BAR" in current and "COLOR_WHITE" in current
    # The current entry is drawn after the other entries, so their color does not cover it
    assert fmt.index("With ws.Shapes.Range(EntryNames)") < fmt.index('With ws.Shapes("Nav_Current")')


def test_the_panes_and_the_bar_read_the_frozen_rows_from_one_rule():
    """ApplyWindowSettings freezes the rows above FirstScrollingRow, which the bar reads too (#674)."""
    setup = SETUP.read_text(encoding="cp1252")
    panes = setup.split("Private Sub ApplyWindowSettings", 1)[1].split("End Sub", 1)[0]
    assert "FirstRow = FirstScrollingRow(CurrentSheet.Name)" in panes
    assert "CurrentSheet.Cells(FirstRow, LAYOUT_FIRST_COL).Select" in panes
    rule = setup.split("Public Function FirstScrollingRow", 1)[1].split("End Function", 1)[0]
    rows = re.findall(r"FirstScrollingRow = (\S.*)", rule)
    assert [r.strip() for r in rows] == ["0", "LAYOUT_FIRST_DATA_ROW", "STAGING_FIRST_DATA_ROW",
                                         "LAYOUT_HEADER_ROW + 2", "4"]
