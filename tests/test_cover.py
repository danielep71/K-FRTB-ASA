# SPDX-License-Identifier: MIT
"""The Cover sheet (#611): layout, mosaic, status formulas, notice and identity."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pytest

import build_template
import cover_mosaic
import lo_runner
import traceability
from conftest import require_libreoffice

REPO_ROOT = Path(__file__).resolve().parents[1]
MODULES = REPO_ROOT / "src" / "modules"
SETUP = (MODULES / "M_Setup.bas").read_text(encoding="cp1252")
MAIN = (MODULES / "M_Main.bas").read_text(encoding="cp1252")
CONFIG = (MODULES / "CORE_Config.bas").read_text(encoding="cp1252")
WORKBOOK_CODE = (REPO_ROOT / "src" / "document" / "ThisWorkbook.cls").read_text(encoding="cp1252")
NOTICE = "Macros are disabled: open the file again and click Enable Content."
NO_IDENTITY = "Entity and classification: set them in [IDENTITY] on Control."
STATUS_LABELS = ["Reporting currency", "Outputs", "Last run", "Total capital requirement (EUR)",
                 "Errors and warnings", "Parameters"]


def procedure(name: str, text: str = SETUP) -> str:
    match = re.search(rf"^(?:Public |Private )?(?:Sub|Function) {name}\b.*?^End (?:Sub|Function)", text, re.M | re.S)
    assert match, name
    return match.group(0)


def constant(name: str, text: str = SETUP) -> str:
    match = re.search(rf"Const {name}\s+As \w+ = (\S+)", text)
    assert match, name
    return match.group(1).strip('"')


def column_fills(ws: Any) -> dict[tuple[int, int], str]:
    """The solid fill of each cell of the mosaic area, as RRGGBB."""
    fills = {}
    for row in range(cover_mosaic.FIRST_ROW, cover_mosaic.FIRST_ROW + cover_mosaic.ROWS):
        for column in range(cover_mosaic.FIRST_COLUMN, cover_mosaic.FIRST_COLUMN + cover_mosaic.COLUMNS):
            fill = ws.cell(row, column).fill
            if fill.fill_type == "solid":
                fills[(row, column)] = str(fill.fgColor.rgb)[-6:]
    return fills


@pytest.fixture(scope="module")
def template() -> openpyxl.Workbook:
    return openpyxl.load_workbook(build_template.TEMPLATE)


@pytest.fixture(scope="module")
def template_values() -> openpyxl.Workbook:
    return openpyxl.load_workbook(build_template.TEMPLATE, data_only=True)


# --------------------------------------------------------------------------
# The mosaic
# --------------------------------------------------------------------------
def test_the_python_twin_holds_the_constants_of_the_build() -> None:
    for name, value in (("COVER_SEED", cover_mosaic.SEED), ("COVER_FIRST_ROW", cover_mosaic.FIRST_ROW),
                        ("COVER_ROWS", cover_mosaic.ROWS), ("COVER_FIRST_COLUMN", cover_mosaic.FIRST_COLUMN),
                        ("COVER_COLUMNS", cover_mosaic.COLUMNS), ("COVER_FADE", cover_mosaic.FADE)):
        assert int(constant(name)) == value, name
    palette = re.search(r"Palette = Array\(([^)]*)\)", procedure("CoverMosaicFills"))
    assert palette and tuple(re.findall(r'"([0-9A-F]{6})"', palette.group(1))) == cover_mosaic.PALETTE


def test_the_generator_is_the_minimal_standard_one() -> None:
    # Park and Miller: from a state of 1, the 10 000th state is 1 043 618 065
    state = 1
    for _ in range(10_000):
        state = cover_mosaic.next_random(state)
    assert state == 1_043_618_065
    body = procedure("CoverMosaicNext")
    assert "NextState = 16807& * (state Mod 127773) - 2836& * (state \\ 127773)" in body
    assert "If NextState <= 0 Then NextState = NextState + 2147483647" in body


def test_the_mosaic_of_the_template_is_the_one_the_python_twin_computes(template: openpyxl.Workbook) -> None:
    expected = cover_mosaic.fills()
    assert len(expected) > 300
    assert column_fills(template["Cover"]) == expected


# --------------------------------------------------------------------------
# The sheet
# --------------------------------------------------------------------------
def test_cover_is_the_first_sheet_and_the_workbook_opens_on_it(template: openpyxl.Workbook) -> None:
    assert template.sheetnames[0] == "Cover"
    active = template.active
    assert active is not None and active.title == "Cover"


def test_cover_is_one_screen_without_grid_headings_or_panes(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    view = ws.sheet_view
    assert view.showGridLines is False and view.showRowColHeaders is False
    assert ws.freeze_panes is None and view.pane is None
    assert ws.sheet_properties.tabColor is not None and ws.sheet_properties.tabColor.rgb == "FF1F3864"
    assert all(ws.row_dimensions[row].height == 18 for row in range(1, 25))
    assert ws.max_row == 24 and ws.max_column == 34


def test_cover_prints_on_one_landscape_page_centered(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    setup = ws.page_setup
    assert setup.orientation == "landscape" and setup.fitToWidth == 1 and setup.fitToHeight == 1
    fit = ws.sheet_properties.pageSetUpPr
    assert fit is not None and fit.fitToPage
    assert ws.print_options.horizontalCentered and ws.print_options.verticalCentered
    assert str(ws.print_area) == "'Cover'!$A$1:$AH$24"
    footer = ws.oddFooter
    assert not ws.print_title_rows and (footer is None or footer.center is None or not footer.center.text)


def test_cover_has_no_input_and_no_navigation_bar(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    assert ws.protection.sheet
    assert all(cell.protection.locked for row in ws.iter_rows() for cell in row)
    assert "If CStr(SheetNames(Index)) <> SH_COVER And SheetExists(CStr(SheetNames(Index))) Then" in procedure(
        "AddNavigationBars")
    assert "If CStr(SheetNames(Index)) <> SH_COVER And SheetExists(CStr(SheetNames(Index))) Then" in procedure(
        "SetNavigationVisible")
    assert "Case sheetName = SH_CONTROL And HasTest" in procedure("SheetButtons")
    assert "SH_COVER" not in procedure("SheetButtons")


def test_the_title_block_names_the_product_its_version_and_scope(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    version = constant("APP_VERSION", CONFIG)
    assert ws["B3"].value == f"K-FRTB-ASA \u00b7 VERSION {version}"
    assert ws["B4"].value == "K-FRTB-ASA" and ws["B4"].font.sz == 40
    assert ws["B7"].value == "FRTB standardized approach: own funds requirements for market risk"
    assert ws["B9"].value == "EU CRR3: sensitivities-based method, default risk charge and residual risk add-on"
    assert {str(merged) for merged in ws.merged_cells.ranges} == {"B4:C6", "B7:C8", "B9:C10"}


def test_the_links_open_the_sheets_to_start_from(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    links = [ws[address].value for address in ("B21", "C21", "B22", "C22")]
    assert links == [f'=HYPERLINK("#\'{name}\'!A1","{name}")' for name in ("Home", "Results", "Out_Summary", "README")]


# --------------------------------------------------------------------------
# The status, the notice and the footer
# --------------------------------------------------------------------------
def test_the_status_formulas_find_their_values_by_key(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    formulas = {address: str(ws[address].value) for address in ("C13", "C15", "C16", "C17", "C18", "B24")}
    assert 'MATCH("REPORTING_CCY",Control!$C:$C,0)' in formulas["C13"]
    for address, key in (("C15", "LAST_RUN"), ("C16", "TOTAL"), ("C17", "ERRORS"), ("C17", "WARNINGS"),
                         ("C18", "PARAMETERS")):
        assert f'INDEX(Out_Summary!$D:$D,MATCH("{key}",Out_Summary!$C:$C,0))' in formulas[address], key
    assert 'MATCH("ENTITY",Control!$C:$C,0)' in formulas["B24"] and 'MATCH("CLASSIFICATION",Control!$C:$C,0)' in formulas["B24"]
    assert str(ws["C14"].value).startswith("=IF(MID(Out_Summary!$E$1,10,40)=\"CURRENT\"")
    assert ws["C16"].number_format == "#,##0"


def test_the_template_shows_no_run_the_notice_and_where_to_set_the_identity(template_values: openpyxl.Workbook) -> None:
    ws = template_values["Cover"]
    assert [ws.cell(row, 2).value for row in range(13, 19)] == STATUS_LABELS
    assert [ws.cell(row, 3).value for row in range(13, 19)] == ["EUR", "No run yet", "No run yet", "\u2013",
                                                                "No run yet", "No run yet"]
    assert ws["B23"].value == NOTICE
    assert ws["B24"].value == NO_IDENTITY


def test_a_run_fills_the_status(lo_default_run: openpyxl.Workbook) -> None:
    ws = lo_default_run["Cover"]
    summary = {row[2]: row[3] for row in lo_default_run["Out_Summary"].iter_rows(min_row=6, values_only=True) if row[2]}
    assert ws["C13"].value == "EUR"
    assert ws["C14"].value == "Current: the outputs match the workbook"
    assert ws["C15"].value == summary["LAST_RUN"]
    assert re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}", ws["C15"].value)
    assert ws["C16"].value == pytest.approx(summary["TOTAL"])
    errors, warnings = int(str(summary["ERRORS"])), int(str(summary["WARNINGS"]))
    assert ws["C17"].value == (f"{errors} error{'s' if errors != 1 else ''}, "
                               f"{warnings} warning{'s' if warnings != 1 else ''}")
    assert ws["C18"].value == summary["PARAMETERS"] == "AS DELIVERED"


def test_the_notice_reads_a_workbook_name_that_every_saved_file_holds_false(template: openpyxl.Workbook) -> None:
    assert template["Cover"]["B23"].value == f'=IF(FRTB_MacrosEnabled,"","{NOTICE}")'
    assert template.defined_names["FRTB_MacrosEnabled"].attr_text == "FALSE"
    assert constant("NAME_MACROS_ENABLED", CONFIG) == "FRTB_MacrosEnabled"
    # LibreOffice without a view refuses Names.Add, so its runner defines the name (tools/lo_runner.py)
    assert lo_runner.workbook_names() == {"FRTB_MacrosEnabled": "FALSE"}
    assert 'ThisWorkbook.Names.Add Name:=NAME_MACROS_ENABLED, RefersTo:="=FALSE"' in procedure("BuildCover")


def test_the_workbook_module_opens_on_cover_and_keeps_the_notice_in_saved_files() -> None:
    handlers = dict(re.findall(r"Private Sub (Workbook_\w+)\([^)]*\)\r?\n(?:\s*'[^\r\n]*\r?\n)*\s*([^\r\n]+)", WORKBOOK_CODE))
    assert handlers == {"Workbook_SheetActivate": "M_Main.OutputSheetShown Sh.Name",
                        "Workbook_Open": "M_Main.WorkbookOpened",
                        "Workbook_BeforeSave": "M_Main.WorkbookSaving",
                        "Workbook_AfterSave": "M_Main.WorkbookSaved Success"}
    opened = procedure("WorkbookOpened", MAIN).split("Const PROC_NAME", 1)[1]
    # The status of Cover reads the state on Out_Summary: the open checks it, since activating the
    # sheet that is already active raises no event
    order = [opened.index(text) for text in ("WasSaved = ThisWorkbook.Saved", "ActivateFirstSheet",
                                              "SetMacrosEnabledName True", "RefreshOutputsState",
                                              "ThisWorkbook.Saved = WasSaved")]
    assert order == sorted(order)
    assert "SetMacrosEnabledName False" in procedure("WorkbookSaving", MAIN)
    saved = procedure("WorkbookSaved", MAIN)
    assert "SetMacrosEnabledName True" in saved and "If success Then ThisWorkbook.Saved = True" in saved
    assert 'ThisWorkbook.Names(NAME_MACROS_ENABLED).RefersTo = IIf(enabled, "=TRUE", "=FALSE")' in procedure(
        "SetMacrosEnabledName", MAIN)
    first = procedure("ActivateFirstSheet").split("' ACTIVATE", 1)[1]
    assert first.index("SheetExists(SH_COVER)") < first.index("SheetExists(SH_HOME)")


def test_the_identity_table_is_blank_editable_and_not_read_by_the_run(template: openpyxl.Workbook) -> None:
    ws = template["Control"]
    rows = {ws.cell(row, 3).value: row for row in range(1, ws.max_row + 1) if ws.cell(row, 3).value}
    heading = rows["[IDENTITY]  Identity shown on Cover"]
    assert [ws.cell(heading + 1, column).value for column in (3, 4, 5)] == ["Code", "Value", "Description"]
    for key in ("ENTITY", "CLASSIFICATION"):
        cell = ws.cell(rows[key], 4)
        assert rows[key] > heading and cell.value is None and not cell.protection.locked, key
    # The run reads [SETTINGS] only: the fingerprint and the delivered comparison leave the identity out
    names = procedure("ParameterTableNames", (MODULES / "CORE_Params.bas").read_text(encoding="cp1252"))
    assert '"SETTINGS"' in names and "IDENTITY" not in names
    assert traceability.RUN_UNREAD_TABLES == ("Control.IDENTITY",)
    assert "Control.IDENTITY" not in traceability.template_parameters(REPO_ROOT)


def test_the_footer_shows_the_identity_and_restore_keeps_it(tmp_path: Path) -> None:
    require_libreoffice()
    book = tmp_path / "identity.xlsx"
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    ws = wb["Control"]
    rows = {ws.cell(row, 3).value: row for row in range(1, ws.max_row + 1) if ws.cell(row, 3).value}
    ws.cell(rows["ENTITY"], 4).value = "Example entity"
    ws.cell(rows["CLASSIFICATION"], 4).value = "Internal"
    wb.save(book)
    out = tmp_path / "restored.xlsx"
    assert lo_runner.run(out, ["M_Setup.RestoreParameters"], input_book=book) == []
    result = openpyxl.load_workbook(out, data_only=True)
    control = result["Control"]
    assert control.cell(rows["ENTITY"], 4).value == "Example entity"
    assert control.cell(rows["CLASSIFICATION"], 4).value == "Internal"
    assert result["Cover"]["B24"].value == "Example entity \u00b7 Internal"


def test_the_template_defines_the_name_once_as_false() -> None:
    with zipfile.ZipFile(build_template.TEMPLATE) as archive:
        workbook = archive.read("xl/workbook.xml").decode("utf-8")
    assert re.findall(r'<definedName[^>]*name="FRTB_MacrosEnabled"[^>]*>([^<]*)<', workbook) == ["FALSE"]
