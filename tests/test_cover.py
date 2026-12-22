# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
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
    for name in ("SEED", "FIRST_ROW", "ROWS", "FIRST_COLUMN", "COLUMNS", "TILE_ROWS", "TILE_COLUMNS", "FADE_LEFT",
                 "FADE_RIGHT", "FADE_TOP", "FADE_BOTTOM", "JITTER", "SHADES"):
        assert int(constant(f"COVER_{name}")) == getattr(cover_mosaic, name), name
    ramp = re.search(r"Ramp = Array\(([^)]*)\)", procedure("CoverMosaicFills"))
    assert ramp and tuple(re.findall(r'"([0-9A-F]{6})"', ramp.group(1))) == cover_mosaic.STEPS
    # The cover ends with the mosaic
    assert int(constant("COVER_LAST_ROW")) == cover_mosaic.FIRST_ROW + cover_mosaic.ROWS - 1
    assert int(constant("COVER_LAST_COLUMN")) == cover_mosaic.FIRST_COLUMN + cover_mosaic.COLUMNS - 1


def test_the_smooth_step_runs_from_0_to_1000_as_the_build_computes_it() -> None:
    assert [cover_mosaic.smooth(step, 4) for step in range(6)] == [0, 156, 500, 843, 1000, 1000]
    body = procedure("CoverSmooth")
    assert "If stepIndex >= steps Then" in body
    assert ("CoverSmooth = ((3 * stepIndex * stepIndex * steps - 2 * stepIndex * stepIndex * stepIndex) * 1000) \\ _"
            in body)
    # Every product of the build stays within a Long
    fade = max(cover_mosaic.FADE_LEFT, cover_mosaic.FADE_RIGHT, cover_mosaic.FADE_TOP, cover_mosaic.FADE_BOTTOM)
    assert 3 * fade ** 3 * 1000 < 2**31 - 1


def test_the_shades_are_few_and_closer_together_near_white() -> None:
    positions = [cover_mosaic.shade_position(level) for level in range(cover_mosaic.SHADES)]
    assert positions[0] == 0 and positions[-1] == 1000
    gaps = [high - low for low, high in zip(positions, positions[1:], strict=False)]
    assert gaps == sorted(gaps)
    assert cover_mosaic.shade_color(0) == "FFFFFF" and cover_mosaic.shade_color(cover_mosaic.SHADES - 1) == "1F486F"
    assert [cover_mosaic.shade_level(darkness) for darkness in (0, positions[1], 999, 1000)] == [
        0, 1, cover_mosaic.SHADES - 1, cover_mosaic.SHADES - 1]
    # One color per shade but white: the palette that LibreOffice keeps when it saves the template
    assert set(cover_mosaic.fills().values()) == {cover_mosaic.shade_color(level)
                                                  for level in range(1, cover_mosaic.SHADES)}


def test_the_mosaic_darkens_to_the_right_and_fades_to_white_at_its_edges() -> None:
    fills = cover_mosaic.fills()

    def darkness(row: int, column: int) -> int:
        color = fills.get((row, column), "FFFFFF")
        return 765 - sum(int(color[k:k + 2], 16) for k in (0, 2, 4))

    first, last = cover_mosaic.FIRST_COLUMN, cover_mosaic.FIRST_COLUMN + cover_mosaic.COLUMNS - 1
    middle = cover_mosaic.FIRST_ROW + cover_mosaic.ROWS // 2
    assert darkness(middle, first) == 0 and darkness(1, last - 20) < darkness(middle, last - 20)
    left = sum(darkness(row, first + 50) for row in range(1, cover_mosaic.ROWS + 1))
    right = sum(darkness(row, last - 10) for row in range(1, cover_mosaic.ROWS + 1))
    assert left < right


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
    assert column_fills(template["Cover"]) == expected


def test_the_other_sheets_keep_the_colors_of_the_palette(template: openpyxl.Workbook) -> None:
    # LibreOffice merges the colors of a workbook that uses more than its palette holds
    palette = {value.upper() for value in re.findall(r"Public Const COLOR_\w+\s+As Long = \d+\s+'([0-9A-Fa-f]{6})", CONFIG)}
    used = set()
    for ws in template.worksheets:
        if ws.title == "Cover":
            continue
        for row in ws.iter_rows():
            for cell in row:
                if cell.fill.fill_type == "solid":
                    used.add(str(cell.fill.fgColor.rgb)[-6:])
                if cell.font.color is not None and isinstance(cell.font.color.rgb, str):
                    used.add(cell.font.color.rgb[-6:])
    assert used and used <= palette, sorted(used - palette)


def test_the_build_fills_the_mosaic_a_rectangle_of_one_color_at_a_time() -> None:
    body = re.sub(r" _\n\s+", " ", procedure("PaintCoverMosaic"))  # one statement per line
    assert "Fills = CoverMosaicFills()" in body
    assert "If Painted(RowIndex, ColumnIndex + Wide) Or Fills(RowIndex, ColumnIndex + Wide) <> Fill Then Exit Do" in body
    assert body.count(".Interior.Color = Fill") == 1
    assert "PaintCoverMosaic CoverSheet" in procedure("BuildCover")


# --------------------------------------------------------------------------
# The sheet
# --------------------------------------------------------------------------
def test_cover_is_the_first_sheet_and_the_workbook_opens_on_it(template: openpyxl.Workbook) -> None:
    assert template.sheetnames[0] == "Cover"
    active = template.active
    assert active is not None and active.title == "Cover"


def test_cover_is_a_grid_of_small_cells_without_grid_headings_or_panes(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    view = ws.sheet_view
    assert view.showGridLines is False and view.showRowColHeaders is False
    assert ws.freeze_panes is None and view.pane is None
    assert ws.sheet_properties.tabColor is not None and ws.sheet_properties.tabColor.rgb == "FF1F3864"
    text_rows = {15: 13.5, 18: 36, 21: 24, 24: 15, 26: 13.5, 28: 13.5, 29: 13.5, 30: 13.5, 31: 13.5, 32: 13.5, 33: 13.5,
                 34: 13.5, 37: 13.5, 38: 13.5, 40: 13.5, 84: 12}
    assert {row: ws.row_dimensions[row].height for row in range(1, 87)} == {
        row: text_rows.get(row, 9.75) for row in range(1, 87)}
    # Excel and the template count the padding of a column in its width: 0.92 characters are 1.63
    widths = {(dimension.min, dimension.max): dimension.width for dimension in ws.column_dimensions.values()
              if dimension.min is not None and dimension.min <= 191}
    assert widths == {(1, 2): 3.75, (3, 191): 1.63}
    assert ws.max_row == 86 and ws.max_column == 191


def test_cover_prints_on_one_landscape_page_centered(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    setup = ws.page_setup
    assert setup.orientation == "landscape" and setup.fitToWidth == 1 and setup.fitToHeight == 1
    fit = ws.sheet_properties.pageSetUpPr
    assert fit is not None and fit.fitToPage
    assert ws.print_options.horizontalCentered and ws.print_options.verticalCentered
    assert str(ws.print_area) == "'Cover'!$A$1:$GI$86"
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
    assert ws["C15"].value == f"K-FRTB-ASA \u00b7 VERSION {version}"
    assert ws["C18"].value == "K-FRTB-ASA" and ws["C18"].font.sz == 27 and ws["C18"].font.b
    assert ws["C21"].value == "FRTB standardized approach: own funds requirements for market risk"
    assert ws["C21"].font.sz == 16
    assert ws["C24"].value == "EU CRR3: sensitivities-based method, default risk charge and residual risk add-on"
    assert ws["C24"].font.i
    assert not ws.merged_cells.ranges
    assert {str(ws[address].font.color.rgb) for address in ("C18", "C21", "C24", "U29")} == {"FF01305C"}
    assert {str(ws[address].font.color.rgb) for address in ("C15", "C28", "C37", "C38")} == {"FF164FA1"}


def test_the_links_open_the_sheets_to_start_from(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    links = [ws[address].value for address in ("C38", "K38", "S38", "AC38")]
    assert links == [f'=HYPERLINK("#\'{name}\'!A1","{name}")' for name in ("Home", "Results", "Out_Summary", "README")]


# --------------------------------------------------------------------------
# The status, the notice and the footer
# --------------------------------------------------------------------------
def test_the_status_formulas_find_their_values_by_key(template: openpyxl.Workbook) -> None:
    ws = template["Cover"]
    formulas = {address: str(ws[address].value) for address in ("U29", "U31", "U32", "U33", "U34", "C42")}
    assert 'MATCH("REPORTING_CCY",Control!$C:$C,0)' in formulas["U29"]
    for address, key in (("U31", "LAST_RUN"), ("U32", "TOTAL"), ("U33", "ERRORS"), ("U33", "WARNINGS"),
                         ("U34", "PARAMETERS")):
        assert f'INDEX(Out_Summary!$D:$D,MATCH("{key}",Out_Summary!$C:$C,0))' in formulas[address], key
    assert 'MATCH("ENTITY",Control!$C:$C,0)' in formulas["C42"] and 'MATCH("CLASSIFICATION",Control!$C:$C,0)' in formulas["C42"]
    assert str(ws["U30"].value).startswith("=IF(MID(Out_Summary!$E$1,10,40)=\"CURRENT\"")
    assert str(ws["C32"].value) == '="Total capital requirement"&IF(LEN($U$29)=3," ("&$U$29&")","")'
    assert str(ws["U32"].value).startswith("=IFERROR(FIXED(INDEX(Out_Summary!$D:$D,")


def test_cover_and_results_warn_of_incomplete_results_from_out_summary(template: openpyxl.Workbook,
                                                                      template_values: openpyxl.Workbook) -> None:
    # #640: the warning reads RESULT_STATUS and REJECTED_ROWS by key, so it shows after a run that
    # rejected rows and goes away when the outputs are cleared; red and bold, above the status block
    # and above the table of Results
    for sheet, address in (("Cover", "C26"), ("Results", "C4")):
        formula = str(template[sheet][address].value)
        assert formula.startswith('=IFERROR(IF(INDEX(Out_Summary!$D:$D,MATCH("RESULT_STATUS",Out_Summary!$C:$C,0))'
                                  '="INCOMPLETE","\u26a0 INCOMPLETE RESULTS - "&'), sheet
        assert 'MATCH("REJECTED_ROWS",Out_Summary!$C:$C,0))&" input rows have been rejected. Capital requirements ' \
               'may be understated. Review the Log sheet before using these results.",""),"")' in formula, sheet
        font = template[sheet][address].font
        assert font.bold and str(font.color.rgb)[-6:] == "9C0006", sheet
        assert template_values[sheet][address].value in (None, ""), sheet
    assert template["Cover"].row_dimensions[26].height == 13.5


def test_the_template_shows_no_run_the_notice_and_where_to_set_the_identity(template_values: openpyxl.Workbook) -> None:
    ws = template_values["Cover"]
    assert [ws.cell(row, 3).value for row in range(29, 35)] == STATUS_LABELS
    assert [ws.cell(row, 21).value for row in range(29, 35)] == ["EUR", "No run yet", "No run yet", "\u2013",
                                                                 "No run yet", "No run yet"]
    assert ws["C40"].value == NOTICE
    # Under the links, in view without scrolling; nothing is left at the foot of the mosaic (#670)
    assert ws["C42"].value == NO_IDENTITY
    assert ws["C84"].value is None


def test_a_run_fills_the_status(lo_default_run: openpyxl.Workbook) -> None:
    ws = lo_default_run["Cover"]
    summary = {row[2]: row[3] for row in lo_default_run["Out_Summary"].iter_rows(min_row=6, values_only=True) if row[2]}
    assert ws["U29"].value == "EUR"
    assert ws["U30"].value == "Current: the outputs match the workbook"
    assert ws["U31"].value == summary["LAST_RUN"]
    assert re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}", ws["U31"].value)
    assert re.fullmatch(r"\d{1,3}(,\d{3})*", ws["U32"].value)
    assert abs(float(ws["U32"].value.replace(",", "")) - float(str(summary["TOTAL"]))) <= 0.5
    errors, warnings = int(str(summary["ERRORS"])), int(str(summary["WARNINGS"]))
    assert ws["U33"].value == (f"{errors} error{'s' if errors != 1 else ''}, "
                               f"{warnings} warning{'s' if warnings != 1 else ''}")
    assert ws["U34"].value == summary["PARAMETERS"] == "AS DELIVERED"
    # No row of the sample is rejected: no warning (#640)
    assert summary["RESULT_STATUS"] == "COMPLETE" and ws["C26"].value in (None, "")


def test_the_notice_reads_a_workbook_name_that_every_saved_file_holds_false(template: openpyxl.Workbook) -> None:
    assert template["Cover"]["C40"].value == f'=IF(FRTB_MacrosEnabled,"","{NOTICE}")'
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
    assert result["Cover"]["C42"].value == "Example entity \u00b7 Internal"


INCOMPLETE_WARNING = ("\u26a0 INCOMPLETE RESULTS - 2 input rows have been rejected. Capital requirements may be "
                      "understated. Review the Log sheet before using these results.")


def test_a_run_that_rejects_rows_warns_on_cover_and_results_until_the_outputs_are_cleared(tmp_path: Path) -> None:
    # #640: two RRAO rows of the sample made invalid are left out of the run; the figures stay,
    # and Cover and Results show the warning until Clear outputs
    require_libreoffice()
    book = tmp_path / "rejected.xlsx"
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    wb["In_RRAO"]["D6"].value = "NOT_A_CATEGORY"
    wb["In_RRAO"]["E7"].value = -1
    wb.save(book)
    out = tmp_path / "run.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=book) == []
    result = openpyxl.load_workbook(out, data_only=True)
    summary = {row[2]: row[3] for row in result["Out_Summary"].iter_rows(min_row=6, values_only=True) if row[2]}
    assert (summary["RESULT_STATUS"], summary["REJECTED_ROWS"]) == ("INCOMPLETE", 2)
    assert float(str(summary["TOTAL"])) > 0
    assert result["Cover"]["C26"].value == INCOMPLETE_WARNING
    assert result["Results"]["C4"].value == INCOMPLETE_WARNING
    cleared = tmp_path / "cleared.xlsx"
    assert lo_runner.run(cleared, ["M_Main.RunFRTB_Silent", "M_Main.ClearOutputs"], input_book=book) == []
    result = openpyxl.load_workbook(cleared, data_only=True)
    assert result["Cover"]["C26"].value in (None, "") and result["Results"]["C4"].value in (None, "")


def test_the_template_defines_the_name_once_as_false() -> None:
    with zipfile.ZipFile(build_template.TEMPLATE) as archive:
        workbook = archive.read("xl/workbook.xml").decode("utf-8")
    assert re.findall(r'<definedName[^>]*name="FRTB_MacrosEnabled"[^>]*>([^<]*)<', workbook) == ["FALSE"]
