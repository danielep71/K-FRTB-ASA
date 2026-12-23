"""The committed workbook template and the build that starts from it."""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Protection

import build_template
import frtb_reference as ref
import lo_runner
from conftest import require_libreoffice
from test_vba_engine import FIRST_COL, FIRST_DATA_ROW, log_rows, reconcile


def shown(wb: openpyxl.Workbook) -> list[Any]:
    """The sheets a person sees: every sheet but the hidden copy of the delivered parameters (#534)."""
    return [ws for ws in wb if ws.sheet_state == "visible"]


def framed(wb: openpyxl.Workbook) -> list[Any]:
    """The sheets with the frame and the navigation bar: every shown sheet but Cover, which has a
    layout of its own (#611, tests/test_cover.py)."""
    return [ws for ws in shown(wb) if ws.title != "Cover"]


def test_template_is_current_and_macro_free():
    require_libreoffice()
    assert build_template.check() == []


def test_source_build_print_areas_match_template(tmp_path):
    """VBA source builds set print extents without the OOXML normalizer."""
    require_libreoffice()
    out = tmp_path / "source-print-areas.xlsx"
    assert lo_runner.run(out, ["M_Setup.BuildWorkbook"]) == []
    source = openpyxl.load_workbook(out)
    template = openpyxl.load_workbook(build_template.TEMPLATE)
    for ws in shown(source):
        assert str(ws.print_area) == str(template[ws.title].print_area), ws.title


def test_template_saved_presentation():
    """The XLSX must look complete before any macro can run."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    for ws in framed(wb):
        assert ws.sheet_view.showGridLines is False, ws.title
        expected_tab = "FF1F3864" if ws.title in ("README", "Home") else "FF548235" if ws.title == "Test_Expected" else "FF2E75B6" if ws.title in ("Results", "Log") or ws.title.startswith("Out_") else "FF7030A0" if ws.title.startswith("Import_") else "FFBF9000"
        assert ws.sheet_properties.tabColor is not None, ws.title
        assert ws.sheet_properties.tabColor.rgb == expected_tab, ws.title
        wide = ws.title.startswith(("In_", "Out_")) or ws.title == "Log"
        # Columns A and B, and no other, stay in view on every sheet
        # A staging sheet also keeps the block above its table in view (#526)
        expected_freeze = ("C4" if ws.title in ("README", "Home") else "C6" if wide or ws.title == "Results"
                           else "C12" if ws.title.startswith("Import_") else "C7")
        assert ws.freeze_panes == expected_freeze, ws.title
        assert ws.page_setup.orientation == "landscape", ws.title
        assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 0
        assert ws.sheet_properties.pageSetUpPr is not None
        assert ws.sheet_properties.pageSetUpPr.fitToPage
        assert "Aptos" in str(ws.oddFooter)
    for name in ("Control", "In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO"):
        ws = wb[name]
        row = 7 if name == "Control" else 6
        assert ws.row_dimensions[row].height == 20.1, name
        assert ws.cell(row, 4).border.bottom.style == "thin", name
    assert wb["README"]["D7"].border.bottom.style == "dashed"
    assert wb["README"]["C6"].border.top.style == "thin"
    assert wb["README"]["C6"].border.right.style == "dashed"
    assert wb["README"]["D12"].border.bottom.style == "thin"
    assert wb["In_Delta"]["C2"].value == "Delta sensitivities"
    assert wb["In_Delta"]["D5"].value == "Risk class"
    for name in ("Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC", "Log"):
        assert wb[name]["C5"].fill.fgColor.rgb == "FF1F3864", name  # the input navy (#206)
        assert wb[name]["C6"].value == "No results yet: press Run FRTB-ASA.", name


def test_template_type_sizes():
    """Table headers are 11 pt bold, data rows 10 pt, subtitles 30 pt high, zoom unset (#351)."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    headers = 0
    for ws in framed(wb):
        assert ws.sheet_view.zoomScale in (None, 100), ws.title
        assert ws.row_dimensions[3].height == 30, ws.title
        for row in ws.iter_rows():
            for cell in row:
                if cell.value in (None, ""):
                    continue
                is_header = (cell.fill.fill_type and cell.fill.fgColor.rgb == "FF1F3864" and cell.font.b
                             and cell.font.color is not None and cell.font.color.rgb == "FFFFFFFF")
                if is_header:
                    headers += 1
                    assert cell.font.sz == 11, (ws.title, cell.coordinate, cell.font.sz)
                elif cell.row > 5 and cell.font.sz is not None and cell.font.sz > 10:
                    # the only larger text below the banner is a section heading: 14 pt navy
                    assert cell.font.sz == 14 and cell.font.b and cell.font.color.rgb == "FF1F3864", \
                        (ws.title, cell.coordinate, cell.font.sz)
    assert headers > 100
    # the cells below a header stay at 10 pt
    assert wb["In_Delta"]["C6"].font.sz == 10
    assert wb["P_GIRR"]["D7"].font.sz == 10


def test_home_lists_every_sheet_once_and_links_to_it():
    """The start sheet is the first sheet and lists every sheet once, as a link to cell A1 (#347)."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    values = openpyxl.load_workbook(build_template.TEMPLATE, data_only=True)
    names = [ws.title for ws in shown(wb)]
    assert names[:2] == ["Cover", "Home"] and names[-1] == "README"
    ws = wb["Home"]
    listed = []
    for row in range(1, ws.max_row + 1):
        formula = ws.cell(row, 3).value
        if isinstance(formula, str) and formula.startswith("=HYPERLINK("):
            name = str(values["Home"].cell(row, 3).value)
            assert formula == f'=HYPERLINK("#\'{name}\'!A1","{name}")', (row, formula)
            listed.append(name)
    assert sorted(listed) == sorted(names) and len(listed) == len(set(listed))


# The words that name each risk class and charge the engine calculates (#598): Home must not list
# any of them under "Does not cover". A risk class added to the inputs needs its words here.
CALCULATED_SCOPE = {
    "GIRR": (r"GIRR", r"interest rate"),
    "CSR_NS": (r"CSR", r"credit spread"),
    "CSR_SEC_NCTP": (r"securiti[sz]ations?",),
    "CSR_SEC_CTP": (r"A?CTP", r"correlation trading"),
    "EQ": (r"equit(?:y|ies)",),
    "COM": (r"commodit(?:y|ies)",),
    "FX": (r"FX", r"foreign exchange"),
    "DRC": (r"DRC", r"default risk"),
    "RRAO": (r"RRAO", r"residual risk"),
}


def home_scope_rows() -> dict[str, str]:
    """The Description of each row of the table of what the workbook does, by its Topic."""
    ws = openpyxl.load_workbook(build_template.TEMPLATE)["Home"]
    rows: dict[str, str] = {}
    for row in range(FIRST_DATA_ROW, ws.max_row + 1):
        topic = str(ws.cell(row, FIRST_COL).value)
        if topic in ("Calculates", "Does not cover", "Status"):
            rows[topic] = str(ws.cell(row, FIRST_COL + 2).value)
    return rows


def test_home_describes_the_scope_the_engine_calculates():
    """Home names no calculated risk class as out of scope and says that securitizations are in (#598)."""
    contracts = json.loads((Path(__file__).resolve().parents[1] / "docs" / "contracts.json").read_text("utf-8"))
    lists = [(column.get("values") or {}).get("list") or [] for column in contracts["inputs"][0]["columns"]]
    risk_classes = next(values for values in lists if "CSR_SEC_CTP" in values)
    assert set(risk_classes) | {"DRC", "RRAO"} == set(CALCULATED_SCOPE)
    rows = home_scope_rows()
    assert set(rows) == {"Calculates", "Does not cover", "Status"}
    named = [name for name, words in CALCULATED_SCOPE.items()
             if any(re.search(rf"\b{word}\b", rows["Does not cover"], re.IGNORECASE) for word in words)]
    assert named == [], rows["Does not cover"]
    for word in (r"SBM", r"DRC", r"RRAO", r"securitizations"):
        assert re.search(rf"\b{word}\b", rows["Calculates"]), (word, rows["Calculates"])


def test_every_sheet_leaves_room_for_the_navigation_bar():
    """Column A is 18 wide, column B is a gutter 2 wide, and the brand and title bars
    start in column A (#347). The product name and the title sit in column C with the subtitle and the tables."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    for ws in framed(wb):
        assert round(ws.column_dimensions["A"].width) == 19, ws.title      # 18 plus Excel's padding
        assert round(ws.column_dimensions["B"].width) == 3, ws.title       # 2 plus Excel's padding
        assert ws["C1"].value == "K-FRTB-ASA" and ws["B1"].value is None, ws.title
        assert ws["C2"].value and ws["B2"].value is None, ws.title
        assert ws["A1"].fill.fgColor.rgb == "FF000000", ws.title
        # Row 2 is black in the bar and blue from the gutter on: the title bar starts in column B
        # A2 has no style of its own, so it takes the black of column A
        assert ws["A2"].fill.fgColor.rgb == "FF000000" or (
            not ws["A2"].has_style and ws.column_dimensions["A"].fill.fgColor.rgb == "FF000000"), ws.title
        assert ws["B2"].fill.fgColor.rgb == "FF265A99", ws.title
        assert ws["C2"].fill.fgColor.rgb == "FF265A99", ws.title
        # The product name and the title sit flush left in column C, with no indent
        for address in ("C1", "C2"):
            assert ws[address].alignment.horizontal == "left" and not ws[address].alignment.indent, (ws.title, address)


def header_pixels(text):
    """Width of a bold 11 pt header: 9.4 px for a capital, 7 for an underscore, 7.5 for the rest.
    Calibrated on the Excel pictures of 27eb55a and 9390788, where capitals such as RHO_NAME
    and SectorGroup broke mid-word although a flat 7.5 px a character said they fit."""
    return sum(9.4 if ch.isupper() else 7.0 if ch == "_" else 7.5 for ch in text)


def header_lines(text, width_px):
    """Greedy word wrap of a header, with 8 px of padding."""
    lines, current = [], ""
    for word in text.split():
        trial = f"{current} {word}" if current else word
        if not current or header_pixels(trial) <= width_px - 8:
            current = trial
        else:
            lines.append(current)
            current = word
    return [*lines, current]


def test_headers_fit_their_cells():
    """An 11 pt header wraps in at most two lines, none wider than its cell, and a second
    line leaves room for the filter arrow. The model is an estimate: its text widths are calibrated
    on the Excel pictures of 27eb55a and 9390788, where it flags exactly the headers that came out
    cut (#351), and its column widths on those of 425b49a, where it flags exactly the one header
    that touched its filter arrow (#346)."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    problems = []
    for ws in wb:
        widths = {}
        for dimension in ws.column_dimensions.values():
            if dimension.width and dimension.min is not None and dimension.max is not None:
                for column in range(dimension.min, dimension.max + 1):
                    widths[column] = dimension.width
        filtered = bool(ws.auto_filter.ref)
        for row in ws.iter_rows():
            for cell in row:
                header = (cell.fill.fill_type and cell.fill.fgColor.rgb == "FF1F3864" and cell.font.b
                          and cell.font.sz == 11 and cell.value not in (None, ""))
                if not header:
                    continue
                # Since #402 the Normal style is Aptos 11, whose widest digit is 8 px: a stored width w
                # spans about 8w pixels, as the column borders measure in the Excel pictures of 425b49a
                pixels = widths.get(cell.column or 0, 8.43) * 8
                lines = header_lines(str(cell.value), pixels)
                if len(lines) > 2 or any(header_pixels(line) > pixels - 8 for line in lines):
                    problems.append((ws.title, cell.coordinate, cell.value, lines))
                elif filtered and len(lines) == 2 and header_pixels(lines[1]) > pixels - 36:
                    problems.append((ws.title, cell.coordinate, cell.value, "second line under the filter arrow"))
                elif filtered and len(lines) == 1 and header_pixels(lines[0]) > pixels - 36:
                    # A 30 pt row (#346) leaves a centered line in reach of the arrow, so it clears the arrow sideways
                    problems.append((ws.title, cell.coordinate, cell.value, "one line under the filter arrow"))
    assert problems == []


def wrapped_lines(text: str, per_line: int) -> int:
    """M_Setup.WrappedLines: words, broken after a hyphen too."""
    lines, used, after_hyphen = 1, 0, False
    for word in text.replace("-", "- ").split(" "):
        if not word:
            continue
        gap = 1 if used and not after_hyphen else 0
        if used and used + gap + len(word) > per_line:
            lines, used, gap = lines + 1, 0, 0
        used += gap + len(word)
        while used > per_line:
            lines, used = lines + 1, used - per_line
        after_hyphen = word.endswith("-")
    return lines


def test_template_formats_and_wrapped_rows():
    # Excel ends #,##0.#### with the separator on a whole number (#206)
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    expected = {
        "In_Delta": {"H": "0.0##", "I": "#,##0.00"},
        "In_Vega": {"H": "0.0##", "I": "0.0##", "J": "#,##0.00"},
        "In_Curvature": {"H": "#,##0.00", "I": "#,##0.00"},
        "In_DRC": {"H": "#,##0.00", "I": "#,##0.00", "J": "0.0##", "K": "0.0##"},
        "In_DRC_SEC": {"I": "0.0##", "K": "#,##0.00", "L": "0.0##"},
        "In_RRAO": {"E": "#,##0.00"},
    }
    for name, columns in expected.items():
        ws = wb[name]
        for row in (6, 200):
            for column, number_format in columns.items():
                assert ws[f"{column}{row}"].number_format == number_format, (name, column, row)
            assert all("#.####" not in c.number_format and ",##0.####" not in c.number_format for c in ws[row]), name
    # A wrapped description gets one line of height per line it needs
    for name, tag_row in (("P_CSR", 7), ("P_EQ", 7)):
        ws = wb[name]
        per_line = int(round(ws.column_dimensions["D"].width) * 1.2)
        for row in range(tag_row, tag_row + 18):
            text = ws.cell(row, 4).value
            if isinstance(text, str) and ws.cell(row, 4).alignment.wrap_text:
                lines = wrapped_lines(text, per_line)
                height = ws.row_dimensions[row].height or 20.1
                assert height >= 13.5 * lines, (name, row, lines, height)
    for name in ("P_GIRR", "P_FX"):
        ws = wb[name]
        divisor = [c for row in ws.iter_rows(min_col=FIRST_COL, max_col=FIRST_COL) for c in row
                   if c.value == "SPECIFIED_DIVISOR"][0]
        assert ws.cell(divisor.row, FIRST_COL + 1).number_format == "0.0000", name


def test_presentation_normalization_preserves_content_and_is_idempotent(tmp_path):
    import shutil

    import template_presentation

    path = tmp_path / "template.xlsx"
    shutil.copyfile(build_template.TEMPLATE, path)
    before = build_template.signature(path)
    template_presentation.normalize(path)
    after = build_template.signature(path)
    assert build_template.signature_differences(before, after) == []
    template_presentation.normalize(path)
    assert build_template.signature_differences(after, build_template.signature(path)) == []


def _repack(source, target, part, old, new):
    """Copy a package, replacing one occurrence of old by new in one part."""
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part and old:
                text = data.decode("utf-8")
                assert old in text, (part, old)
                data = text.replace(old, new, 1).encode("utf-8")
            zout.writestr(item, data)


def test_signature_detects_layout_changes(tmp_path):
    """A width-, height-, tab-, fill- or format-only change must make the template stale."""
    template = build_template.TEMPLATE
    base = build_template.signature(template)
    control = build_template.sheet_parts(template)["Control"]
    control_xml = zipfile.ZipFile(template).read(control).decode("utf-8")
    tab_match = re.search(r"<tabColor[^>]*/>", control_xml)
    assert tab_match is not None
    tab_color = tab_match.group(0)

    unchanged = tmp_path / "unchanged.xlsx"
    _repack(template, unchanged, control, "", "")
    assert build_template.signature_differences(base, build_template.signature(unchanged)) == []

    cases = {
        "width": (control, 'width="34.75"', 'width="60"'),
        "height": (control, 'ht="26.1"', 'ht="40"'),
        "tab": (control, tab_color, '<tabColor rgb="FF00FF00"/>'),
        "gridlines": (control, 'showGridLines="0"', 'showGridLines="1"'),
        "freeze": (control, 'topLeftCell="C7"', 'topLeftCell="C8"'),
        "print": (control, 'orientation="landscape"', 'orientation="portrait"'),
        "fill": ("xl/styles.xml", "FF265A99", "FF265A98"),
        "number_format": ("xl/styles.xml", 'formatCode="0.0##%"', 'formatCode="0.00%"'),
    }
    for name, (part, old, new) in cases.items():
        path = tmp_path / f"{name}.xlsx"
        _repack(template, path, part, old, new)
        assert build_template.signature_differences(base, build_template.signature(path)), name


def test_build_from_template_runs_and_reconciles(tmp_path):
    require_libreoffice()
    out = tmp_path / "from-template.xlsx"
    errors = lo_runner.run(
        out,
        ["M_Setup.FinishWorkbook", "M_Main.RunFRTB_Silent", "TEST_Regression.Test_RunRegression_Silent"],
        input_book=build_template.TEMPLATE,
    )
    assert errors == []
    wb = openpyxl.load_workbook(out, data_only=True)
    assert str(wb["Test_Expected"].cell(3, FIRST_COL).value).startswith("Result: PASS")
    assert log_rows(wb, "ERROR") == []
    assert reconcile(wb) == []


def test_template_protects_sheets_and_structure_without_a_password():
    """Every sheet and the workbook structure are protected without a password; the cells in
    the input fill are the unlocked ones, and the input sheets allow inserted rows, sorting
    and the autofilter (#349)."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    security = wb.security
    assert security is not None and security.lockStructure
    assert not security.workbookPassword and not security.workbookHashValue
    problems = []
    for ws in wb:
        protection = ws.protection
        assert protection.sheet, ws.title
        assert not protection.password and not protection.hashValue, ws.title
        is_input = ws.title.startswith(("In_", "Import_"))
        actions = (protection.insertRows, protection.sort, protection.autoFilter)
        assert actions == ((False,) * 3 if is_input else (True,) * 3), (ws.title, actions)
        assert (protection.formatCells, protection.deleteRows, protection.selectLockedCells) == (True, True, False), ws.title
        for row in ws.iter_rows():
            for cell in row:
                filled = bool(cell.fill.fill_type and cell.fill.fgColor.rgb == "FFFFF2CC")
                if cell.protection.locked == filled:
                    problems.append((ws.title, cell.coordinate, "locked" if filled else "unlocked"))
    assert problems == []
    # The cells to edit are where the guide says they are
    unlocked = {ws.title: sum(not c.protection.locked for r in ws.iter_rows() for c in r) for ws in wb}
    # Control: the eight settings (#669) and the entity and classification of the cover (#611)
    assert unlocked["Control"] == 10 and unlocked["In_Delta"] > 0
    assert all(unlocked[name] == 0 for name in ("Cover", "Home", "Results", "Log", "Test_Expected", "README")
               + tuple(n for n in unlocked if n.startswith("Out_")))


def test_template_input_sheets_are_unlocked_below_the_input_fill():
    """A portfolio longer than the pre-formatted rows can be typed or pasted (#517): the table columns
    of every input sheet are unlocked down to the last row, and the frame and the header stay locked."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    for name in ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO"):
        ws = wb[name]
        header = [c for c in ws[FIRST_DATA_ROW - 1] if (c.column or 0) >= FIRST_COL and c.value not in (None, "")]
        assert header and all(c.protection.locked for c in header), name
        # openpyxl keys a run of identical columns by its first letter, with min and max
        runs = [(d.min, d.max, d) for d in ws.column_dimensions.values() if d.min is not None and d.max is not None]
        for cell in header:
            letter = cell.column_letter
            covering = [d for low, high, d in runs if low <= cell.column <= high]
            # A cell below the last row written takes the style of its column
            assert len(covering) == 1 and not covering[0].protection.locked, (name, letter)
            assert all(ws.cell(r, cell.column).protection.locked for r in range(1, FIRST_DATA_ROW)), (name, letter)


def test_template_staging_records_are_unlocked_line_included():
    """A whole staged record can be sorted on a protected sheet (#541): every column of the table of a
    staging sheet, `CSV line` included, is unlocked down to the last row, and the frame, the block and
    the header above the first staged row stay locked."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    staging = [ws for ws in wb if ws.title.startswith("Import_")]
    assert len(staging) == 6
    header_row = 11
    for ws in staging:
        header = [c for c in ws[header_row] if (c.column or 0) >= FIRST_COL and c.value not in (None, "")]
        assert header and header[0].value == "CSV line", ws.title
        runs = [(d.min, d.max, d) for d in ws.column_dimensions.values() if d.min is not None and d.max is not None]
        for cell in header:
            covering = [d for low, high, d in runs if low <= cell.column <= high]
            assert len(covering) == 1 and not covering[0].protection.locked, (ws.title, cell.column_letter)
            assert all(ws.cell(r, cell.column).protection.locked for r in range(1, header_row + 1)), (ws.title, cell.column_letter)


def test_a_workbook_with_every_cell_locked_gets_its_input_cells_unlocked(tmp_path):
    """A workbook made before the protection, or updated by the sync, has every cell locked and
    no protection; the first command unlocks the cells in the input fill and protects it (#349)."""
    require_libreoffice()
    old = openpyxl.load_workbook(build_template.TEMPLATE)
    # A workbook made before the protection has no delivered parameters either (#534)
    old.remove(old["Delivered"])
    for ws in old:
        ws.protection.sheet = False
        for row in ws.iter_rows():
            for cell in row:
                cell.protection = Protection(locked=True)
    old.security = None
    source = tmp_path / "old.xlsx"
    old.save(source)
    out = tmp_path / "migrated.xlsx"
    assert lo_runner.run(out, ["M_Main.ClearOutputs"], input_book=source) == []
    migrated = openpyxl.load_workbook(out)
    wrong = []
    for ws in migrated:
        assert ws.protection.sheet, ws.title
        for row in ws.iter_rows():
            for cell in row:
                filled = bool(cell.fill.fill_type and cell.fill.fgColor.rgb == "FFFFF2CC")
                if cell.protection.locked == filled:
                    wrong.append((ws.title, cell.coordinate))
    assert wrong == []


def test_every_sheet_has_a_black_navigation_column():
    """Column A holds the navigation bar on a black column (#347)."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    for ws in framed(wb):
        fill = ws.column_dimensions["A"].fill
        assert fill.fill_type == "solid" and fill.fgColor.rgb == "FF000000", ws.title


def test_a_sheet_the_build_made_is_never_taken_for_a_blank_default_sheet():
    """RemoveDefaultSheets deletes an unmanaged sheet whose A1, A2, B1 and first table column of row 1 are blank.
    The product name sits in column C, so a copy of a built sheet must not satisfy that test."""
    text = (Path(__file__).resolve().parents[1] / "src" / "modules" / "M_Setup.bas").read_text(encoding="cp1252")
    body = text.split("Private Sub RemoveDefaultSheets", 1)[1].split("End Sub", 1)[0]
    assert "IsBlank(CurrentSheet.Cells(1, LAYOUT_FIRST_COL).Value)" in body
    assert "IsBlank(CurrentSheet.Cells(1, 2).Value)" in body


def test_the_normal_style_is_aptos_11_and_the_text_sheets_start_at_46_points():
    """The Normal style, which empty cells and new sheets take, is Aptos 11 pt with a 15 pt default row; the
    first row of text of Home and README is 46 pt; row 4 stays the thin spacer on every sheet."""
    with zipfile.ZipFile(build_template.TEMPLATE) as archive:
        styles = archive.read("xl/styles.xml").decode("utf-8")
        match = re.search(r"<fonts[^>]*>\s*<font>(.*?)</font>", styles, re.S)
        assert match is not None
        first_font = match.group(1)
        assert 'val="Aptos"' in first_font and '<sz val="11"' in first_font
        for part in archive.namelist():
            if part.startswith("xl/worksheets/sheet"):
                assert 'defaultRowHeight="15"' in archive.read(part).decode("utf-8"), part
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    assert wb["Home"].row_dimensions[6].height == 46 and wb["README"].row_dimensions[6].height == 46
    # Results raises row 4 for the warning of incomplete results (#640)
    assert all(round(ws.row_dimensions[4].height, 2) == (15 if ws.title == "Results" else 9.95) for ws in framed(wb))


def test_table_headers_are_30_points_high_like_the_reference_template():
    """Every navy 11 pt header row is 30 pt high, room for two lines, as in the reference
    template (#346); the first table of Home keeps the 46 pt of its lead row."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    heights = {}
    for ws in wb:
        for row in ws.iter_rows():
            for cell in row:
                if (cell.fill.fill_type and cell.fill.fgColor.rgb == "FF1F3864" and cell.font.b
                        and cell.font.sz == 11 and cell.value not in (None, "")):
                    heights[(ws.title, cell.row)] = ws.row_dimensions[cell.row].height
    assert heights and {key: value for key, value in heights.items() if value != 30} == {("Home", 6): 46}


INPUT_SHEETS = ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO")


def test_every_input_header_explains_its_field_in_a_note():
    """Each column header of an input sheet carries a note, as in the reference template (#346); the
    Status label of a staging sheet explains the statuses (#529); no other sheet has one."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    for ws in wb:
        notes = {cell.coordinate: cell.comment.text for row in ws.iter_rows() for cell in row if cell.comment}
        if ws.title.startswith("Import_"):
            assert list(notes) == ["C8"] and ws["C8"].value == "Status", ws.title
            assert all(status in notes["C8"] for status in
                       ("EMPTY", "LOADED", "EDITED", "VALID", "INVALID", "OUT OF DATE", "COMMITTED")), ws.title
            continue
        if ws.title not in INPUT_SHEETS:
            assert notes == {}, ws.title
            continue
        headers = [cell for cell in ws[5] if cell.value not in (None, "") and cell.column >= 3]
        assert sorted(notes) == sorted(cell.coordinate for cell in headers), ws.title
        assert all(len(text) > 20 for text in notes.values()), ws.title


def test_every_note_has_its_box_in_the_vml_drawing():
    """LibreOffice saves notes with an empty VML drawing; the template gets one hidden box per note,
    at the note's row and column, so that Excel draws it (#346)."""
    with zipfile.ZipFile(build_template.TEMPLATE) as archive:
        names = archive.namelist()
        for comments in (name for name in names if re.fullmatch(r"xl/comments\d+\.xml", name)):
            refs = re.findall(r'<comment ref="([A-Z]+)(\d+)"', archive.read(comments).decode("utf-8"))
            sheet = next(name for name in names if name.startswith("xl/worksheets/_rels/")
                         and comments.split("/")[-1] in archive.read(name).decode("utf-8"))
            vml = re.search(r'Target="\.\./drawings/(vmlDrawing\d+\.vml)"', archive.read(sheet).decode("utf-8"))
            assert vml is not None, sheet
            drawing = archive.read("xl/drawings/" + vml.group(1)).decode("utf-8")
            boxes = re.findall(r"<x:Row>(\d+)</x:Row><x:Column>(\d+)</x:Column>", drawing)
            expected = [(str(int(row) - 1), str(openpyxl.utils.column_index_from_string(col) - 1)) for col, row in refs]
            assert sorted(boxes) == sorted(expected) and drawing.count('ObjectType="Note"') == len(refs), sheet


def test_the_tenor_notes_list_the_vertices_the_run_accepts():
    """The notes say what the run accepts: the tenor note of In_Delta lists the GIRR and CSR
    vertices of P_General, and the vega maturity note its vega maturities."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    general = {row[2].value: row[3].value for row in wb["P_General"].iter_rows(min_row=7) if row[2].value}
    tenor_note = wb["In_Delta"]["H5"].comment.text
    for key in ("GIRR_TENORS", "CSR_TENORS"):
        assert ", ".join(str(general[key]).split(",")) in tenor_note, key
    assert ", ".join(str(general["VEGA_MATURITIES"]).split(",")[:-1]) in wb["In_Vega"]["H5"].comment.text


def test_the_template_keeps_the_delivered_parameters_on_a_hidden_protected_sheet():
    """The build copies [SETTINGS] and every parameter table, as delivered, to the sheet Delivered: hidden,
    protected, after README, and equal to the tables of the template (#534)."""
    wb = openpyxl.load_workbook(build_template.TEMPLATE)
    ws = wb["Delivered"]
    assert wb.sheetnames[-1] == "Delivered" and ws.sheet_state == "hidden" and ws.protection.sheet
    tags = [str(c.value)[1:-1] for c in ws["C"] if isinstance(c.value, str) and c.value.startswith("[")]
    assert tags == [tag for _, tag, _, _ in ref.PARAMETER_TABLES]
    copies = ref._tables(ws)
    for sheet, tag, _, _ in ref.PARAMETER_TABLES:
        header, rows = ref._tables(wb[sheet])[tag]
        assert copies[tag][0] == [str(caption).strip() for caption in header], tag
        assert len(copies[tag][1]) == len(rows), tag
    assert ref.parameter_findings(wb) == ("AS DELIVERED", [])
