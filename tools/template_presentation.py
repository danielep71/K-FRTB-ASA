"""Preserve workbook presentation lost by headless VBA compatibility.

The VBA builder owns cell content and the visual design. This OOXML step
restores view/print properties and README guide borders that the headless
host does not reliably expose through Excel's compatibility APIs, and the
protection settings that host does not write: the actions the input sheets
allow and the locked workbook structure (#349).
"""

from __future__ import annotations

import re
import tempfile
import zipfile
from copy import deepcopy
from pathlib import Path
from xml.etree import ElementTree as ET

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ET.register_namespace("", NS)
ET.register_namespace("r", REL)


def _tag(name: str) -> str:
    return f"{{{NS}}}{name}"


def _child(parent: ET.Element, name: str, **attributes: object) -> ET.Element:
    element = parent.find(_tag(name))
    if element is None:
        element = ET.SubElement(parent, _tag(name))
    element.attrib.update({key: str(value) for key, value in attributes.items()})
    return element


def _group(match: re.Match[str] | None) -> str:
    """Return the matched text; cell addresses always contain letters and digits."""
    assert match is not None
    return match.group()


def _palette() -> dict[str, str]:
    """Use the VBA palette, converting Excel's BGR Long to OOXML ARGB."""
    source = (Path(__file__).resolve().parents[1] / "src/modules/CORE_Config.bas").read_text()
    colors = {}
    for name, value in re.findall(r"Public Const (TAB_\w+)\s+As Long\s+=\s+(\d+)", source):
        number = int(value)
        colors[name] = f"FF{number & 255:02X}{(number >> 8) & 255:02X}{(number >> 16) & 255:02X}"
    return colors


def _guide_borders(root: ET.Element, styles: ET.Element) -> None:
    """Restore WriteGuideRows' dashed interiors and solid block outlines.

    LibreOffice applies the block's outer edge style to its interior too.
    Guide blocks are consecutive README rows containing both label and text.
    Clone/deduplicate styles so no other cell or worksheet is affected.
    """
    borders = styles.find(_tag("borders"))
    formats = styles.find(_tag("cellXfs"))
    assert borders is not None and formats is not None  # required parts of styles.xml
    cells = {c.attrib["r"]: c for c in root.findall(f"{_tag('sheetData')}/{_tag('row')}/{_tag('c')}")}
    def populated(address: str) -> bool:
        cell = cells.get(address)
        return cell is not None and any(cell.find(_tag(t)) is not None for t in ("v", "is"))
    rows = {int(address[1:]) for address in cells if address.startswith("C") and address[1:].isdigit() and int(address[1:]) > 3 and populated(address) and populated("D" + address[1:])}
    def intern(collection: ET.Element, element: ET.Element) -> int:
        serialized = ET.tostring(element)
        for index, existing in enumerate(collection):
            if ET.tostring(existing) == serialized:
                return index
        collection.append(element)
        collection.set("count", str(len(collection)))
        return len(collection) - 1
    for row in sorted(rows):
        for column in ("C", "D"):
            cell = cells[f"{column}{row}"]
            fmt = deepcopy(formats[int(cell.get("s", "0"))])
            border = deepcopy(borders[int(fmt.get("borderId", "0"))])
            for side, interior in (("left", column == "D"), ("right", column == "C"), ("top", row - 1 in rows), ("bottom", row + 1 in rows)):
                _child(border, side, style="dashed" if interior else "thin")
            fmt.set("borderId", str(intern(borders, border)))
            fmt.set("applyBorder", "1")
            cell.set("s", str(intern(formats, fmt)))


def _staging_layout() -> tuple[str, int]:
    """The start of the name of a staging sheet and the rows it freezes: every row above its first staged row."""
    source = (Path(__file__).resolve().parents[1] / "src/modules/CORE_Config.bas").read_text()
    prefix = re.search(r'Public Const STAGING_PREFIX\s+As String = "([^"]+)"', source)
    first = re.search(r"Public Const STAGING_FIRST_DATA_ROW\s+As Long = (\d+)", source)
    assert prefix is not None and first is not None
    return prefix.group(1), int(first.group(1)) - 1


def _allow_input_actions(sheet: ET.Element, name: str) -> None:
    """The input and staging sheets accept inserted rows, sorting and the autofilter on their unlocked cells (#349,
    #526)."""
    protection = sheet.find(_tag("sheetProtection"))
    if protection is not None and (name.startswith("In_") or name.startswith(_staging_layout()[0])):
        for action in ("insertRows", "sort", "autoFilter"):
            protection.set(action, "0")


def _lock_structure(book: ET.Element) -> None:
    """The sheet names and their order stay as they are, with no password (#349)."""
    lock = book.find(_tag("workbookProtection"))
    if lock is None:
        lock = ET.Element(_tag("workbookProtection"))
        views = book.find(_tag("bookViews"))
        book.insert(list(book).index(views) if views is not None else 0, lock)
    lock.attrib.clear()
    lock.set("lockStructure", "1")


def _normal_font(styles: ET.Element) -> None:
    """The Normal style is Aptos 11 pt, as the workbook's other text; the headless build leaves it Arial 10 pt."""
    fonts = styles.find(_tag("fonts"))
    assert fonts is not None  # required part of styles.xml
    normal = fonts[0]
    for child in list(normal):
        normal.remove(child)
    ET.SubElement(normal, _tag("sz"), val="11")
    ET.SubElement(normal, _tag("name"), val="Aptos")
    ET.SubElement(normal, _tag("family"), val="2")


NOTE_WIDTH_PT = 300.0
NOTE_LINE_PT = 12.75
NOTE_LINE_CHARS = 52


def _note_shapes(parts: dict[str, bytes], target: str, map_id: int) -> None:
    """Write the VML shape of each note of a sheet (#346).

    LibreOffice saves the notes of a sheet with an empty VML drawing, which holds the box of
    each note; Excel draws a note from that box. Each note gets a hidden box 300 pt wide, as
    high as its text, anchored to the right of its cell, as Excel writes it."""
    rels_path = target.replace("worksheets/", "worksheets/_rels/") + ".rels"
    if rels_path not in parts:
        return
    rels = ET.fromstring(parts[rels_path])
    comments_target = vml_target = None
    for rel in rels:
        kind = rel.attrib["Type"].rsplit("/", 1)[-1]
        path = "xl/" + rel.attrib["Target"].replace("../", "")
        if kind == "comments":
            comments_target = path
        elif kind == "vmlDrawing":
            vml_target = path
    if comments_target is None or vml_target is None:
        return
    sheet = ET.fromstring(parts[target])
    widths: dict[int, float] = {}
    for col in sheet.findall(f"{_tag('cols')}/{_tag('col')}"):
        for number in range(int(col.attrib["min"]), int(col.attrib["max"]) + 1):
            widths[number] = float(col.attrib.get("width", "8.43"))
    comments = ET.fromstring(parts[comments_target])
    shapes = []
    for index, comment in enumerate(comments.iter(_tag("comment")), start=1):
        reference = comment.attrib["ref"]
        column = 0
        for letter in _group(re.match(r"[A-Z]+", reference)):
            column = column * 26 + ord(letter) - 64
        row = int(_group(re.search(r"\d+", reference)))
        text = "".join(node.text or "" for node in comment.iter(_tag("t")))
        height = NOTE_LINE_PT * (len(text) // NOTE_LINE_CHARS + 2)
        # The box starts on the next column and spans the columns its width covers
        right, covered = column + 1, 0.0
        while covered < NOTE_WIDTH_PT:
            covered += (widths.get(right, 8.43) * 7 + 5) * 0.75
            right += 1
        bottom = row - 1 + int(height // 20) + 1
        shapes.append(
            f'<v:shape id="_x0000_s{map_id * 1024 + index}" type="#_x0000_t202" '
            f'style="position:absolute;margin-left:0;margin-top:0;width:{NOTE_WIDTH_PT:g}pt;height:{height:g}pt;'
            f'z-index:{index};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">'
            '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/>'
            '<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto">'
            '<div style="text-align:left"></div></v:textbox>'
            '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>'
            f"<x:Anchor>{column}, 15, {row - 1}, 10, {right - 1}, 15, {bottom}, 4</x:Anchor>"
            f"<x:AutoFill>False</x:AutoFill><x:Row>{row - 1}</x:Row><x:Column>{column - 1}</x:Column>"
            "</x:ClientData></v:shape>")
    parts[vml_target] = (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel">'
        f'<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{map_id}"/></o:shapelayout>'
        '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
        '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
        + "".join(shapes) + "</xml>").encode("utf-8")


def _prepare_sheet(root: ET.Element, name: str, styles: ET.Element) -> None:
    """The borders of the guide, the actions of the input sheets and the default row height of a sheet."""
    if name == "README":
        _guide_borders(root, styles)
    _allow_input_actions(root, name)
    # The default row height follows the Normal style: Aptos 11 pt is 15 pt high, Arial 10 pt 12.8
    for default in root.findall(_tag("sheetFormatPr")):
        default.set("defaultRowHeight", "15")


def _workbook_names(book: ET.Element) -> ET.Element:
    """The defined names of the workbook, without print areas and titles, which normalize writes again."""
    names = _child(book, "definedNames")
    for defined in list(names):
        if defined.get("name") in ("_xlnm.Print_Area", "_xlnm.Print_Titles"):
            names.remove(defined)
        elif defined.get("name") == "FRTB_MacrosEnabled":
            # LibreOffice writes the FALSE of the build as 0; the cover reads either (#611)
            defined.text = "FALSE"
    return names


def _page_setup(root: ET.Element, cover: bool) -> None:
    """A4 landscape one page wide with a page-number footer; the cover on one centered page without a footer."""
    margins = _child(root, "pageMargins", left="0.25", right="0.25", top="0.5", bottom="0.5", header="0.2", footer="0.2")
    setup = _child(root, "pageSetup", paperSize="9", orientation="landscape", fitToWidth="1", fitToHeight="1" if cover else "0")
    setup.attrib.pop("scale", None)
    footer = _child(root, "headerFooter")
    footer.clear()
    if cover:
        # printOptions comes right before pageMargins in the order of the worksheet part
        options = root.find(_tag("printOptions"))
        if options is None:
            options = ET.Element(_tag("printOptions"))
            root.insert(list(root).index(margins), options)
        options.set("horizontalCentered", "1")
        options.set("verticalCentered", "1")
        root.remove(footer)
    else:
        ET.SubElement(footer, _tag("oddFooter")).text = '&C&"Aptos,Regular"&9Page &P of &N'


def _print_names(names: ET.Element, root: ET.Element, name: str, index: int, *, cover: bool, output: bool, frozen_rows: int) -> None:
    """The print titles and the print area of a sheet."""
    # Bound printing to populated or intentionally styled cells, excluding
    # default column styles that may extend to the worksheet's last column.
    coordinates = [c.attrib["r"] for c in root.findall(f"{_tag('sheetData')}/{_tag('row')}/{_tag('c')}")]
    def column_number(address: str) -> int:
        value = 0
        for letter in _group(re.match(r"[A-Z]+", address)):
            value = value * 26 + ord(letter) - 64
        return value
    last_col = _group(re.match(r"[A-Z]+", max(coordinates, key=column_number)))
    last_row = max(int(_group(re.search(r"\d+", address))) for address in coordinates)
    quoted = "'" + name.replace("'", "''") + "'"
    if cover:
        ET.SubElement(names, _tag("definedName"), name="_xlnm.Print_Area", localSheetId=str(index)).text = f"{quoted}!$A$1:${last_col}${last_row}"
        return
    ET.SubElement(names, _tag("definedName"), name="_xlnm.Print_Titles", localSheetId=str(index)).text = f"{quoted}!$1:${frozen_rows}"
    # Outputs grow at run time, so do not freeze their print extent here.
    if not output:
        ET.SubElement(names, _tag("definedName"), name="_xlnm.Print_Area", localSheetId=str(index)).text = f"{quoted}!$B$1:${last_col}${last_row}"


def normalize(path: Path) -> None:
    """Restore presentation only; never change cell values or formulas."""
    palette = _palette()
    with zipfile.ZipFile(path) as archive:
        parts = {item.filename: archive.read(item.filename) for item in archive.infolist()}
    book = ET.fromstring(parts["xl/workbook.xml"])
    styles = ET.fromstring(parts["xl/styles.xml"])
    _normal_font(styles)
    relations = {r.attrib["Id"]: r.attrib["Target"] for r in ET.fromstring(parts["xl/_rels/workbook.xml.rels"])}
    names = _workbook_names(book)
    sheets = book.find(_tag("sheets"))
    assert sheets is not None  # required part of workbook.xml
    for index, sheet in enumerate(sheets):
        name = sheet.attrib["name"]
        target = relations[sheet.attrib[f"{{{REL}}}id"]]
        target = "xl/" + target.lstrip("/").removeprefix("xl/")
        root = ET.fromstring(parts[target])
        _prepare_sheet(root, name, styles)
        if sheet.attrib.get("state") in ("hidden", "veryHidden"):
            # A hidden sheet, such as the delivered parameters (#534), is data: no tab, view or print setup
            parts[target] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            continue
        props = root.find(_tag("sheetPr"))
        if props is None:
            props = ET.Element(_tag("sheetPr"))
            root.insert(0, props)
        staging_prefix, staging_frozen = _staging_layout()
        # The cover (#611) is one screen and one printed page: no panes, headings, titles or footer
        cover = name == "Cover"
        role = "TAB_REFERENCE" if name in ("README", "Home", "Cover") else "TAB_TEST" if name == "Test_Expected" else "TAB_OUTPUT" if name in ("Results", "Log") or name.startswith("Out_") else "TAB_STAGING" if name.startswith(staging_prefix) else "TAB_INPUT"
        color = props.find(_tag("tabColor"))
        if color is None:
            color = ET.Element(_tag("tabColor"))
            props.insert(0, color)
        color.attrib.clear()
        color.set("rgb", palette[role])
        _child(props, "pageSetUpPr", fitToPage="1")

        frozen_rows = 3 if name in ("README", "Home") else 6 if name in ("Control", "Test_Expected") or name.startswith("P_") else staging_frozen if name.startswith(staging_prefix) else 5
        # Every sheet freezes the navigation bar and its gutter (columns A and
        # B), and nothing else, so the bar stays in view when the sheet scrolls
        # sideways.
        frozen_cols = 2
        for view in root.findall(f"{_tag('sheetViews')}/{_tag('sheetView')}"):
            view.set("showGridLines", "0")
            view.set("topLeftCell", "A1")
            for old in list(view):
                if old.tag in (_tag("pane"), _tag("selection")):
                    view.remove(old)
            if cover:
                view.set("showRowColHeaders", "0")
                ET.SubElement(view, _tag("selection"), activeCell="A1", sqref="A1")
                continue
            pane = ET.Element(_tag("pane"), ySplit=str(frozen_rows), topLeftCell=f"C{frozen_rows + 1}", activePane="bottomRight", state="frozen")
            pane.set("xSplit", str(frozen_cols))
            view.insert(0, pane)
            ET.SubElement(view, _tag("selection"), pane=pane.attrib["activePane"], activeCell=pane.attrib["topLeftCell"], sqref=pane.attrib["topLeftCell"])

        _page_setup(root, cover)
        _print_names(names, root, name, index, cover=cover, output=role == "TAB_OUTPUT", frozen_rows=frozen_rows)
        parts[target] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        _note_shapes(parts, target, index + 1)
    _lock_structure(book)
    # definedNames precedes calcPr/external-link metadata in workbook order.
    book.remove(names)
    sheets_index = list(book).index(sheets)
    book.insert(sheets_index + 1, names)
    parts["xl/workbook.xml"] = ET.tostring(book, encoding="utf-8", xml_declaration=True)
    parts["xl/styles.xml"] = ET.tostring(styles, encoding="utf-8", xml_declaration=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as temp:
        replacement = Path(temp.name)
    try:
        with zipfile.ZipFile(replacement, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, content in parts.items():
                archive.writestr(name, content)
        replacement.replace(path)
    finally:
        replacement.unlink(missing_ok=True)
