"""Put the FRTB-ASA ribbon tab into the workbook template, or check that it is there (#346).

The macro-free template src/workbook/FRTB_Template.xlsx carries the custom UI part
src/ribbon/customUI14.xml as customUI/customUI14.xml, with one package relationship of the
extensibility type, and the icon of each control as customUI/images/NAME.png with a
relationship of the image type in customUI/_rels/customUI14.xml.rels, whose Id is the NAME
that the part gives as image="NAME". These are the parts tools/Add-RibbonTab.ps1 writes into a
built workbook. Excel keeps them when the build opens the template and saves it as .xlsm, so
every workbook built from the template has the tab, as the reference template does.

``apply`` rewrites the package with the parts; ``problems`` lists what differs from the
sources: a missing or different part, icon or relationship, a missing content type, or
another custom UI part.
"""

from __future__ import annotations

import re
import tempfile
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
SOURCE = REPO_ROOT / "src" / "ribbon" / "customUI14.xml"
ICONS = REPO_ROOT / "src" / "ribbon" / "icons"
PART = "customUI/customUI14.xml"
PART_RELS = "customUI/_rels/customUI14.xml.rels"
PACKAGE_RELS = "_rels/.rels"
TYPES = "[Content_Types].xml"
EXTENSIBILITY = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
IMAGE_NAME = re.compile(r'\bimage="([A-Za-z0-9_-]+)"')


def icon_names() -> list[str]:
    """The icons the part names, in the order of their first use."""
    names: list[str] = []
    for name in IMAGE_NAME.findall(SOURCE.read_text(encoding="utf-8")):
        if name not in names:
            names.append(name)
    return names


def _part_rels() -> bytes:
    rels = "".join(f'<Relationship Id="{n}" Type="{IMAGE}" Target="images/{n}.png"/>' for n in icon_names())
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{RELS_NS}">{rels}'
            "</Relationships>").encode("utf-8")


def _with_package_relationship(text: bytes) -> bytes:
    """The package relationships with one to the part. Text, not ElementTree: registering a default
    namespace in ElementTree would change how every later caller in the process writes XML."""
    rels = text.decode("utf-8")
    if EXTENSIBILITY not in rels:
        added = f'<Relationship Id="rIdFrtbRibbon" Type="{EXTENSIBILITY}" Target="{PART}"/>'
        rels = rels.replace("</Relationships>", added + "</Relationships>", 1)
    return rels.encode("utf-8")


def _with_defaults(text: bytes) -> bytes:
    """The content types with a default for png and for xml, right after the opening tag."""
    types = text.decode("utf-8")
    opening = re.search(r"<Types\b[^>]*>", types)
    assert opening is not None, "[Content_Types].xml has no Types element"
    added = "".join(f'<Default Extension="{extension}" ContentType="{content_type}"/>'
                    for extension, content_type in (("png", "image/png"), ("xml", "application/xml"))
                    if f'Extension="{extension}"' not in types)
    return (types[:opening.end()] + added + types[opening.end():]).encode("utf-8")


def apply(path: Path) -> None:
    """Write the part, the icons and their relationships into the package at path."""
    with zipfile.ZipFile(path) as archive:
        parts = {item.filename: archive.read(item.filename) for item in archive.infolist()}
    for name in [n for n in parts if n.startswith("customUI/")]:
        del parts[name]
    parts[PART] = SOURCE.read_bytes()
    parts[PART_RELS] = _part_rels()
    for name in icon_names():
        parts[f"customUI/images/{name}.png"] = (ICONS / f"{name}.png").read_bytes()
    parts[PACKAGE_RELS] = _with_package_relationship(parts[PACKAGE_RELS])
    parts[TYPES] = _with_defaults(parts[TYPES])
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=path.suffix, delete=False) as temp:
        replacement = Path(temp.name)
    try:
        with zipfile.ZipFile(replacement, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, content in parts.items():
                archive.writestr(name, content)
        replacement.replace(path)
    finally:
        replacement.unlink(missing_ok=True)


def problems(path: Path) -> list[str]:
    """What keeps the package at path from carrying the tab exactly as the sources define it."""
    found: list[str] = []
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        if PART not in names:
            return ["ribbon: no customUI/customUI14.xml part"]
        if archive.read(PART) != SOURCE.read_bytes():
            found.append("ribbon: the custom UI part differs from src/ribbon/customUI14.xml")
        expected = {f"customUI/images/{n}.png" for n in icon_names()}
        present = {n for n in names if n.startswith("customUI/images/")}
        if present != expected:
            found.append(f"ribbon: icons {sorted(present ^ expected)} differ")
        for name in sorted(expected & present):
            if archive.read(name) != (ICONS / name.rsplit("/", 1)[1]).read_bytes():
                found.append(f"ribbon: {name} differs from its file")
        if PART_RELS not in names or archive.read(PART_RELS) != _part_rels():
            found.append("ribbon: the relationships of the icons differ")
        package = archive.read(PACKAGE_RELS).decode("utf-8")
        if package.count(EXTENSIBILITY) != 1 or f'Target="{PART}"' not in package:
            found.append("ribbon: the package does not have one relationship to the part")
        types = archive.read(TYPES).decode("utf-8")
        for extension in ("png", "xml"):
            if f'Extension="{extension}"' not in types:
                found.append(f"ribbon: no default content type for .{extension}")
        others = [n for n in names if n.startswith("customUI/") and n not in expected | {PART, PART_RELS}]
        if others:
            found.append(f"ribbon: other custom UI parts {others}")
    return found
