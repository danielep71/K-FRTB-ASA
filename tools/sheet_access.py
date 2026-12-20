# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Worksheet access of the calculation modules (#475).

The calculation modules are to work on arrays only: one input layer reads the
sheets, one output layer writes them. This tool reads src/modules as text and
finds, for every procedure, whether it reaches the host:

* its own code names an object of Excel (``Range``, ``Worksheets``,
  ``Application``...), declares something ``As Object``, or reads a member
  that is not one of a ``Collection`` or of ``Err`` (``.Value``, ``.Font``...);
* or it calls a procedure that does, in any module.

docs/sheet-access.json names the calculation modules, the other modules and
the procedures of a calculation module that still reach a worksheet, each with
the step of the plan that moves it. The check fails when:

* a procedure of a calculation module reaches a worksheet and is not on the
  list, so no new access gets in;
* a procedure on the list no longer reaches one, so the list only shrinks;
* a module of src/modules is in neither group, or docs/sheet-access.md does
  not match.

When the list is empty, no calculation module reads or writes a worksheet.

The check reads text; it does not run the code. A ``Variant`` that holds a cell
and is read without a member, such as ``CStr(cell)``, passes it: a calculation
module can only get such a value from a procedure the check already counts, or
from its caller.

Usage:
    python3 tools/sheet_access.py            # check the list and docs/sheet-access.md
    python3 tools/sheet_access.py --write    # check, then write docs/sheet-access.md
"""

from __future__ import annotations

import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
PLAN = "docs/sheet-access.json"
DOCUMENT = "docs/sheet-access.md"
MODULES = "src/modules"
DECLARATIONS = "(declarations)"

#: Names of the Excel object model. A calculation module has no use for any of them.
HOST_NAMES = frozenset(
    name.lower()
    for name in (
        "Application", "ThisWorkbook", "ActiveWorkbook", "ActiveSheet", "ActiveCell", "ActiveWindow", "Selection",
        "Workbooks", "Workbook", "Worksheets", "Worksheet", "Sheets", "Range", "Cells", "Rows", "Columns", "Names",
        "Shapes", "ListObjects", "Evaluate", "CreateObject", "GetObject",
    )
)
#: Members a calculation module may read: those of a Collection. Err, Debug and VBA are named by their qualifier.
SAFE_MEMBERS = frozenset({"count", "add", "item", "remove"})
SAFE_QUALIFIERS = frozenset({"err", "debug", "vba"})

STRING = re.compile(r'"(?:[^"]|"")*"')
PROCEDURE = re.compile(
    r"^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)",
    re.IGNORECASE,
)
END_PROCEDURE = re.compile(r"^\s*End\s+(?:Sub|Function|Property)\b", re.IGNORECASE)
AS_OBJECT = re.compile(r"\bAs\s+(?:New\s+)?Object\b", re.IGNORECASE)
MEMBER = re.compile(r"([A-Za-z_]\w*)?\s*\.([A-Za-z_]\w*)")
WORD = re.compile(r"(?<![\w.])[A-Za-z_]\w*")

PLAN_KEYS = ("calculation_modules", "other_modules", "steps", "pending")
STEP_KEYS = ("id", "title", "what", "done")
PENDING_KEYS = ("procedure", "access", "step")


# --------------------------------------------------------------------------
# The source: procedures, what each names of the host, and what each calls
# --------------------------------------------------------------------------
@dataclass
class Procedure:
    """One procedure of a module, or its declarations."""

    module: str
    name: str
    public: bool
    lines: list[str] = field(default_factory=list)

    @property
    def key(self) -> str:
        return f"{self.module}.{self.name}"


def code_of(line: str) -> str:
    """A source line without its strings and its comment."""
    return STRING.sub('""', line).split("'", 1)[0]


def logical_lines(text: str) -> list[str]:
    """The code of a module, one statement per line: a line that ends with `` _`` continues on the next."""
    lines: list[str] = []
    held = ""
    for line in text.replace("\r\n", "\n").split("\n"):
        code = held + code_of(line).rstrip()
        if code.endswith(" _") or code == "_":
            held = code[:-1]
            continue
        held = ""
        lines.append(code)
    if held:
        lines.append(held)
    return lines


def parse_module(name: str, text: str) -> list[Procedure]:
    """The declarations and the procedures of a module, with their code lines."""
    declarations = Procedure(name, DECLARATIONS, False)
    found = [declarations]
    current = declarations
    for code in logical_lines(text):
        start = PROCEDURE.match(code)
        if start:
            current = Procedure(name, start.group(2), (start.group(1) or "Public").lower() != "private")
            found.append(current)
        current.lines.append(code)
        if END_PROCEDURE.match(code):
            current = declarations
    return found


def read_modules(root: Path) -> dict[str, list[Procedure]]:
    """Every module of src/modules, parsed."""
    return {
        path.stem: parse_module(path.stem, path.read_bytes().decode("ascii", errors="replace"))
        for path in sorted((root / MODULES).glob("*.bas"))
    }


def host_names(procedure: Procedure, modules: frozenset[str]) -> list[str]:
    """What the code of a procedure names of the host, in the order it appears and once each."""
    found: list[str] = []

    def add(name: str) -> None:
        if name not in found:
            found.append(name)

    for code in procedure.lines:
        if AS_OBJECT.search(code):
            add("As Object")
        for word in WORD.findall(code):
            if word.lower() in HOST_NAMES:
                add(word)
        for qualifier, member in MEMBER.findall(code):
            if qualifier.lower() in modules or qualifier.lower() in SAFE_QUALIFIERS:
                continue
            if member.lower() not in SAFE_MEMBERS:
                add(f".{member}")
    return found


def calls_of(procedure: Procedure, procedures: dict[str, Procedure], modules: frozenset[str]) -> set[str]:
    """The procedures a procedure calls: by a bare name or by ``Module.Name``."""
    by_name: dict[str, list[Procedure]] = {}
    for other in procedures.values():
        by_name.setdefault(other.name.lower(), []).append(other)
    called: set[str] = set()
    for code in procedure.lines:
        for qualifier, member in MEMBER.findall(code):
            if qualifier.lower() in modules:
                called.update(
                    other.key for other in by_name.get(member.lower(), []) if other.module.lower() == qualifier.lower()
                )
        for word in WORD.findall(code):
            candidates = by_name.get(word.lower(), [])
            own = [other for other in candidates if other.module == procedure.module]
            called.update(other.key for other in own or [other for other in candidates if other.public])
    called.discard(procedure.key)
    return called


@dataclass
class Access:
    """What every procedure names of the host, what it calls, and which procedures reach the host."""

    procedures: dict[str, Procedure]
    names: dict[str, list[str]]
    calls: dict[str, set[str]]
    reaching: set[str]

    def through(self, key: str) -> list[str]:
        """The procedures a procedure reaches the host through, in order of name."""
        return sorted(self.calls[key] & self.reaching)


def analyze(modules: dict[str, list[Procedure]]) -> Access:
    """Which procedures reach the host, directly or through a call."""
    module_names = frozenset(name.lower() for name in modules)
    procedures = {procedure.key: procedure for found in modules.values() for procedure in found}
    names = {key: host_names(procedure, module_names) for key, procedure in procedures.items()}
    calls = {key: calls_of(procedure, procedures, module_names) for key, procedure in procedures.items()}
    reaching = {key for key, found in names.items() if found}
    grown = True
    while grown:
        more = {key for key in procedures if key not in reaching and calls[key] & reaching}
        reaching |= more
        grown = bool(more)
    return Access(procedures, names, calls, reaching)


# --------------------------------------------------------------------------
# The plan: its shape, and the list against the source
# --------------------------------------------------------------------------
def load(root: Path) -> dict[str, Any]:
    """The plan of docs/sheet-access.json."""

    def reject_duplicates(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        keys = [key for key, _ in pairs]
        if len(keys) != len(set(keys)):
            raise ValueError(f"{PLAN}: a key repeats in one object")
        return dict(pairs)

    plan = json.loads((root / PLAN).read_text(encoding="utf-8"), object_pairs_hook=reject_duplicates)
    if not isinstance(plan, dict) or tuple(plan) != PLAN_KEYS:
        raise ValueError(f"{PLAN}: the keys are {', '.join(PLAN_KEYS)}, in this order")
    return plan


def _text(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip()) and value == value.strip()


def _module_errors(plan: dict[str, Any], modules: dict[str, list[Procedure]]) -> list[str]:
    errors: list[str] = []
    calculation, other = plan["calculation_modules"], plan["other_modules"]
    if not isinstance(calculation, list) or not all(_text(name) for name in calculation):
        return ["calculation_modules is a list of module names"]
    if not isinstance(other, dict) or not all(_text(name) and _text(role) for name, role in other.items()):
        return ["other_modules gives each module its role"]
    if len(calculation) != len(set(calculation)) or sorted(calculation) != calculation:
        errors.append("calculation_modules is in order of name, each module once")
    if sorted(other) != list(other):
        errors.append("other_modules is in order of name")
    for name in [*calculation, *other]:
        if name not in modules:
            errors.append(f"{name} is not a module of {MODULES}")
    for name in sorted(set(calculation) & set(other)):
        errors.append(f"{name} is both a calculation module and another module")
    for name in modules:
        if name not in calculation and name not in other:
            errors.append(f"{name} is neither a calculation module nor another module")
    return errors


def _step_errors(plan: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    steps = plan["steps"]
    if not isinstance(steps, list) or not steps:
        return ["steps is a list with at least one step"]
    for position, step in enumerate(steps, start=1):
        if not isinstance(step, dict) or tuple(step) != STEP_KEYS:
            errors.append(f"step {position}: the keys are {', '.join(STEP_KEYS)}, in this order")
        elif step["id"] != position or not _text(step["title"]) or not _text(step["what"]):
            errors.append(f"step {position}: id is {position}, and title and what are texts")
        elif not isinstance(step["done"], bool):
            errors.append(f"step {position}: done is true or false")
    return errors


def _pending_errors(plan: dict[str, Any], access: Access) -> list[str]:
    errors: list[str] = []
    pending = plan["pending"]
    if not isinstance(pending, list):
        return ["pending is a list"]
    calculation = set(plan["calculation_modules"])
    done = {step["id"] for step in plan["steps"] if step["done"]}
    listed: list[str] = []
    for position, entry in enumerate(pending, start=1):
        if not isinstance(entry, dict) or tuple(entry) != PENDING_KEYS or not _text(entry["procedure"]):
            errors.append(f"pending entry {position}: the keys are {', '.join(PENDING_KEYS)}, in this order")
            continue
        name = entry["procedure"]
        listed.append(name)
        if not _text(entry["access"]):
            errors.append(f"{name}: access says what the procedure reads or writes")
        if not isinstance(entry["step"], int) or not 1 <= entry["step"] <= len(plan["steps"]):
            errors.append(f"{name}: step is the id of a step")
        elif entry["step"] in done:
            errors.append(f"{name}: step {entry['step']} is done and the procedure is still on the list")
        if name.split(".")[0] not in calculation:
            errors.append(f"{name} is not a procedure of a calculation module")
        elif name not in access.procedures:
            errors.append(f"{name} is not a procedure of {MODULES}")
        elif name not in access.reaching:
            errors.append(f"{name} no longer reaches a worksheet: take it off the list")
    if len(listed) != len(set(listed)):
        errors.append("a procedure is on the list twice")
    if listed != sorted(listed, key=lambda name: _order(name, access)):
        errors.append("pending is in the order of the modules and, within a module, of the source")
    for key in access.procedures:
        if key.split(".")[0] in calculation and key in access.reaching and key not in listed:
            errors.append(f"{key} reaches a worksheet and is not on the list: {_reason(key, access)}")
    return errors


def _order(name: str, access: Access) -> tuple[str, int]:
    keys = list(access.procedures)
    return name.split(".")[0], keys.index(name) if name in access.procedures else len(keys)


def _reason(key: str, access: Access) -> str:
    """Why a procedure reaches a worksheet: what its code names, and the procedures it calls that do."""
    parts = []
    if access.names[key]:
        parts.append("its code names " + ", ".join(access.names[key]))
    if access.through(key):
        parts.append("it calls " + ", ".join(access.through(key)))
    return "; ".join(parts)


def validate(plan: dict[str, Any], modules: dict[str, list[Procedure]]) -> list[str]:
    """Every error of the plan against the source; an empty list when it holds."""
    errors = _module_errors(plan, modules) + _step_errors(plan)
    if errors:
        return errors
    return _pending_errors(plan, analyze(modules))


# --------------------------------------------------------------------------
# The document
# --------------------------------------------------------------------------
PREFACE = """\
# Worksheet access of the calculation modules

<!-- Generated by tools/sheet_access.py from docs/sheet-access.json and src/modules. Edit the JSON, then run
     python tools/sheet_access.py --write. -->

The calculation of the workbook is to be separate from its sheets (#475): an input layer reads the inputs and the
parameters into arrays, the calculation modules work on arrays only, and an output layer writes the results and the
`Log`. This page is the map of where the calculation modules still reach a worksheet, and the plan that moves each
access to a layer. `python tools/sheet_access.py` keeps it true, and the repository check runs it.

## How the check reads the source

A procedure reaches a worksheet when its own code names an object of Excel (`Range`, `Worksheets`, `Application` and
the like), declares something `As Object`, or reads a member that is not one of a `Collection` or of `Err`, such as
`.Value`; or when it calls a procedure that does, in any module. The check fails when:

- a procedure of a calculation module reaches a worksheet and is not in the tables below, so no new access gets in;
- a procedure of the tables no longer reaches one, so the tables only shrink;
- a module of `src/modules` is neither a calculation module nor one of the other modules.

When the tables are empty, no calculation module reads or writes a worksheet. The check reads text and does not run
the code: a `Variant` that holds a cell and is read without a member, such as `CStr(cell)`, passes it. A calculation
module can only get such a value from a procedure the check already counts, or from its caller.
"""


def _cell(text: str) -> str:
    return text.replace("|", "\\|")


def _through(key: str, access: Access) -> str:
    module = key.split(".")[0]
    parts = []
    if access.names[key]:
        parts.append("Its code: " + ", ".join(f"`{name}`" for name in access.names[key]))
    called = [name.split(".", 1)[1] if name.startswith(module + ".") else name for name in access.through(key)]
    if called:
        parts.append("Calls: " + ", ".join(f"`{name}`" for name in called))
    return ". ".join(parts)


def render(plan: dict[str, Any], modules: dict[str, list[Procedure]]) -> str:
    """docs/sheet-access.md."""
    access = analyze(modules)
    pending = plan["pending"]
    lines = [PREFACE, "## Plan", ""]
    if pending:
        lines.append(f"{len(pending)} procedures of the calculation modules reach a worksheet.")
    else:
        lines.append("No procedure of the calculation modules reaches a worksheet.")
    lines += ["", "| Step | What moves | State | Procedures to move |", "| --- | --- | --- | --- |"]
    for step in plan["steps"]:
        count = sum(1 for entry in pending if entry["step"] == step["id"])
        state = "Done" if step["done"] else "Open"
        lines.append(f"| {step['id']}. {_cell(step['title'])} | {_cell(step['what'])} | {state} | {count} |")
    lines += ["", "## Calculation modules", ""]
    for module in plan["calculation_modules"]:
        entries = [entry for entry in pending if entry["procedure"].startswith(module + ".")]
        total = sum(1 for procedure in modules[module] if procedure.name != DECLARATIONS)
        lines += [f"### {module}", ""]
        if not entries:
            lines += [f"None of its {total} procedures reaches a worksheet.", ""]
            continue
        lines += [f"{len(entries)} of its {total} procedures reach a worksheet.", ""]
        lines += ["| Procedure | What it reads or writes | How it reaches a worksheet | Step |", "| --- | --- | --- | --- |"]
        for entry in entries:
            name = entry["procedure"].split(".", 1)[1]
            lines.append(
                f"| `{name}` | {_cell(entry['access'])} | {_cell(_through(entry['procedure'], access))} "
                f"| {entry['step']} |"
            )
        lines.append("")
    lines += ["## Other modules", "", "These modules may reach a worksheet; the check does not limit them.", ""]
    lines += ["| Module | Role |", "| --- | --- |"]
    lines += [f"| `{name}` | {_cell(role)} |" for name, role in plan["other_modules"].items()]
    return "\n".join(lines) + "\n"


def main(argv: list[str] | None = None) -> int:
    arguments = sys.argv[1:] if argv is None else argv
    if arguments not in ([], ["--write"]):
        print(__doc__)
        return 2
    try:
        plan = load(ROOT)
    except (OSError, ValueError) as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    modules = read_modules(ROOT)
    errors = validate(plan, modules)
    if errors:
        print("\n".join(f"FAIL: {PLAN}: {error}" for error in errors), file=sys.stderr)
        return 1
    document = ROOT / DOCUMENT
    text = render(plan, modules)
    if arguments:
        document.write_text(text, encoding="utf-8", newline="\n")
    elif not document.is_file() or document.read_text(encoding="utf-8") != text:
        print(f"FAIL: {DOCUMENT} does not match {PLAN}; run python tools/sheet_access.py --write", file=sys.stderr)
        return 1
    count = len(plan["pending"])
    print(f"PASS: worksheet access ({len(plan['calculation_modules'])} calculation modules, "
          f"{count} procedures still reach a worksheet)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
