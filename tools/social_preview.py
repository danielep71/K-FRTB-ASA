# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The preview image and its figures (#501).

docs/assets/FRTB_social_preview.png is the image of the README, of the website
and of a link to the repository. It is rendered from
docs/assets/FRTB_social_preview.html, which shows results of the sample
portfolio. This tool keeps the two current. The check fails when:

* a figure of the HTML is not the result of the sample: every ``<span>`` with
  ``data-figure`` and every bar with ``data-bar`` is compared with the expected
  values that tools/update_expected.py embeds in src/modules/M_Setup.bas from
  the independent reference, rounded to the unit, and the version with
  ``APP_VERSION`` of src/modules/CORE_Config.bas;
* the PNG is not 1280 x 640, or was not rendered from the HTML as it is: the
  render stores the SHA-256 of the HTML in the PNG.

The figures are the total, the SBM after its multiplier, the multiplier, the
DRC, the RRAO, the binding scenario, the SBM of the three scenarios with the
width of their bars, and the SBM of each risk class in the binding scenario.

The check does not look at the image itself. The render needs a Chromium
browser and the network, for the fonts the HTML loads; with the fonts missing
the browser draws the image in its fallback fonts and the check still passes,
so look at the image after a render.

Usage:
    python3 tools/social_preview.py                      # check the HTML and the PNG
    python3 tools/social_preview.py --render             # check the HTML, then render the PNG
    python3 tools/social_preview.py --render --browser PATH
"""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = "docs/assets/FRTB_social_preview.html"
IMAGE = "docs/assets/FRTB_social_preview.png"
SETUP = "src/modules/M_Setup.bas"
CONFIG = "src/modules/CORE_Config.bas"
SIZE = (1280, 640)
STAMP = "Source-SHA256"
SCENARIOS = ("LOW", "MEDIUM", "HIGH")
RISK_CLASSES = ("GIRR", "CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM", "FX")
COMPONENTS = ("DELTA", "VEGA", "CURVATURE")
BROWSERS = ("chromium", "chromium-browser", "google-chrome", "chrome", "msedge")
PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"

EXPECTED_ROW = re.compile(r'^\s*PutRow ws, r \+ \d+, Array\("([^"]+)", (-?[0-9.]+(?:E[+-]?\d+)?),', re.MULTILINE)
VERSION = re.compile(r'^\s*Public Const APP_VERSION\s+As String = "([^"]+)"', re.MULTILINE)
FIGURE = re.compile(r'<span\b[^>]*\bdata-figure="([^"]+)"[^>]*>([^<]*)</span>')
BAR = re.compile(r'<div\b[^>]*\bdata-bar="([^"]+)"[^>]*\bstyle="[^"]*\bwidth: ([0-9.]+)%')


def expected_values(root: Path) -> dict[str, float]:
    """The expected values of the sample, as M_Setup embeds them."""
    text = (root / SETUP).read_text(encoding="ascii")
    values = {name: float(value) for name, value in EXPECTED_ROW.findall(text)}
    if not values:
        raise ValueError(f"{SETUP} holds no expected value")
    return values


def app_version(root: Path) -> str:
    match = VERSION.search((root / CONFIG).read_text(encoding="ascii"))
    if match is None:
        raise ValueError(f"{CONFIG} holds no APP_VERSION")
    return match.group(1)


def expected_figures(values: dict[str, float], version: str) -> tuple[dict[str, str], dict[str, str]]:
    """The texts of the figures and the widths of the bars that the HTML must show."""
    try:
        scenario = max(SCENARIOS, key=lambda name: values[f"SBM_{name}"])
        largest = values[f"SBM_{scenario}"]
        figures = {name: f"{values[name]:,.0f}" for name in ("TOTAL", "SBM_AFTER_MULTIPLIER", "DRC", "RRAO")}
        figures["SBM_MULTIPLIER"] = f"{round(values['SBM_AFTER_MULTIPLIER'] / values['SBM'], 4):g}"
        figures["SCENARIO"] = scenario
        figures["VERSION"] = version
        bars = {}
        for name in SCENARIOS:
            figures[f"SBM_{name}"] = f"{values[f'SBM_{name}']:,.0f}"
            bars[f"SBM_{name}"] = f"{100 * values[f'SBM_{name}'] / largest:.1f}"
        for risk_class in RISK_CLASSES:
            total = sum(values[f"{risk_class}|{component}|{scenario}"] for component in COMPONENTS)
            figures[risk_class] = f"{total:,.0f}"
    except (KeyError, ZeroDivisionError) as error:
        raise ValueError(f"{SETUP}: the expected values lack {error}") from error
    return figures, bars


def source_errors(html: str, figures: dict[str, str], bars: dict[str, str]) -> list[str]:
    """What the HTML shows that the sample does not give."""
    errors = []
    for kind, pattern, expected in (("figure", FIGURE, figures), ("bar", BAR, bars)):
        found: dict[str, list[str]] = {}
        for name, text in pattern.findall(html):
            found.setdefault(name, []).append(text.strip())
        for name in sorted(set(found) - set(expected)):
            errors.append(f"{kind} {name} is not a result this check knows")
        for name, text in expected.items():
            if name not in found:
                errors.append(f"{kind} {name} is missing")
            for shown in found.get(name, []):
                if shown != text:
                    errors.append(f"{kind} {name} shows {shown}; the sample gives {text}")
    return errors


def source_digest(html: str) -> str:
    """The SHA-256 of the HTML, whatever line endings the checkout gave it."""
    return hashlib.sha256(html.replace("\r\n", "\n").encode("utf-8")).hexdigest()


def png_chunks(data: bytes) -> list[tuple[bytes, bytes]]:
    if not data.startswith(PNG_SIGNATURE):
        raise ValueError("not a PNG file")
    chunks = []
    position = len(PNG_SIGNATURE)
    while position + 8 <= len(data):
        length, kind = struct.unpack(">I4s", data[position:position + 8])
        chunks.append((kind, data[position + 8:position + 8 + length]))
        position += 12 + length
    if not chunks or chunks[0][0] != b"IHDR" or len(chunks[0][1]) < 8:
        raise ValueError("a PNG file without a header")
    return chunks


def png_size(chunks: list[tuple[bytes, bytes]]) -> tuple[int, int]:
    width, height = struct.unpack(">II", chunks[0][1][:8])
    return width, height


def png_stamp(chunks: list[tuple[bytes, bytes]]) -> str | None:
    prefix = STAMP.encode("latin-1") + b"\x00"
    for kind, body in chunks:
        if kind == b"tEXt" and body.startswith(prefix):
            return body[len(prefix):].decode("latin-1")
    return None


def stamped(data: bytes, digest: str) -> bytes:
    """The PNG with the digest of its source in a text chunk after the header."""
    prefix = STAMP.encode("latin-1") + b"\x00"
    chunks = [(kind, body) for kind, body in png_chunks(data) if not (kind == b"tEXt" and body.startswith(prefix))]
    chunks.insert(1, (b"tEXt", prefix + digest.encode("latin-1")))
    parts = [PNG_SIGNATURE]
    for kind, body in chunks:
        parts.append(struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body)))
    return b"".join(parts)


def image_errors(data: bytes, digest: str) -> list[str]:
    try:
        chunks = png_chunks(data)
    except (ValueError, struct.error) as error:
        return [f"{IMAGE}: {error}"]
    errors = []
    if png_size(chunks) != SIZE:
        errors.append(f"{IMAGE} is {png_size(chunks)[0]} x {png_size(chunks)[1]}, not {SIZE[0]} x {SIZE[1]}")
    if png_stamp(chunks) != digest:
        errors.append(f"{IMAGE} was not rendered from {SOURCE} as it is; run python tools/social_preview.py --render")
    return errors


def find_browser(named: str | None) -> str:
    candidates = [named] if named else [os.environ.get("CHROME", ""), *BROWSERS]
    for candidate in candidates:
        path = shutil.which(candidate) if candidate else None
        if path:
            return path
    raise ValueError("no Chromium browser found; name one with --browser PATH or in the variable CHROME")


def render(root: Path, browser: str) -> bytes:
    """The PNG of the HTML, as the browser draws it in a 1280 x 640 window."""
    with tempfile.TemporaryDirectory() as folder:
        target = Path(folder) / "preview.png"
        command = [browser, "--headless=new", "--hide-scrollbars", "--force-device-scale-factor=1",
                   f"--window-size={SIZE[0]},{SIZE[1]}", "--virtual-time-budget=8000",
                   f"--screenshot={target}", (root / SOURCE).resolve().as_uri()]
        if hasattr(os, "geteuid") and os.geteuid() == 0:
            command.insert(1, "--no-sandbox")
        # The browser's messages go to a file: a pipe would stay open as long as one of its processes lives.
        with (Path(folder) / "browser.log").open("w+", encoding="utf-8", errors="replace") as log:
            done = subprocess.run(command, stdin=subprocess.DEVNULL, stdout=log, stderr=log, timeout=120, check=False)
            log.seek(0)
            messages = log.read().strip()
        if not target.is_file():
            raise ValueError(f"the browser wrote no image (exit code {done.returncode}): {messages[-300:]}")
        return target.read_bytes()


def main(argv: list[str] | None = None) -> int:  # noqa: C901 -- one pass: arguments, source, then render or image
    arguments = sys.argv[1:] if argv is None else argv
    browser = None
    if "--browser" in arguments:
        position = arguments.index("--browser")
        if position + 1 >= len(arguments):
            print(__doc__)
            return 2
        browser = arguments[position + 1]
        arguments = arguments[:position] + arguments[position + 2:]
    if arguments not in ([], ["--render"]) or (browser and not arguments):
        print(__doc__)
        return 2
    try:
        html = (ROOT / SOURCE).read_text(encoding="utf-8")
        figures, bars = expected_figures(expected_values(ROOT), app_version(ROOT))
    except (OSError, ValueError) as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    errors = [f"{SOURCE}: {error}" for error in source_errors(html, figures, bars)]
    if errors:
        print("\n".join(f"FAIL: {error}" for error in errors), file=sys.stderr)
        return 1
    digest = source_digest(html)
    try:
        if arguments:
            data = stamped(render(ROOT, find_browser(browser)), digest)
            found = image_errors(data, digest)
            if not found:
                (ROOT / IMAGE).write_bytes(data)
        else:
            found = image_errors((ROOT / IMAGE).read_bytes(), digest)
    except (OSError, ValueError, subprocess.SubprocessError) as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    if found:
        print("\n".join(f"FAIL: {error}" for error in found), file=sys.stderr)
        return 1
    print(f"PASS: preview image ({len(figures)} figures and {len(bars)} bars of the sample, "
          f"{SIZE[0]} x {SIZE[1]}, version {figures['VERSION']})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
