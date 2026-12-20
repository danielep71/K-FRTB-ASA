# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The preview image shows the results of the sample (#501).

The HTML and the PNG of the repository must pass, and one deliberate defect of
each kind must fail: a figure, a bar or a version that is not the sample's, a
figure that is missing, a figure the check does not know, a PNG of another
size, and a PNG that was not rendered from the HTML as it is.
"""

from __future__ import annotations

import contextlib
import io
import struct
import sys
import tempfile
import unittest
import unittest.mock
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import social_preview  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]

VALUES = {
    "TOTAL": 2_600.4,
    "SBM": 2_000.0,
    "SBM_AFTER_MULTIPLIER": 1_800.0,
    "SBM_LOW": 1_500.0,
    "SBM_MEDIUM": 2_000.0,
    "SBM_HIGH": 1_000.0,
    "DRC": 700.4,
    "RRAO": 100.0,
}
for position, risk_class in enumerate(social_preview.RISK_CLASSES, start=1):
    for scenario in social_preview.SCENARIOS:
        VALUES[f"{risk_class}|DELTA|{scenario}"] = 100.0 * position
        VALUES[f"{risk_class}|VEGA|{scenario}"] = 10.0 * position
        VALUES[f"{risk_class}|CURVATURE|{scenario}"] = 1.0 * position if scenario == "MEDIUM" else 0.0

HTML = """\
<div><span class="big" data-figure="TOTAL">2,600</span>
<span>SBM x <span data-figure="SBM_MULTIPLIER">0.9</span></span><span data-figure="SBM_AFTER_MULTIPLIER">1,800</span>
<span data-figure="DRC">700</span><span data-figure="RRAO">100</span><span data-figure="SCENARIO">MEDIUM</span>
<span data-figure="SBM_LOW">1,500</span><div data-bar="SBM_LOW" style="height: 8px; width: 75.0%"></div>
<span data-figure="SBM_MEDIUM">2,000</span><div data-bar="SBM_MEDIUM" style="height: 8px; width: 100.0%"></div>
<span data-figure="SBM_HIGH">1,000</span><div data-bar="SBM_HIGH" style="height: 8px; width: 50.0%"></div>
<span>before the x <span data-figure="SBM_MULTIPLIER">0.9</span> multiplier</span>
<span data-figure="GIRR">111</span><span data-figure="CSR_NS">222</span><span data-figure="CSR_SEC_NCTP">333</span>
<span data-figure="CSR_SEC_CTP">444</span><span data-figure="EQ">555</span><span data-figure="COM">666</span><span data-figure="FX">777</span>
<span>PROTOTYPE <span data-figure="VERSION">1.2.3</span></span></div>
"""


def errors(html: str = HTML, version: str = "1.2.3") -> list[str]:
    figures, bars = social_preview.expected_figures(VALUES, version)
    return social_preview.source_errors(html, figures, bars)


def png(width: int = 1280, height: int = 640) -> bytes:
    """A PNG of one black row, enough for its header and its chunks."""
    parts = [social_preview.PNG_SIGNATURE]
    header = struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0)
    for kind, body in ((b"IHDR", header), (b"IDAT", zlib.compress(b"\x00" * (width + 1))), (b"IEND", b"")):
        parts.append(struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body)))
    return b"".join(parts)


class SourceTests(unittest.TestCase):
    def test_the_figures_of_the_sample_pass(self) -> None:
        self.assertEqual(errors(), [])

    def test_the_figures_come_from_the_binding_scenario(self) -> None:
        figures, bars = social_preview.expected_figures(VALUES, "1.2.3")
        self.assertEqual(figures["SCENARIO"], "MEDIUM")
        self.assertEqual(figures["SBM_MULTIPLIER"], "0.9")
        self.assertEqual(figures["GIRR"], "111")
        self.assertEqual(figures["FX"], "777")
        self.assertEqual(bars, {"SBM_LOW": "75.0", "SBM_MEDIUM": "100.0", "SBM_HIGH": "50.0"})

    def test_a_stale_figure_fails(self) -> None:
        found = errors(HTML.replace('data-figure="TOTAL">2,600<', 'data-figure="TOTAL">3,877,793<'))
        self.assertEqual(found, ["figure TOTAL shows 3,877,793; the sample gives 2,600"])

    def test_every_copy_of_a_figure_is_checked(self) -> None:
        found = errors(HTML.replace('x <span data-figure="SBM_MULTIPLIER">0.9</span> multiplier',
                                    'x <span data-figure="SBM_MULTIPLIER">1</span> multiplier'))
        self.assertEqual(found, ["figure SBM_MULTIPLIER shows 1; the sample gives 0.9"])

    def test_a_stale_scenario_fails(self) -> None:
        found = errors(HTML.replace(">MEDIUM<", ">LOW<"))
        self.assertEqual(found, ["figure SCENARIO shows LOW; the sample gives MEDIUM"])

    def test_a_stale_version_fails(self) -> None:
        self.assertEqual(errors(version="1.3.0"), ["figure VERSION shows 1.2.3; the sample gives 1.3.0"])

    def test_a_missing_figure_fails(self) -> None:
        found = errors(HTML.replace('<span data-figure="RRAO">100</span>', "<span>100</span>"))
        self.assertEqual(found, ["figure RRAO is missing"])

    def test_an_unknown_figure_fails(self) -> None:
        found = errors(HTML.replace('data-figure="RRAO"', 'data-figure="RRA0"'))
        self.assertEqual(found, ["figure RRA0 is not a result this check knows", "figure RRAO is missing"])

    def test_a_stale_bar_fails(self) -> None:
        found = errors(HTML.replace("width: 75.0%", "width: 96.5%"))
        self.assertEqual(found, ["bar SBM_LOW shows 96.5; the sample gives 75.0"])

    def test_a_missing_bar_fails(self) -> None:
        found = errors(HTML.replace('<div data-bar="SBM_HIGH" style="height: 8px; width: 50.0%"></div>', ""))
        self.assertEqual(found, ["bar SBM_HIGH is missing"])

    def test_expected_values_without_a_result_stop_the_check(self) -> None:
        values = {name: value for name, value in VALUES.items() if name != "FX|VEGA|MEDIUM"}
        with self.assertRaisesRegex(ValueError, "FX\\|VEGA\\|MEDIUM"):
            social_preview.expected_figures(values, "1.2.3")

    def test_the_digest_does_not_depend_on_the_line_endings(self) -> None:
        self.assertEqual(social_preview.source_digest(HTML), social_preview.source_digest(HTML.replace("\n", "\r\n")))
        self.assertNotEqual(social_preview.source_digest(HTML), social_preview.source_digest(HTML + " "))


class ImageTests(unittest.TestCase):
    def test_a_stamped_image_of_the_right_size_passes(self) -> None:
        digest = social_preview.source_digest(HTML)
        data = social_preview.stamped(png(), digest)
        self.assertEqual(social_preview.image_errors(data, digest), [])
        chunks = social_preview.png_chunks(data)
        self.assertEqual([kind for kind, _ in chunks], [b"IHDR", b"tEXt", b"IDAT", b"IEND"])
        self.assertEqual(social_preview.png_size(chunks), (1280, 640))

    def test_a_second_stamp_replaces_the_first(self) -> None:
        data = social_preview.stamped(social_preview.stamped(png(), "a" * 64), "b" * 64)
        chunks = social_preview.png_chunks(data)
        self.assertEqual([kind for kind, _ in chunks].count(b"tEXt"), 1)
        self.assertEqual(social_preview.png_stamp(chunks), "b" * 64)

    def test_an_image_of_another_size_fails(self) -> None:
        digest = social_preview.source_digest(HTML)
        found = social_preview.image_errors(social_preview.stamped(png(1280, 900), digest), digest)
        self.assertEqual(found, [f"{social_preview.IMAGE} is 1280 x 900, not 1280 x 640"])

    def test_an_image_without_a_stamp_fails(self) -> None:
        found = social_preview.image_errors(png(), social_preview.source_digest(HTML))
        self.assertEqual(len(found), 1)
        self.assertIn("was not rendered from", found[0])

    def test_an_image_of_another_source_fails(self) -> None:
        data = social_preview.stamped(png(), social_preview.source_digest(HTML))
        found = social_preview.image_errors(data, social_preview.source_digest(HTML.replace("2,600", "2,601")))
        self.assertEqual(len(found), 1)
        self.assertIn("python tools/social_preview.py --render", found[0])

    def test_a_file_that_is_no_image_fails(self) -> None:
        self.assertEqual(social_preview.image_errors(b"<html>", "a" * 64), [f"{social_preview.IMAGE}: not a PNG file"])


class RepositoryTests(unittest.TestCase):
    def run_main(self, arguments: list[str]) -> tuple[int, str, str]:
        output, problems = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(output), contextlib.redirect_stderr(problems):
            code = social_preview.main(arguments)
        return code, output.getvalue(), problems.getvalue()

    def test_the_preview_of_the_repository_passes(self) -> None:
        code, output, problems = self.run_main([])
        self.assertEqual((code, problems), (0, ""))
        self.assertIn("PASS: preview image (17 figures and 3 bars of the sample, 1280 x 640", output)

    def test_the_tiles_of_the_repository_add_up_to_the_total(self) -> None:
        values = social_preview.expected_values(ROOT)
        tiles = values["SBM_AFTER_MULTIPLIER"] + values["DRC"] + values["RRAO"]
        self.assertAlmostEqual(tiles, values["TOTAL"], places=4)
        figures, _ = social_preview.expected_figures(values, social_preview.app_version(ROOT))
        shown = sum(int(figures[name].replace(",", "")) for name in ("SBM_AFTER_MULTIPLIER", "DRC", "RRAO"))
        self.assertLessEqual(abs(shown - int(figures["TOTAL"].replace(",", ""))), 1)

    def test_the_risk_classes_of_the_repository_add_up_to_the_scenario(self) -> None:
        values = social_preview.expected_values(ROOT)
        figures, _ = social_preview.expected_figures(values, social_preview.app_version(ROOT))
        scenario = figures["SCENARIO"]
        classes = sum(values[f"{risk_class}|{component}|{scenario}"]
                      for risk_class in social_preview.RISK_CLASSES for component in social_preview.COMPONENTS)
        self.assertAlmostEqual(classes, values[f"SBM_{scenario}"], places=4)

    def test_a_stale_figure_in_a_copy_of_the_repository_fails(self) -> None:
        html = (ROOT / social_preview.SOURCE).read_text(encoding="utf-8")
        figures, _ = social_preview.expected_figures(social_preview.expected_values(ROOT), social_preview.app_version(ROOT))
        self.assertIn(f'data-figure="TOTAL">{figures["TOTAL"]}<', html)
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for name in (social_preview.SOURCE, social_preview.IMAGE, social_preview.SETUP, social_preview.CONFIG):
                (root / name).parent.mkdir(parents=True, exist_ok=True)
                (root / name).write_bytes((ROOT / name).read_bytes())
            with unittest.mock.patch.object(social_preview, "ROOT", root):
                self.assertEqual(self.run_main([])[0], 0)
                changed = html.replace(f'data-figure="TOTAL">{figures["TOTAL"]}<', 'data-figure="TOTAL">3,877,793<')
                (root / social_preview.SOURCE).write_text(changed, encoding="utf-8", newline="\n")
                code, _, problems = self.run_main([])
                self.assertEqual(code, 1)
                self.assertIn(f"figure TOTAL shows 3,877,793; the sample gives {figures['TOTAL']}", problems)
                (root / social_preview.SOURCE).write_text(html + "<!-- edited -->\n", encoding="utf-8", newline="\n")
                code, _, problems = self.run_main([])
                self.assertEqual(code, 1)
                self.assertIn("was not rendered from", problems)

    def test_unknown_arguments_print_the_usage(self) -> None:
        for arguments in (["--check"], ["--browser", "chromium"], ["--render", "--browser"]):
            with self.subTest(arguments=arguments):
                code, output, _ = self.run_main(arguments)
                self.assertEqual(code, 2)
                self.assertIn("Usage:", output)

    def test_a_render_without_a_browser_fails_and_keeps_the_image(self) -> None:
        before = (ROOT / social_preview.IMAGE).read_bytes()
        with unittest.mock.patch.object(social_preview, "BROWSERS", ()), \
                unittest.mock.patch.dict("os.environ", {"CHROME": ""}):
            code, _, problems = self.run_main(["--render"])
        self.assertEqual(code, 1)
        self.assertIn("no Chromium browser found", problems)
        self.assertEqual((ROOT / social_preview.IMAGE).read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
