"""The run-timing measure of #438: it runs, every total scales with the copies, and the sample comes back.

The times themselves are measured by hand in desktop Excel; LibreOffice only shows that the measure works.
"""

from pathlib import Path

import openpyxl

import lo_runner
from conftest import require_libreoffice

MACRO = "TEST_Performance.Test_MeasureRunSizes_Silent"


def test_the_measure_scales_the_total_with_the_copies_and_puts_the_sample_back(tmp_path: Path) -> None:
    require_libreoffice()
    out = tmp_path / "run-timing.xlsx"
    assert lo_runner.run(out, ["M_Setup.BuildWorkbook", MACRO], expected_results={MACRO: 1}) == []
    book = openpyxl.load_workbook(out)
    ids = [book["In_Delta"].cell(row, 3).value for row in range(6, 6 + 40)]
    assert ids[:36] == [f"D{n:03d}" for n in range(1, 37)] and ids[36:] == [None] * 4
