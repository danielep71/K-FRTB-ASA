# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The validation coverage matrix has a row for every requirement (#645).

The matrix of the repository must pass and match its document, and one
deliberate defect of each kind must fail: a requirement without a row, a row
that is no requirement, a cell without evidence, a planned source shown as
covering, a source with a record shown as planned, a gap of the CRR3 benchmark
without its issue, and an input rule that names a test that does not exist.
"""

from __future__ import annotations

import copy
import sys
import unittest
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import validation_coverage as coverage  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]


class ValidationCoverageTest(unittest.TestCase):
    matrix: dict[str, Any]
    traced: list[dict[str, Any]]

    @classmethod
    def setUpClass(cls) -> None:
        cls.matrix, cls.traced = coverage.load(ROOT)

    def errors(self, matrix: dict[str, Any], traced: list[dict[str, Any]] | None = None) -> list[str]:
        return coverage.check(matrix, self.traced if traced is None else traced, ROOT)

    def changed(self) -> dict[str, Any]:
        return copy.deepcopy(self.matrix)

    def test_the_matrix_of_the_repository_passes_and_matches_its_document(self) -> None:
        self.assertEqual(self.errors(self.matrix), [])
        text = (ROOT / coverage.DOCUMENT).read_text(encoding="utf-8")
        self.assertEqual(text, coverage.render(self.matrix, self.traced))

    def test_every_requirement_of_the_traceability_matrix_has_a_row(self) -> None:
        ids = {row["id"] for row in self.traced} | {row["id"] for row in self.matrix["extra"]}
        self.assertEqual(set(self.matrix["rows"]), ids)

    def test_a_requirement_added_without_a_row_fails(self) -> None:
        traced = [*copy.deepcopy(self.traced), {**self.traced[0], "id": "SBM-NEW"}]
        self.assertIn("SBM-NEW: no row of the coverage matrix", self.errors(self.matrix, traced))

    def test_a_row_that_is_no_requirement_fails(self) -> None:
        matrix = self.changed()
        matrix["rows"]["SBM-GONE"] = copy.deepcopy(matrix["rows"]["SBM-NET"])
        self.assertTrue(any(e.startswith("SBM-GONE: not a requirement") for e in self.errors(matrix)))

    def test_a_cell_without_evidence_or_with_an_unknown_status_fails(self) -> None:
        matrix = self.changed()
        matrix["rows"]["SBM-NET"]["impl-a"] = ["covered", " "]
        matrix["rows"]["SBM-WS"]["impl-b"] = ["matched", "{488}: matches"]
        del matrix["rows"]["SBM-KB"]["bank"]
        errors = self.errors(matrix)
        self.assertIn("SBM-NET: impl-a: no evidence or reason", errors)
        self.assertIn("SBM-WS: impl-b: unknown status 'matched'", errors)
        self.assertIn("SBM-KB: no cell for bank", errors)

    def test_a_planned_source_never_covers_and_a_recorded_source_is_never_planned(self) -> None:
        matrix = self.changed()
        matrix["rows"]["SBM-NET"]["bank"] = ["covered", "#641"]
        matrix["rows"]["SBM-WS"]["impl-a"] = ["planned", "#645"]
        errors = self.errors(matrix)
        self.assertIn("SBM-NET: bank: a planned source cannot cover a requirement until its record exists",
                      errors)
        self.assertIn("SBM-WS: impl-a: a source with a record is not planned", errors)

    def test_no_planned_source_is_shown_as_covering(self) -> None:
        planned = [s["id"] for s in self.matrix["sources"] if s["planned"]]
        for name, row in self.matrix["rows"].items():
            for source in planned:
                self.assertIn(row[source][0], ("planned", "none", "n/a"), (name, source))

    def test_every_gap_of_the_crr3_benchmark_names_the_issue_that_closes_it(self) -> None:
        for name in coverage.GAPS_488:
            self.assertTrue(self.matrix["gaps"][name]["closed_by"], name)
        matrix = self.changed()
        del matrix["gaps"]["VEGA-RW"]
        matrix["gaps"]["CSR-RHO"]["closed_by"] = []
        errors = self.errors(matrix)
        self.assertTrue(any(e.startswith("VEGA-RW: the gap of #488") for e in errors), errors)
        self.assertIn("CSR-RHO: a gap names the issues that close it or the reason it stays open", errors)

    def test_an_input_rule_names_tests_and_functions_that_exist(self) -> None:
        matrix = self.changed()
        matrix["extra"][0]["tests"] = ["tests/test_reference.py::test_that_does_not_exist"]
        matrix["extra"][0]["reference"] = ["no_such_function"]
        errors = self.errors(matrix)
        name = matrix["extra"][0]["id"]
        self.assertIn(f"{name}: no test tests/test_reference.py::test_that_does_not_exist", errors)
        self.assertIn(f"{name}: no reference function no_such_function", errors)

    def test_the_independent_evidence_today_is_three_implementations_the_analytical_and_the_eba_portfolios(
            self) -> None:
        recorded = [s["id"] for s in self.matrix["sources"] if s["independent"] and not s["planned"]]
        self.assertEqual(recorded, ["impl-a", "impl-b", "analytical", "impl-c", "official"])
        mine = [s["id"] for s in self.matrix["sources"] if not s["independent"]]
        self.assertEqual(mine, list(coverage.DERIVED))

    def test_a_benchmarking_distribution_never_covers_a_requirement(self) -> None:
        # #657: the banks' results are a range, not an expected value, so the most they give is partial
        statuses = {row["official"][0] for row in self.matrix["rows"].values()}
        self.assertNotIn(coverage.COVERED, statuses)


if __name__ == "__main__":
    unittest.main()
