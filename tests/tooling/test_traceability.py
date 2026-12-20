# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The traceability matrix names only what exists (#473).

The matrix of the repository must pass, and one deliberate defect of each kind
must fail: a name that does not exist, a row without its fields, a gap without
an issue, a parameter or an expected value that no row names, and a document
that no longer matches the matrix.
"""

from __future__ import annotations

import contextlib
import copy
import io
import json
import shutil
import sys
import tempfile
import unittest
import unittest.mock
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import test_catalogue as catalogue  # noqa: E402
import traceability  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]
TEST = "tests/test_reference.py::test_net"


def known(**changes: Any) -> dict[str, Any]:
    """A small set of existing names, in the shape of traceability.known_names."""
    names: dict[str, Any] = {
        "vba": {"CORE_SBM.AddRiskFactor"},
        "reference": {"delta_risk_factors"},
        "parameters": {
            "P_GIRR.RW": {"keys": ["0.25", "0.5"], "key_value": False},
            "P_General.GENERAL": {"keys": ["SBM_MULTIPLIER"], "key_value": True},
        },
        "tests": lambda path: {"test_net"} if path == "tests/test_reference.py" else set(),
        "expected": set(traceability.expected_items()),
    }
    names.update(changes)
    return names


def row(**changes: Any) -> dict[str, Any]:
    """A sound covered row that names every parameter and expected value of known()."""
    base: dict[str, Any] = {
        "id": "SBM-NET",
        "area": "Aggregation",
        "requirement": "Net the sensitivities to the same risk factor",
        "source": "CRR Article 325f(5)",
        "formula": "s_k = sum of the sensitivities to k",
        "mar": "MAR21.4(2)",
        "parameters": ["P_GIRR.RW", "P_General.GENERAL.SBM_MULTIPLIER"],
        "vba": ["CORE_SBM.AddRiskFactor"],
        "reference": ["delta_risk_factors"],
        "tests": [TEST],
        "expected": [*catalogue.SUMMARY, *(f"{risk_class}|{component}|*" for risk_class in catalogue.RISK_CLASS
                                           for component in catalogue.COMPONENT)],
        "status": "covered",
        "issue": None,
        "note": "",
    }
    base.update(changes)
    return base


def errors(*rows: Any, names: dict[str, Any] | None = None) -> list[str]:
    return traceability.validate(list(rows), known() if names is None else names)


class RepositoryMatrix(unittest.TestCase):
    def test_the_matrix_of_the_repository_is_sound(self) -> None:
        rows = traceability.load(ROOT)
        self.assertEqual(traceability.validate(rows, traceability.known_names(ROOT)), [])

    def test_the_document_matches_the_matrix(self) -> None:
        text = (ROOT / traceability.DOCUMENT).read_text(encoding="utf-8")
        self.assertEqual(text, traceability.render(traceability.load(ROOT)))

    def test_every_row_is_covered_or_names_an_issue(self) -> None:
        for item in traceability.load(ROOT):
            with self.subTest(item["id"]):
                if item["status"] == traceability.COVERED:
                    self.assertTrue(item["vba"] and item["reference"] and item["tests"])
                    self.assertIsNone(item["issue"])
                else:
                    self.assertIsInstance(item["issue"], int)

    def test_the_template_is_read_without_a_spreadsheet_library(self) -> None:
        tables = traceability.template_parameters(ROOT)
        self.assertEqual(tables["P_General.AGGREGATION"], {"keys": ["SBM_MULTIPLIER"], "key_value": True})
        self.assertFalse(tables["P_GIRR.GIRR_RW"]["key_value"])
        self.assertEqual(tables["P_GIRR.GIRR_RW"]["keys"][:3], ["0.25", "0.5", "1"])
        self.assertEqual({name.split(".")[0] for name in tables}, set(traceability.PARAMETER_SHEETS))

    def test_the_procedures_of_the_modules_are_found(self) -> None:
        procedures = traceability.vba_procedures(ROOT)
        self.assertIn("CORE_SBM.RunSBM", procedures)
        self.assertIn("CORE_DRC.IsAllowedEquityMaturity", procedures)
        self.assertNotIn("CORE_SBM.NoSuchProcedure", procedures)


class Names(unittest.TestCase):
    def test_a_sound_row_passes(self) -> None:
        self.assertEqual(errors(row()), [])

    def test_an_unknown_name_fails(self) -> None:
        cases = {
            "vba": ("CORE_SBM.Missing", "no VBA procedure CORE_SBM.Missing"),
            "reference": ("missing", "no reference function missing"),
            "tests": ("tests/test_reference.py::test_missing", "no test tests/test_reference.py::test_missing"),
            "expected": ("GIRR|DELTA|UP", "no expected value GIRR|DELTA|UP"),
            "parameters": ("P_GIRR.MISSING", "no parameter table P_GIRR.MISSING"),
        }
        for field, (name, message) in cases.items():
            with self.subTest(field):
                item = row()
                item[field] = [*item[field], name]
                self.assertEqual(errors(item), [f"SBM-NET: {message}"])

    def test_an_unknown_parameter_key_fails(self) -> None:
        item = row(parameters=["P_GIRR.RW", "P_General.GENERAL.SBM_MULTIPLIER", "P_GIRR.RW.99"])
        self.assertEqual(errors(item), ["SBM-NET: no key 99 in P_GIRR.RW"])

    def test_a_parameter_key_is_matched_without_case(self) -> None:
        item = row(parameters=["P_GIRR.RW", "P_General.GENERAL.sbm_multiplier"])
        self.assertEqual(errors(item), [])

    def test_a_test_outside_the_tests_folder_fails(self) -> None:
        names = known(tests=traceability.known_names(ROOT)["tests"])
        item = row(tests=["tools/traceability.py::validate"])
        self.assertEqual(errors(item, names=names), ["SBM-NET: no test tools/traceability.py::validate"])

    def test_a_scenario_wildcard_names_three_items(self) -> None:
        self.assertEqual(traceability.expand_expected("GIRR|DELTA|*"),
                         [f"GIRR|DELTA|{scenario}" for scenario in traceability.SCENARIOS])
        self.assertEqual(sorted(traceability.SCENARIOS), ["HIGH", "LOW", "MEDIUM"])
        self.assertEqual(traceability.expand_expected("TOTAL"), ["TOTAL"])


class Shape(unittest.TestCase):
    def test_a_missing_field_fails(self) -> None:
        item = row()
        del item["formula"]
        self.assertEqual(errors(item), ["SBM-NET: missing field formula"])

    def test_an_unknown_field_fails(self) -> None:
        self.assertEqual(errors(row(owner="me")), ["SBM-NET: unknown field owner"])

    def test_an_empty_source_fails(self) -> None:
        self.assertEqual(errors(row(source=" ")), ["SBM-NET: source is empty"])

    def test_a_list_field_must_be_a_list_of_texts(self) -> None:
        self.assertIn("SBM-NET: vba is not a list of texts", errors(row(vba="CORE_SBM.AddRiskFactor")))
        self.assertIn("SBM-NET: tests is not a list of texts", errors(row(tests=[TEST, ""])))

    def test_an_id_of_another_form_fails(self) -> None:
        self.assertEqual(errors(row(id="net sensitivity")), ["net sensitivity: the id is not of the form AREA-NAME"])

    def test_a_repeated_id_fails(self) -> None:
        self.assertEqual(errors(row(), row()), ["SBM-NET: the id is used twice"])

    def test_a_row_that_is_not_an_object_fails(self) -> None:
        self.assertEqual(errors("SBM-NET"), ["a row is not an object"])


class Status(unittest.TestCase):
    def test_an_unknown_status_fails(self) -> None:
        self.assertEqual(errors(row(status="done")), ["SBM-NET: unknown status 'done'"])

    def test_a_covered_row_needs_vba_reference_and_tests(self) -> None:
        for field in ("vba", "reference", "tests"):
            with self.subTest(field):
                self.assertEqual(errors(row(**{field: []})), [f"SBM-NET: covered, but {field} is empty"])

    def test_a_covered_row_names_no_issue(self) -> None:
        self.assertEqual(errors(row(issue=473)), ["SBM-NET: covered rows name no issue"])

    def test_a_gap_needs_its_issue(self) -> None:
        for status in (traceability.NO_VALUE, traceability.NOT_IMPLEMENTED):
            for issue in (None, 0, True, "473"):
                with self.subTest(status=status, issue=issue):
                    item = row(status=status, issue=issue, tests=[], reference=[])
                    self.assertEqual(errors(item), [f"SBM-NET: {status} needs the number of its open issue"])

    def test_a_gap_with_its_issue_passes(self) -> None:
        self.assertEqual(errors(row(status=traceability.NO_VALUE, issue=473, tests=[])), [])
        item = row(status=traceability.NOT_IMPLEMENTED, issue=473, vba=[], reference=[], tests=[])
        self.assertEqual(errors(item), [])

    def test_an_implemented_gap_names_its_procedure(self) -> None:
        item = row(status=traceability.NO_VALUE, issue=473, vba=[])
        self.assertEqual(errors(item), ["SBM-NET: no-independent-value, but vba is empty"])


class Coverage(unittest.TestCase):
    def test_a_parameter_table_no_row_names_fails(self) -> None:
        item = row(parameters=["P_General.GENERAL.SBM_MULTIPLIER"])
        self.assertEqual(errors(item), ["no row names the parameter table P_GIRR.RW"])

    def test_a_key_of_the_table_names_the_table(self) -> None:
        item = row(parameters=["P_GIRR.RW.0.25", "P_General.GENERAL"])
        self.assertEqual(errors(item), [])

    def test_a_code_value_parameter_no_row_names_fails(self) -> None:
        names = known()
        names["parameters"]["P_General.GENERAL"]["keys"].append("MARKET_RISK_MULTIPLIER")
        self.assertEqual(errors(row(), names=names),
                         ["no row names the parameter P_General.GENERAL.MARKET_RISK_MULTIPLIER"])

    def test_naming_a_code_value_table_names_all_its_keys(self) -> None:
        names = known()
        names["parameters"]["P_General.GENERAL"]["keys"].append("MARKET_RISK_MULTIPLIER")
        self.assertEqual(errors(row(parameters=["P_GIRR.RW", "P_General.GENERAL"]), names=names), [])

    def test_an_expected_value_no_row_names_fails(self) -> None:
        item = row()
        item["expected"].remove("TOTAL")
        self.assertEqual(errors(item), ["no row names the expected value TOTAL"])

    def test_coverage_waits_for_sound_rows(self) -> None:
        item = row(parameters=[], expected=[])
        del item["note"]
        self.assertEqual(errors(item), ["SBM-NET: missing field note"])


class Document(unittest.TestCase):
    def test_the_document_shows_the_issue_of_a_gap(self) -> None:
        text = traceability.render([row(status=traceability.NOT_IMPLEMENTED, issue=473, vba=[], tests=[])])
        self.assertIn("Not implemented (#473)", text)
        self.assertIn("1 rows: 0 covered, 0 no independent value, 1 not implemented", text)

    def test_a_pipe_in_a_cell_is_escaped(self) -> None:
        text = traceability.render([row()])
        self.assertIn("`GIRR\\|DELTA\\|*`", text)

    def run_main(self, change: Any = None, arguments: list[str] | None = None) -> tuple[int, str]:
        """main() on a copy of the files it reads, after an optional change of the matrix."""
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for name in (traceability.MATRIX, traceability.DOCUMENT, traceability.TEMPLATE,
                         traceability.REFERENCE, "tests/test_reference.py", "tests/test_vba_engine.py"):
                (root / name).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(ROOT / name, root / name)
            shutil.copytree(ROOT / traceability.MODULES, root / traceability.MODULES)
            if change is not None:
                data = json.loads((root / traceability.MATRIX).read_text(encoding="utf-8"))
                change(data)
                (root / traceability.MATRIX).write_text(json.dumps(data), encoding="utf-8")
            output = io.StringIO()
            with unittest.mock.patch.object(traceability, "ROOT", root), \
                    contextlib.redirect_stdout(output), contextlib.redirect_stderr(output):
                code = traceability.main(arguments or [])
            return code, output.getvalue()

    def test_main_passes_on_the_repository(self) -> None:
        code, output = self.run_main()
        self.assertEqual(code, 0, output)
        self.assertIn("PASS: traceability matrix", output)

    def test_main_fails_on_a_stale_document(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["requirements"][0]["requirement"] += " (changed)"

        code, output = self.run_main(change)
        self.assertEqual(code, 1)
        self.assertIn("does not match docs/traceability.json", output)

    def test_main_writes_the_document(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["requirements"][0]["requirement"] += " (changed)"

        code, output = self.run_main(change, ["--write"])
        self.assertEqual(code, 0, output)

    def test_main_fails_on_a_name_that_does_not_exist(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["requirements"][0]["vba"].append("CORE_SBM.NoSuchProcedure")

        code, output = self.run_main(change)
        self.assertEqual(code, 1)
        self.assertIn("no VBA procedure CORE_SBM.NoSuchProcedure", output)

    def test_main_fails_without_requirements(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["requirements"] = []

        code, output = self.run_main(change)
        self.assertEqual(code, 1)
        self.assertIn("no requirements", output)

    def test_main_rejects_another_argument(self) -> None:
        code, _ = self.run_main(arguments=["--fix"])
        self.assertEqual(code, 2)

    def test_the_sound_row_of_these_tests_is_not_changed_by_a_check(self) -> None:
        item = row()
        before = copy.deepcopy(item)
        errors(item)
        self.assertEqual(item, before)


if __name__ == "__main__":
    unittest.main()
