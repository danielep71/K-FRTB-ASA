# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The runner of the EBA SBM validation portfolios (#657, tools/eba_validation_portfolios.py).

The tool reads a local copy of Annex 10 of the benchmarking ITS and of the EBA
report; neither is committed. These tests build a small synthetic annex and
report in the same layout, with values of mine, and check the translation of
every form of risk factor, the rows left out, the reading of the report and
the statuses, which never say pass.
"""

from __future__ import annotations

import csv
import json
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

import openpyxl

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(ROOT / "tests"))
import eba_validation_portfolios as eba  # noqa: E402
import frtb_reference as ref  # noqa: E402

# Instrument rows in the layout of the annex: instrument, risk factor, bucket, identifier,
# identifier 2, credit quality, sensitivity
INSTRUMENTS: list[tuple[Any, ...]] = [
    ("S_T_g1#", "GIRR_D_05.00", "USD", "OIS", None, None, 1000),
    ("S_T_g2#", "GIRR_D_INF", "USD", "US", None, None, 500),
    ("S_T_g3#", "GIRR_D_CRO_EUR", "USD", None, None, None, -300),
    ("S_T_g4#", "GIRR_V_01.00_05.00", "EUR", None, None, None, 40),
    ("S_T_g5#", "GIRR_V_03.00_INF", "USD", None, None, None, 30),
    ("S_T_g6#", "GIRR_V_03.00_CRO_USD", "EUR", None, None, None, 20),
    ("S_T_g7#", "GIRR_CU", "USD", None, None, None, -1000),
    ("S_T_g7#", "GIRR_CD", "USD", None, None, None, 1200),
    ("S_T_c1#", "CSR_NON_SEC_D_03.00_DEBT", 10, "ISSUER P", None, "CQS 1", 2000),
    ("S_T_c2#", "CSR_NON_SEC_D_01.00_CDS", 10, "ISSUER Q", None, "CQS 2", -1500),
    ("S_T_c3#", "CSR_NON_SEC_V_05.00", 4, "ISSUER R", None, "", 25),
    ("S_T_c4#", "CSR_NON_SEC_CU", 4, "ISSUER R", None, "", 300),
    ("S_T_c4#", "CSR_NON_SEC_CD", 4, "ISSUER R", None, "", -200),
    ("S_T_e1#", "EQ_D_SPOT", 8, "ISSUER S", None, "", 10000),
    ("S_T_e2#", "EQ_D_REPO", 8, "ISSUER S", None, "", 400),
    ("S_T_e3#", "EQ_V_01.00", 8, "ISSUER S", None, "", 90),
    ("S_T_m1#", "CM_D_0.00", 2, "BRENT", "LONDON", "", 700),
    ("S_T_m2#", "CM_V_1.00", 2, "BRENT", None, "", 15),
    ("S_T_f1#", "FX_D", "GBP", None, None, "", 5000),
    ("S_T_f2#", "FX_V_01.00", "EUR_CLP", None, None, None, 60),
    ("S_T_f3#", "FX_V_01.00", "AUD_JPY", None, None, None, 60),
    ("S_T_f4#", "FX_CU", "JPY", None, None, "", -400),
    ("S_T_f4#", "FX_CD", "JPY", None, None, "", 350),
    ("S_T_x1#", "XX_D_01.00", "EUR", None, None, None, 1),
]
PORTFOLIOS = [
    ("T001", "GIRR", "DELTA", "S_T_g1#"),
    ("T002", "GIRR", "ALL", "S_T_g1# S_T_g2# S_T_g3# S_T_g4# S_T_g5# S_T_g6# S_T_g7#"),
    ("T003", "CSR_NON_SEC", "ALL", "S_T_c1# S_T_c2# S_T_c3# S_T_c4# S_T_c4#"),
    ("T004", "EQ", "DELTA", "S_T_e1# S_T_e2#"),
    ("T005", "FX", "VEGA", "S_T_f2# S_T_f3#"),
    ("T006", "FX", "DELTA", "S_T_f1# S_T_z9#"),
    ("T007", "CM", "DELTA", "S_T_m1#"),
]


def write_annex(path: Path) -> None:
    """A workbook in the layout of Annex 10: tables from column B, a title above the header."""
    wb = openpyxl.Workbook()
    index = wb.create_sheet("Index", 0)
    index["B2"] = "ANNEX X - SBM Validation Portfolios"
    wb.remove(wb["Sheet"])
    ws = wb.create_sheet("Instruments")
    ws.append([None])
    ws.append([None, "Instrument", "Risk factor identifier", "Bucket", "Additional identifier",
               "Additional identifier2", "Credit quality category", "Risk sensitivity"])
    for row in INSTRUMENTS:
        ws.append([None, *row])
    ws = wb.create_sheet("Portfolios")
    ws.append([None])
    ws.append([None, "Portfolio", "Risk class", "Component", "Instruments"])
    for row in PORTFOLIOS:
        ws.append([None, *row])
    wb.save(path)


def report_line(portfolio: str, component: str, *numbers: str) -> str:
    return (f"C 120.02   G                  {portfolio} General interest rate risk (GIRR)   {component}   "
            f"High correlation scenario   " + "   ".join(numbers))


class TranslationTest(unittest.TestCase):
    tmp: tempfile.TemporaryDirectory[str]
    annex: eba.Annex

    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = tempfile.TemporaryDirectory()
        path = Path(cls.tmp.name) / "annex.xlsx"
        write_annex(path)
        cls.annex = eba.read_annex(path)

    @classmethod
    def tearDownClass(cls) -> None:
        cls.tmp.cleanup()

    def portfolio(self, name: str) -> eba.Portfolio:
        return next(p for p in self.annex.portfolios if p.name == name)

    def test_the_annex_is_read_from_column_b_and_an_instrument_counts_once(self) -> None:
        self.assertEqual(len(self.annex.portfolios), len(PORTFOLIOS))
        self.assertEqual(len(self.annex.instruments["S_T_g7#"]), 2)
        self.assertEqual(self.portfolio("T003").instruments, ("S_T_c1#", "S_T_c2#", "S_T_c3#", "S_T_c4#"))

    def test_every_girr_form_has_its_row(self) -> None:
        t = eba.translate(self.annex, self.portfolio("T002"))
        self.assertEqual(t.left_out, [])
        delta = [row[1:] for row in t.inputs["delta"]]
        self.assertEqual(delta, [["GIRR", "USD", "OIS", "YIELD", 5.0, 1000.0],
                                 ["GIRR", "USD", "US", "INFLATION", 0, 500.0],
                                 ["GIRR", "USD", "EUR", "XCCY", 0, -300.0]])
        vega = [row[1:] for row in t.inputs["vega"]]
        self.assertEqual(vega, [["GIRR", "EUR", None, None, 1.0, 5.0, 40.0],
                                ["GIRR", "USD", "INFLATION", "INFLATION", 3.0, None, 30.0],
                                ["GIRR", "EUR", "USD", "XCCY", 3.0, None, 20.0]])
        self.assertEqual([row[1:] for row in t.inputs["curvature"]],
                         [["GIRR", "USD", None, None, -1000.0, 1200.0, None]])

    def test_covered_bonds_take_the_sub_bucket_of_their_credit_quality(self) -> None:
        t = eba.translate(self.annex, self.portfolio("T003"))
        self.assertEqual([row[1:] for row in t.inputs["delta"]],
                         [["CSR_NS", "10A", "ISSUER P", "BOND", 3.0, 2000.0],
                          ["CSR_NS", "10B", "ISSUER Q", "CDS", 1.0, -1500.0]])
        self.assertEqual([row[1:] for row in t.inputs["curvature"]],
                         [["CSR_NS", "4", "ISSUER R", None, 300.0, -200.0, None]])

    def test_equity_commodity_and_fx_rows(self) -> None:
        self.assertEqual([row[1:] for row in eba.translate(self.annex, self.portfolio("T004")).inputs["delta"]],
                         [["EQ", "8", "ISSUER S", "SPOT", None, 10000.0], ["EQ", "8", "ISSUER S", "REPO", None, 400.0]])
        self.assertEqual([row[1:] for row in eba.translate(self.annex, self.portfolio("T007")).inputs["delta"]],
                         [["COM", "2", "BRENT", "LONDON", 0.0, 700.0]])
        fx_curvature = eba.translate_row(self.annex.instruments["S_T_f4#"][0])
        self.assertEqual(fx_curvature, ("curvature", ["FX", "JPY", "JPY", None, "UP"]))

    def test_fx_vega_of_a_pair_needs_the_reporting_currency(self) -> None:
        t = eba.translate(self.annex, self.portfolio("T005"))
        self.assertEqual([row[1:] for row in t.inputs["vega"]], [["FX", "CLP", "CLP", None, 1.0, None, 60.0]])
        self.assertEqual(len(t.left_out), 1)
        self.assertIn("AUD_JPY", t.left_out[0][2])

    def test_an_unknown_instrument_or_risk_factor_is_left_out_with_the_reason(self) -> None:
        t = eba.translate(self.annex, self.portfolio("T006"))
        self.assertEqual(t.left_out, [("S_T_z9#", "", "instrument not in the annex")])
        self.assertEqual(eba.translate_row(self.annex.instruments["S_T_x1#"][0]), "unknown risk factor XX_D_01.00")


class ReportTest(unittest.TestCase):
    def test_a_row_is_read_with_or_without_the_coefficient_of_variation(self) -> None:
        text = "\n".join([
            report_line("G000", "Delta risk", "361", "380", "363", "6", "0", "1.65%", "10",
                        "361", "361", "361", "361", "362", "380", "380", "98,696", "-197,032", "197,753", "0%"),
            report_line("G031", "Delta risk", "0", "0", "0", "0", "0", "9",
                        "0", "0", "0", "0", "0", "0", "0", "0", "0", "0"),
            report_line("G099", "Vega risk", "1,048", "4,925", "2,315", "1,749", "3", "75.56%", "8",
                        "1,048", "1,048", "1,048", "1,783", "4,573", "4,925", "4,925", "1", "2", "3", "63%"),
        ])
        out = eba.read_report(text)
        self.assertEqual(out[("G000", "DELTA")], eba.Published(361, 361, 361, 361, 361, 362, 380, 380, 380, 10))
        self.assertEqual(out[("G031", "DELTA")], eba.Published(0, 0, 0, 0, 0, 0, 0, 0, 0, 9))
        self.assertEqual(out[("G099", "VEGA")], eba.Published(1048, 1048, 1048, 1048, 1783, 4573, 4925, 4925, 4925, 8))

    def test_a_portfolio_with_a_variant_label_keeps_it(self) -> None:
        text = report_line("N104(CRR2/DA)", "Curvature risk", "0", "247", "220", "82", "0", "37.50%", "10",
                           "0", "0", "247", "247", "247", "247", "247", "1", "2", "3", "0%")
        self.assertEqual(list(eba.read_report(text)), [("N104(CRR2/DA)", "CURVATURE")])

    def test_rows_of_the_earlier_exercise_and_empty_rows_are_skipped(self) -> None:
        text = "\n".join([
            report_line("G035", "Vega risk", "700", "700", "700", "0", "0", "0.00%", "10",
                        "700", "700", "700", "700", "700", "700", "700", "1", "2", "3", "0%"),
            report_line("35", "Vega risk", "600", "600", "600", "0", "0", "0.00%", "6",
                        "600", "600", "600", "600", "600", "600", "600", "1", "2", "3", "0%"),
            report_line("G041", "Vega risk", "3"),
        ])
        self.assertEqual(list(eba.read_report(text)), [("G035", "VEGA")])


class StatusTest(unittest.TestCase):
    PUB = eba.Published(minimum=100, p5=100, p10=105, p25=110, median=120, p75=130, p90=150, p95=150,
                        maximum=200, observations=10)

    def test_the_statuses_never_say_pass(self) -> None:
        cases = [(120.4, False, "AT_MEDIAN"), (111, False, "IN_IQR"), (199, False, "IN_RANGE"),
                 (250, False, "OUTSIDE"), (120, True, "INCOMPLETE"), (None, False, "INCOMPLETE")]
        for value, incomplete, status in cases:
            with self.subTest(value=value):
                self.assertEqual(eba.classify(value, self.PUB, incomplete), status)
        self.assertEqual(eba.classify(120, None, False), "NOT_PUBLISHED")
        self.assertNotIn("PASS", {status for *_, status in cases})

    def test_a_result_off_the_median_names_the_statistics_it_equals(self) -> None:
        self.assertEqual(self.PUB.matches(110.3), "p25")
        self.assertEqual(self.PUB.matches(100), "min p5")
        self.assertEqual(self.PUB.matches(149.6), "p90 p95")
        self.assertEqual(self.PUB.matches(140), "")


class RunTest(unittest.TestCase):
    def test_the_run_writes_results_left_out_rows_and_run_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            annex = folder / "annex.xlsx"
            write_annex(annex)
            parsed = eba.read_annex(annex)
            t001 = next(p for p in parsed.portfolios if p.name == "T001")
            p = ref.params_from_workbook(openpyxl.load_workbook(eba.TEMPLATE, data_only=True))
            value = float(ref.run(p, eba.translate(parsed, t001).inputs)["capital"][("GIRR", "DELTA", "HIGH")])
            median = f"{value:,.0f}"
            report = folder / "report.txt"
            report.write_text(report_line("T001", "Delta risk", median, median, median, "0", "0", "0.00%", "10",
                                          *[median] * 7, "1", "2", "3", "0%") + "\n", encoding="utf-8")
            out = folder / "out"
            self.assertEqual(eba.main([str(annex), str(report), str(out)]), 0)
            with (out / "results.csv").open(newline="", encoding="utf-8") as handle:
                rows = list(csv.DictReader(handle))
            first = rows[0]
            self.assertEqual((first["portfolio"], first["component"], first["status"]), ("T001", "DELTA", "AT_MEDIAN"))
            self.assertEqual(first["matches"], "min p5 p10 p25 median p75 p90 p95 max")
            self.assertEqual({row["status"] for row in rows if row["portfolio"] != "T001"}, {"NOT_PUBLISHED"})
            self.assertEqual(len([row for row in rows if row["portfolio"] == "T002"]), 3)
            with (out / "left_out.csv").open(newline="", encoding="utf-8") as handle:
                left = list(csv.DictReader(handle))
            self.assertEqual({row["portfolio"] for row in left}, {"T005", "T006"})
            info = json.loads((out / "run.json").read_text(encoding="utf-8"))
            self.assertEqual(info["annex"]["known_as"], "unknown version")
            self.assertEqual(info["portfolios"], len(PORTFOLIOS))
            self.assertEqual(info["summary"]["GIRR"], {"AT_MEDIAN": 1, "NOT_PUBLISHED": 3})

    def test_a_weight_of_the_exercise_date_changes_the_reference_only_where_asked(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            annex = folder / "annex.xlsx"
            write_annex(annex)
            parsed = eba.read_annex(annex)
            base = eba.run(parsed, {}, folder / "a")
            pair = eba.run(parsed, {}, folder / "b", fx_rw_pairs=[("GBP", 0.05)])
            fx = [(a["reference"], b["reference"]) for a, b in zip(base, pair) if a["portfolio"] == "T006"]
            self.assertAlmostEqual(fx[0][0], 5000 * 0.15 / 2 ** 0.5)
            self.assertAlmostEqual(fx[0][1], 5000 * 0.05)
            self.assertEqual([a["reference"] for a in base if a["portfolio"] != "T006"],
                             [b["reference"] for b in pair if b["portfolio"] != "T006"])


if __name__ == "__main__":
    unittest.main()
