# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The adapter of the AGPL-licensed implementation (#648, tools/benchmark_python_agpl.py).

The adapter translates the neutral case into the implementation's documented
JSON input and reads its results back in the levels of the case. These tests
build a small synthetic case and check the translation, the rows it cannot
carry and the reading of the results, without the implementation: they never
import it and need no package outside the standard library.
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))
import benchmark_python_agpl as adapter  # noqa: E402
import compare_benchmark  # noqa: E402

DELTA = [
    ["id", "risk_class", "bucket", "qualifier", "sub_type", "tenor", "sensitivity"],
    ["D1", "GIRR", "EUR", "ESTR", "YIELD", "5.0", "-12000000.0"],
    ["D2", "GIRR", "EUR", "HICP", "INFLATION", "", "400000.0"],
    ["D3", "GIRR", "USD", "EUR", "XCCY", "", "1000000.0"],
    ["D4", "CSR_NS", "10A", "BANK_A", "BOND", "3.0", "50000.0"],
    ["D5", "CSR_NS", "10B", "BANK_B", "CDS", "1.0", "-20000.0"],
    ["D6", "CSR_SEC_NCTP", "1", "RMBS_A", "BOND", "5.0", "10000.0"],
    ["D7", "CSR_SEC_CTP", "4", "ITRAXX", "CDS", "5.0", "15000.0"],
    ["D8", "EQ", "8", "EQ_A", "REPO", "", "30000.0"],
    ["D9", "COM", "3", "POWER_DE", "EEX", "0.25", "200000.0"],
    ["D10", "COM", "3A", "EUA", "ICE_ENDEX", "1.0", "100000.0"],
    ["D11", "FX", "USD", "", "", "", "250000.0"],
    ["D12", "GIRR", "EUR", "ESTR", "YIELD", "7.0", "1.0"],
    ["D13", "XX", "1", "", "", "", "1.0"],
]
VEGA = [
    ["id", "risk_class", "bucket", "qualifier", "sub_type", "option_maturity",
     "underlying_maturity", "sensitivity"],
    ["V1", "GIRR", "EUR", "", "", "1.0", "5.0", "400000.0"],
    ["V2", "FX", "GBP", "GBP", "", "0.5", "", "-80000.0"],
    ["V3", "EQ", "8", "EQ_A", "", "3.0", "", "5000.0"],
    ["V4", "COM", "3", "POWER_DE", "", "1.0", "", "7000.0"],
]
CURVATURE = [
    ["id", "risk_class", "bucket", "qualifier", "sub_type", "cvr_up", "cvr_down",
     "references_reporting_ccy"],
    ["C1", "GIRR", "EUR", "", "", "-50000.0", "30000.0", "FALSE"],
    ["C2", "CSR_SEC_NCTP", "25", "", "", "1000.0", "-500.0", "FALSE"],
]
DRC = [
    ["id", "obligor", "bucket", "credit_quality", "seniority", "notional", "market_value",
     "maturity", "lgd"],
    ["J1", "ITALY", "SOV", "ZERO_RW", "SENIOR", "10000000.0", "9800000.0", "5.0", ""],
    ["J2", "BANK_A", "CORP", "CQS2", "NON_SENIOR", "-1500000.0", "-1450000.0", "0.5", ""],
    ["J3", "REGION_X", "LGM", "CQS1", "COVERED", "2000000.0", "2010000.0", "", "0.4"],
    ["J4", "ODD", "CORP", "AA", "SENIOR", "1.0", "1.0", "1.0", ""],
]
DRC_SEC = [
    ["id", "portfolio", "pool", "tranche", "bucket", "product", "risk_weight", "credit_quality",
     "market_value", "maturity", "cash"],
    ["S1", "NCTP", "POOL_A", "A", "RMBS_EUROPE", "TRANCHED", "0.2", "", "5000000.0", "5.0", "Y"],
    ["S2", "CTP", "ITRAXX_S40", "3-6%", "ITRAXX_EU", "TRANCHED", "0.6", "", "3000000.0", "5.0", "N"],
    ["S3", "CTP", "ITRAXX_S40", "", "ITRAXX_EU", "NON_TRANCHED", "", "CQS3", "-4000000.0", "5.0",
     "N"],
    ["S4", "NCTP", "POOL_B", "", "RMBS_EUROPE", "NON_TRANCHED", "", "CQS1", "1.0", "1.0", "N"],
]
RRAO_ROWS = [
    ["id", "category", "gross_notional"],
    ["R1", "EXOTIC", "5000000.0"],
    ["R2", "OTHER", "20000000.0"],
    ["R3", "BERMUDAN", "1000000.0"],
]


def csr_params() -> list[list[str]]:
    """CSR buckets 1-20 with 10A and 10B: IG up to 10, HY after; groups of three."""
    rows = []
    labels = [str(b) for b in range(1, 21) if b != 10] + ["10A", "10B"]
    for label in labels:
        number = 10 if label.startswith("10") else int(label)
        rows.append(["csr_buckets", f"{label}.rating", "IG" if number <= 10 else "HY"])
        rows.append(["csr_buckets", f"{label}.group", str(number % 3)])
    for a in ("IG", "HY"):
        for b in ("IG", "HY"):
            rows.append(["csr_rating", f"{a}|{b}", "1.0" if a == b else "0.5"])
    for g in "012":
        for h in "012":
            rows.append(["csr_sector", f"{g}|{h}", "1.0" if g == h else "0.25"])
    return rows


PARAMS = [
    ["table", "key", "value"],
    ["settings", "reporting_ccy", "EUR"],
    ["settings", "girr_specified_on", "TRUE"],
    ["settings", "fx_specified_on", "TRUE"],
    ["settings", "fx_curv_divisor_on", "FALSE"],
    ["settings", "fx_curv_divisor_all_on", "FALSE"],
    ["girr_gamma_pairs", "DKK|EUR", "0.8"],
    ["fx_rw_pairs", "DKK|EUR.0", "RW"],
    ["fx_rw_pairs", "DKK|EUR.1", "0.0225"],
    ["drc_seniority", "SENIOR.1", "0.75"],
    ["drc_seniority", "NON_SENIOR.1", "1.0"],
    ["drc_seniority", "EQUITY.1", "1.0"],
    ["drc_seniority", "COVERED.1", "0.25"],
    ["drc", "MIN_MATURITY", "0.25"],
    ["drc", "MAX_MATURITY", "1.0"],
    ["drc_sec", "RW_FACTOR", "0.08"],
    ["rrao_rw", "EXOTIC", "0.01"],
    ["rrao_rw", "OTHER", "0.001"],
    ["rrao_rw", "BERMUDAN", "0.001"],
    ["rrao_multiplier", "EXOTIC", "1.0"],
    ["rrao_multiplier", "OTHER", "1.0"],
    ["rrao_multiplier", "BERMUDAN", "0.0"],
    *csr_params(),
]


def write(path: Path, rows: list[list[str]]) -> None:
    with path.open("w", newline="", encoding="utf-8") as handle:
        csv.writer(handle, lineterminator="\n").writerows(rows)


class AgplAdapterTest(unittest.TestCase):
    tmp: tempfile.TemporaryDirectory[str]
    case: Path
    out: Path
    info: dict[str, Any]
    document: dict[str, Any]
    by_id: dict[str, dict[str, Any]]

    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = tempfile.TemporaryDirectory()
        cls.case = Path(cls.tmp.name) / "case"
        cls.case.mkdir()
        for name, rows in (("delta.csv", DELTA), ("vega.csv", VEGA), ("curvature.csv", CURVATURE),
                           ("drc.csv", DRC), ("drc_sec.csv", DRC_SEC), ("rrao.csv", RRAO_ROWS),
                           ("params.csv", PARAMS)):
            write(cls.case / name, rows)
        cls.out = Path(cls.tmp.name) / "out"
        cls.info = adapter.write_inputs(cls.case, cls.out)
        cls.document = json.loads((cls.out / "inputs" / "case.json").read_text(encoding="utf-8"))
        cls.by_id = {}
        for table, data in cls.document["_sensitivities"].items():
            for values in data["data"]:
                cls.by_id[values[0]] = dict(zip(data["columns"], values))

    @classmethod
    def tearDownClass(cls) -> None:
        cls.tmp.cleanup()

    # -- the input file --------------------------------------------------------

    def test_the_input_file_follows_its_documented_format(self) -> None:
        parameters = self.document["_parameters"]
        self.assertEqual(parameters["FNetFormatVersion"], "3.3")
        self.assertEqual((parameters["Regulator"], parameters["ReportingCcy"]), ("EU-EBA", "EUR"))
        for table, data in self.document["_sensitivities"].items():
            self.assertEqual(data["columns"], adapter.COMMON + adapter.FIELDS[table])
            self.assertEqual(set(data["dtypes"]), set(data["columns"]))
            self.assertTrue(all(len(values) == len(data["columns"]) for values in data["data"]))
            self.assertEqual(self.info["rows"][table], len(data["data"]))
            self.assertTrue(all(row[3] == table for row in data["data"]))

    def test_every_case_row_is_carried_or_listed_with_its_reason(self) -> None:
        ids = [row[0] for rows in (DELTA, VEGA, CURVATURE, DRC, DRC_SEC, RRAO_ROWS)
               for row in rows[1:]]
        listed = {item.split(":")[0]: item for item in self.info["not_carried"]}
        self.assertEqual(sorted(set(self.by_id) | set(listed)), sorted(ids))
        self.assertFalse(set(self.by_id) & set(listed))
        self.assertIn("is not one of its vertices", listed["D12"])  # 7 years: no silent zero
        self.assertIn("risk class XX (not mapped)", listed["D13"])
        self.assertIn("outside its input", listed["J4"])  # a rating it does not know
        self.assertIn("NCTP NON_TRANCHED", listed["S4"])
        self.assertIn("multiplier of 0", listed["R3"])

    def test_girr_inflation_and_basis_are_one_factor_per_currency(self) -> None:
        yield_row, inflation, basis = self.by_id["D1"], self.by_id["D2"], self.by_id["D3"]
        self.assertEqual((yield_row["CurveType"], yield_row["Curve"], yield_row["Tenor"]),
                         ("IR", "ESTR", "5"))
        self.assertEqual((inflation["CurveType"], inflation["Curve"], inflation["Tenor"]),
                         ("INFL", "EUR", ""))
        self.assertEqual((basis["CurveType"], basis["Curve"], basis["Tenor"]), ("XCCY", "EUR", ""))
        vega = self.by_id["V1"]
        self.assertEqual((vega["OptionMaturity"], vega["UnderlyingResidualMaturity"]), ("1", "5"))

    def test_buckets_10a_10b_3a_and_3b_are_its_sub_buckets(self) -> None:
        self.assertEqual((self.by_id["D4"]["Bucket"], self.by_id["D4"]["SubBucket"]), ("10", "a"))
        self.assertEqual((self.by_id["D5"]["Bucket"], self.by_id["D5"]["SubBucket"]), ("10", "b"))
        self.assertEqual((self.by_id["D9"]["Bucket"], self.by_id["D9"]["SubBucket"]), ("3", ""))
        self.assertEqual((self.by_id["D10"]["Bucket"], self.by_id["D10"]["SubBucket"]), ("3", "a"))
        self.assertEqual(self.info["buckets"]["MS_CMDelta|3"], ["3", "3A"])
        self.assertEqual(self.info["buckets"]["MS_CRDelta|10"], ["10A", "10B"])
        # each measure keeps its own: the commodity vega row is in bucket 3 alone
        self.assertEqual(self.info["buckets"]["MS_CMVega|3"], ["3"])

    def test_other_classes_use_the_values_its_code_accepts(self) -> None:
        self.assertEqual((self.by_id["D4"]["CreditName"], self.by_id["D4"]["CurveType"],
                          self.by_id["D4"]["Tenor"]), ("BANK_A", "BOND", "3"))
        self.assertEqual((self.by_id["D6"]["Underlier"], self.by_id["D6"]["RiskClass"]),
                         ("RMBS_A", "MS_CSDelta"))
        self.assertEqual(self.by_id["D7"]["RiskClass"], "MS_CCDelta")
        self.assertEqual(self.by_id["D8"]["SpotRepo"], "Repo")
        self.assertEqual((self.by_id["D9"]["DeliveryLocation"], self.by_id["D9"]["Tenor"]),
                         ("EEX", "0.25"))
        self.assertEqual(self.by_id["D11"]["Bucket"], "USD")
        self.assertEqual(self.by_id["V2"]["Bucket"], "GBPEUR")  # a vega bucket is a pair
        self.assertEqual(self.by_id["V3"]["EquityName"], "EQ_A")

    def test_curvature_rows_carry_the_case_cvr(self) -> None:
        self.assertEqual((self.by_id["C1"]["CVR+"], self.by_id["C1"]["CVR-"]), (-50000.0, 30000.0))
        self.assertEqual(self.by_id["C2"]["RiskClass"], "MS_CSCurvature")

    def test_drc_rows_carry_the_gross_jtd_and_a_maturity_date(self) -> None:
        italy, bank, region = self.by_id["J1"], self.by_id["J2"], self.by_id["J3"]
        self.assertEqual((italy["Bucket"], italy["Rating"], italy["Seniority"]),
                         ("Sovereign", "ZERO_RW", "SENIOR"))
        self.assertAlmostEqual(italy["JTD"], 0.75 * 10000000.0 - 200000.0)
        self.assertEqual(italy["MaturityDate"], (adapter.COB + dt.timedelta(days=1825)).isoformat())
        self.assertEqual((bank["Seniority"], bank["Bucket"]), ("NON-SENIOR", "Corporate"))
        # 0.5 years is 182.5 days; 182 days weigh less, so the JTD makes up the difference
        self.assertAlmostEqual(bank["JTD"] * (182 / 365), -1450000.0 * 0.5)
        # a blank maturity is one year; an LGD override replaces the seniority's
        self.assertEqual(region["MaturityDate"], (adapter.COB + dt.timedelta(days=365)).isoformat())
        self.assertAlmostEqual(region["JTD"], 0.4 * 2000000.0 + 10000.0)
        self.assertEqual(region["Bucket"], "Municipal")

    def test_gross_jtd_floors_a_long_and_caps_a_short(self) -> None:
        self.assertEqual(adapter.gross_jtd(100.0, 10.0, 0.75), 0.0)
        self.assertEqual(adapter.gross_jtd(-100.0, -10.0, 0.75), 0.0)
        self.assertAlmostEqual(adapter.gross_jtd(100.0, 99.0, 0.75), 74.0)

    def test_securitization_rows_carry_their_weight(self) -> None:
        nctp, tranche, index = self.by_id["S1"], self.by_id["S2"], self.by_id["S3"]
        self.assertEqual((nctp["RiskClass"], nctp["Issuer/Tranche"]), ("MD_CS_DRC", "POOL_A|A"))
        self.assertAlmostEqual(nctp["RiskWeight"], 0.08 * 0.2)
        self.assertEqual(nctp["JTD"], 5000000.0)
        self.assertEqual((tranche["ExposureType"], tranche["Series"], tranche["Rating"]),
                         ("CDSIndexTranche", "ITRAXX_S40", None))
        self.assertAlmostEqual(tranche["RiskWeight"], 0.08 * 0.6)
        self.assertEqual((index["ExposureType"], index["Rating"], index["RiskWeight"]),
                         ("CDSIndex", "CQS3", None))

    def test_rrao_rows_are_exotic_or_not(self) -> None:
        self.assertEqual((self.by_id["R1"]["Bucket"], self.by_id["R2"]["Bucket"]),
                         ("Exotic", "Non-Exotic"))
        self.assertEqual(self.by_id["R2"]["NotionalAmount"], 20000000.0)

    def test_unsupported_settings_are_listed(self) -> None:
        self.assertEqual(self.info["unsupported_settings"], [])
        listed = adapter.unsupported_settings({"girr_specified_on": "FALSE",
                                               "fx_specified_on": "TRUE",
                                               "fx_curv_divisor_on": "TRUE"})
        self.assertEqual(len(listed), 2)
        self.assertTrue(listed[1].startswith("FX curvature divisor"))

    # -- --diagnostic ----------------------------------------------------------

    def test_diagnostic_gamma_is_rating_times_sector(self) -> None:
        params = adapter.read_params(self.case)
        gamma = adapter.csr_gamma(params)
        self.assertEqual(sorted(gamma, key=int), [str(b) for b in range(1, 21)])
        self.assertEqual(gamma["1"]["1"], 0.0)
        self.assertEqual(gamma["1"]["19"], gamma["19"]["1"])
        self.assertAlmostEqual(gamma["1"]["19"], 0.5 * 1.0)  # IG with HY, both in group 1
        self.assertAlmostEqual(gamma["1"]["2"], 1.0 * 0.25)
        self.assertAlmostEqual(gamma["10"]["11"], 0.5 * 0.25)  # its 10 is the case's 10A
        params["csr_buckets"]["10B.group"] = "2"
        with self.assertRaises(ValueError):
            adapter.csr_gamma(params)

    def test_diagnostic_erm2_follows_my_parameters(self) -> None:
        erm = adapter.erm2(adapter.read_params(self.case), "EUR")
        self.assertEqual(erm, {"girr_currencies": ["DKK"], "girr_gamma": 0.8,
                               "fx_weights": {"DKK": 0.0225}})
        # the GIRR γ with the euro holds whatever the reporting currency; FX follows it
        self.assertEqual(adapter.erm2(adapter.read_params(self.case), "USD"),
                         {"girr_currencies": ["DKK"], "girr_gamma": 0.8, "fx_weights": {}})

    # -- the results -----------------------------------------------------------

    def test_results_go_back_to_the_case_buckets(self) -> None:
        held = {"MS_CMDelta|3": ["3", "3A", "3B"], "MS_CMVega|3": ["3"], "MS_CRDelta|1": ["1"]}
        self.assertEqual(adapter.case_bucket("COM", "DELTA", "3", held, "EUR"), "3+3A+3B")
        self.assertEqual(adapter.case_bucket("COM", "VEGA", "3", held, "EUR"), "3")
        self.assertEqual(adapter.case_bucket("CSR_NS", "DELTA", "1", held, "EUR"), "1")
        self.assertEqual(adapter.case_bucket("FX", "VEGA", "GBPEUR", held, "EUR"), "GBP")

    def test_results_are_read_by_the_comparison_without_change(self) -> None:
        capitals = [{"RiskClass": "MS_CMDelta", "Correlation": name, "Capital": 10.0 + i}
                    for i, name in enumerate(("Low", "Medium", "High"))]
        buckets = [{"Bucket": "3", "Correlation": "Medium", "Kb": 4.0, "Sb": -2.0},
                   {"Bucket": "3", "Correlation": "Low", "Kb": 3.0, "Sb": -2.0,
                    "Direction": "Down"}]
        rows = adapter.sbm_results("COM", "DELTA", capitals, buckets, {"3": 2},
                                   {"MS_CMDelta|3": ["3", "3A"]}, "EUR")
        obligors = [{"Bucket": "Corporate", "Name": "A", "Rating": "CQS2", "NetJTDLong": 5.0,
                     "NetJTDShort": 0.0, "RiskWeight": 0.03},
                    {"Bucket": "Corporate", "Name": "A", "Rating": "CQS3", "NetJTDLong": 0.0,
                     "NetJTDShort": -1.0, "RiskWeight": 0.06}]
        drc = [{"Bucket": "Corporate", "NetJTDLong": 5.0, "NetJTDShort": -1.0,
                "HedgeBenefitRatio": 5 / 6, "WeightedNetJTDLong": 0.15,
                "WeightedNetJTDShort": -0.06, "Capital": 0.1}]
        rows += adapter.drc_results(obligors, drc)
        rows += adapter.summary_results({"MD_CR_DRC": 0.1, "MR_RRAO": 2.0})
        path = self.out / "results.csv"
        adapter.write_csv(path, adapter.RESULT_COLUMNS, rows)
        results = compare_benchmark.read_results(path)  # raises on a duplicate key
        self.assertEqual(results[("risk_class", "COM", "DELTA", "HIGH", "", "", "capital")][0],
                         "12.0")
        self.assertEqual(results[("bucket", "COM", "DELTA", "LOW", "3+3A", "", "K_b")],
                         ("3.0", "DOWN"))
        self.assertEqual(results[("bucket", "COM", "DELTA", "MEDIUM", "3+3A", "", "risk_factors")][0],
                         "2.0")
        self.assertEqual(results[("drc_obligor", "", "", "", "CORP", "A|CQS3", "net_short_jtd")][0],
                         "1.0")
        self.assertEqual(results[("drc_bucket", "", "", "", "CORP", "", "weighted_short")][0],
                         "0.06")
        self.assertEqual(results[("summary", "", "", "", "", "", "RRAO")][0], "2.0")
        self.assertEqual(results[("summary", "", "", "", "", "", "DRC_NONSEC")][0], "0.1")

    def test_observed_reads_a_calculator_without_changing_it(self) -> None:
        class Frame(list[dict[str, Any]]):
            def to_dict(self, orient: str) -> list[dict[str, Any]]:
                return [dict(item) for item in self]

        class Calculator:
            def getBucketCalculator(self, risk_class: str, bucket: str) -> Any:
                return lambda name, label, frame: [{"Bucket": label, "Kb": float(len(frame))}]

            def applyRiskWeights(self, risk_class: str, frame: Frame) -> Frame:
                return Frame({**item, "RiskWeight": 0.5} for item in frame)

            def calcRiskClassCapital(self, risk_class: str, frame: Frame) -> list[dict[str, Any]]:
                weighted = self.applyRiskWeights(risk_class, frame)
                result: list[dict[str, Any]] = self.getBucketCalculator(risk_class, "1")(
                    risk_class, "1", weighted)
                return result

        calculator = Calculator()
        seen = adapter.Observed(calculator)
        result = calculator.calcRiskClassCapital("X", Frame([{"a": 1}, {"a": 2}]))
        self.assertEqual(result, [{"Bucket": "1", "Kb": 2.0}])
        self.assertEqual(seen.buckets, result)
        self.assertEqual(seen.factors, {"1": 2})
        self.assertEqual(seen.weighted, [{"a": 1, "RiskWeight": 0.5}, {"a": 2, "RiskWeight": 0.5}])

    def test_the_adapter_never_imports_the_implementation_on_its_own(self) -> None:
        # A fresh interpreter: other tests of the run may have imported pandas.
        probe = ("import sys; sys.path.insert(0, sys.argv[1]); import benchmark_python_agpl; "
                 "names = ('FNetF', 'FRTBCalculator', 'FRTBConfig', 'SA_SBM_Calc', 'pandas'); "
                 "print(sorted(set(names) & set(sys.modules)))")
        found = subprocess.run([sys.executable, "-c", probe, str(ROOT / "tools")], check=True,
                               capture_output=True, text=True).stdout.strip()
        self.assertEqual(found, "[]")


if __name__ == "__main__":
    unittest.main()
