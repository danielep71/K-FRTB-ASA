# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The synthetic benchmark portfolio suite for the CRR3 validation (#649).

Each case is a small portfolio aimed at one provision or one interaction, so a
difference in one place does not hide another. tools/export_benchmark_case.py
writes a case as a neutral benchmark case (``--case ID`` or ``--suite``), and
#650 to #656 run it through every source of evidence. Every value is chosen by
me; none comes from a bank file or from another implementation's fixtures.

A case starts from the committed template with every input sheet empty, writes
its rows, then changes the parameters it names (``settings``). Its
``requirements`` are the rows of the validation coverage matrix
(docs/validation-coverage.json, #645) that it exercises, and its articles are
the sources those requirements have in the traceability and coverage matrices.
tests/test_benchmark_suite.py checks that every requirement has a case, that
every case exports, and that the VBA engine reconciles with the reference on it.
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

import acceptance_cases as acceptance

REPO_ROOT = Path(__file__).resolve().parents[1]
FIRST_COL = 3  # tables start in column C
FIRST_DATA_ROW = 6  # header in row 5
INPUT_SHEETS = ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO")

Row = list[Any]


def _sources() -> dict[str, str]:
    """The CRR source of every requirement, as the traceability and coverage matrices give it."""
    docs = REPO_ROOT / "docs"
    rows = json.loads((docs / "traceability.json").read_text(encoding="utf-8"))["requirements"]
    rows += json.loads((docs / "validation-coverage.json").read_text(encoding="utf-8"))["extra"]
    return {row["id"]: row["source"] for row in rows}


SOURCES = _sources()


@dataclass(frozen=True)
class Case:
    """One synthetic portfolio: its purpose, the requirements it tests and its rows."""

    id: str
    purpose: str
    requirements: tuple[str, ...]
    rows: dict[str, list[Row]]
    # (sheet, table tag, key, column, value): a parameter value the case changes
    settings: tuple[tuple[str, str, str, int, Any], ...] = ()
    # the issue that asked for the case, when it is not this suite's own
    source: str = ""
    # the rows the run must leave out, by ID: the case tests their rejection
    rejected: tuple[str, ...] = ()

    @property
    def articles(self) -> tuple[str, ...]:
        """The CRR articles the case tests: the sources of its requirements, in their order."""
        return tuple(dict.fromkeys(SOURCES[requirement] for requirement in self.requirements))


CASES: tuple[Case, ...] = (
    # ------------------------------------------------------------------
    # Aggregation of the sensitivities-based method
    # ------------------------------------------------------------------
    Case(
        "AGG-SINGLE-FACTOR",
        "One FX delta risk factor: the three scenarios give the same total, so the scenario "
        "reported on a tie is tested, with a most liquid pair",
        ("SBM-SCENARIOS", "SBM-SCENARIO-TOTAL", "SBM-LARGEST", "SBM-TIE", "FX-RISK-FACTORS",
         "FX-RW", "FX-SQRT2"),
        {"In_Delta": [["AG01", "FX", "USD", "USD", None, None, 2_000_000]]},
    ),
    Case(
        "AGG-NETTING-TO-ZERO",
        "Two GIRR rows of one risk factor that net to zero, beside an equity position: the net "
        "sensitivity, not the gross, is weighted",
        ("SBM-NET", "SBM-WS"),
        {"In_Delta": [["AG11", "GIRR", "EUR", "ESTR", "YIELD", 5, 3_000_000],
                      ["AG12", "GIRR", "EUR", "ESTR", "YIELD", 5, -3_000_000],
                      ["AG13", "EQ", 5, "RETAIL_N", "SPOT", None, 400_000]]},
    ),
    Case(
        "AGG-ALTERNATIVE-SB",
        "Two CSR buckets of opposite sign whose sum under the square root is negative, so the "
        "alternative S_b replaces S_b",
        ("SBM-ALT-SB", "SBM-KB", "SBM-ACROSS"),
        {"In_Delta": [["AG21", "CSR_NS", 1, "SOVEREIGN_P", "BOND", 5, 2_500_000],
                      ["AG22", "CSR_NS", 1, "SOVEREIGN_Q", "BOND", 5, 2_500_000],
                      ["AG23", "CSR_NS", 3, "REGION_R", "BOND", 3, -1_700_000],
                      ["AG24", "CSR_NS", 3, "REGION_S", "BOND", 5, -1_600_000]]},
    ),
    Case(
        "AGG-LOW-SCENARIO",
        "A GIRR curve long at 2 years and short at 20: lower correlations raise the charge, so "
        "the low scenario is the largest",
        ("SBM-SCENARIOS", "SBM-LARGEST", "GIRR-RHO-TENOR"),
        {"In_Delta": [["AG31", "GIRR", "EUR", "ESTR", "YIELD", 2, 4_000_000],
                      ["AG32", "GIRR", "EUR", "ESTR", "YIELD", 20, -3_500_000]]},
    ),
    Case(
        "AGG-HIGH-SCENARIO",
        "Equity positions all long in two buckets: higher correlations raise the charge, so the "
        "high scenario is the largest",
        ("SBM-SCENARIOS", "SBM-LARGEST", "EQ-GAMMA"),
        {"In_Delta": [["AG41", "EQ", 1, "EMERGING_A", "SPOT", None, 600_000],
                      ["AG42", "EQ", 1, "EMERGING_B", "SPOT", None, 500_000],
                      ["AG43", "EQ", 6, "UTILITY_A", "SPOT", None, 700_000]]},
    ),
    Case(
        "AGG-EMPTY-CLASSES",
        "No sensitivity at all, one DRC and one RRAO position: every risk class of the "
        "sensitivities-based method is empty and contributes zero",
        ("TOTAL-SUM", "SBM-TIE"),
        {"In_DRC": [["AG51", "CORP_EMPTY", "CORP", "CQS3", "SENIOR", 1_000_000, 990_000, 1, None]],
         "In_RRAO": [["AG52", "EXOTIC", 2_000_000]]},
    ),
    Case(
        "AGG-TRANSITIONAL",
        "One position in each part of the requirement, with the SBM multiplier of the template "
        "and a market risk multiplier of 1.2: the total and both transitional multipliers",
        ("TOTAL-SUM", "TOTAL-MULTIPLIER", "SBM-MULTIPLIER", "DRC-SEC-TOTAL"),
        {"In_Delta": [["AG61", "GIRR", "USD", "SOFR", "YIELD", 5, 2_000_000]],
         "In_DRC": [["AG62", "CORP_TOTAL", "CORP", "CQS4", "SENIOR", 1_000_000, 980_000, 1, None]],
         "In_DRC_SEC": [["AG63", "NCTP", "POOL_T", "A", "AUTO_EUROPE", "TRANCHED", 0.5, None,
                         1_000_000, 1, "N"],
                        ["AG64", "CTP", "INDEX_T", "0-3%", "INDEX_T", "TRANCHED", 0.4, None,
                         800_000, 1, None]],
         "In_RRAO": [["AG65", "OTHER", 10_000_000]]},
        settings=(("Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, 1.2),),
    ),
    # ------------------------------------------------------------------
    # GIRR delta
    # ------------------------------------------------------------------
    Case(
        "GIRR-ONE-CURVE",
        "One euro curve at five tenors, from the shortest to the longest vertex: the tenor "
        "weights, the tenor correlation and the divisor of the reporting currency",
        ("GIRR-RISK-FACTORS", "GIRR-RW", "GIRR-RHO-TENOR", "GIRR-SQRT2"),
        {"In_Delta": [["G01", "GIRR", "EUR", "ESTR", "YIELD", 0.25, 1_000_000],
                      ["G02", "GIRR", "EUR", "ESTR", "YIELD", 1, -2_000_000],
                      ["G03", "GIRR", "EUR", "ESTR", "YIELD", 5, 3_000_000],
                      ["G04", "GIRR", "EUR", "ESTR", "YIELD", 15, -1_000_000],
                      ["G05", "GIRR", "EUR", "ESTR", "YIELD", 30, 500_000]]},
    ),
    Case(
        "GIRR-CURVES-INFLATION-BASIS",
        "Two dollar curves, dollar inflation and a dollar basis over the euro in one bucket: "
        "the correlations between curves, with inflation and with a basis, and their weights",
        ("GIRR-RHO-CURVE", "GIRR-RHO-INFLATION", "GIRR-RHO-XCCY", "GIRR-RW-INFLATION-XCCY"),
        {"In_Delta": [["G11", "GIRR", "USD", "SOFR", "YIELD", 2, 1_500_000],
                      ["G12", "GIRR", "USD", "TERM_SOFR3M", "YIELD", 2, -1_200_000],
                      ["G13", "GIRR", "USD", "TERM_SOFR3M", "YIELD", 10, 700_000],
                      ["G14", "GIRR", "USD", "US_CPI", "INFLATION", None, 300_000],
                      ["G15", "GIRR", "USD", "EUR", "XCCY", None, -250_000]]},
    ),
    Case(
        "GIRR-INFLATION-AND-BASES",
        "Two euro inflation curves that make one risk factor, a sterling basis over the dollar "
        "and one over the yen, which is not an admitted basis and is rejected",
        ("GIRR-INFLATION-FACTOR", "GIRR-XCCY-BASES", "INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_Delta": [["G21", "GIRR", "EUR", "HICP_EX_TOBACCO", "INFLATION", None, 600_000],
                      ["G22", "GIRR", "EUR", "FR_CPI", "INFLATION", None, -200_000],
                      ["G23", "GIRR", "GBP", "USD", "XCCY", None, 400_000],
                      ["G24", "GIRR", "GBP", "JPY", "XCCY", None, 300_000]]},
        rejected=("G24",),
    ),
    Case(
        "GIRR-ACROSS-CURRENCIES",
        "Four currencies, three of them listed and one not: the correlation across currencies and "
        "the divisor only for the listed ones",
        ("GIRR-GAMMA", "GIRR-SQRT2"),
        {"In_Delta": [["G31", "GIRR", "EUR", "ESTR", "YIELD", 5, 1_000_000],
                      ["G32", "GIRR", "USD", "SOFR", "YIELD", 5, 1_000_000],
                      ["G33", "GIRR", "JPY", "TONA", "YIELD", 10, -800_000],
                      ["G34", "GIRR", "PLN", "WIBOR", "YIELD", 3, 600_000]]},
    ),
    Case(
        "GIRR-ERM2",
        "The euro and the Danish krone, an ERM II currency: their correlation is the one of "
        "the ERM II rule, not the general one",
        ("GIRR-GAMMA-ERM2",),
        {"In_Delta": [["G41", "GIRR", "EUR", "ESTR", "YIELD", 5, 2_000_000],
                      ["G42", "GIRR", "DKK", "CIBOR", "YIELD", 5, -1_800_000]]},
    ),
    # ------------------------------------------------------------------
    # Currency map and precious metals (#640)
    # ------------------------------------------------------------------
    Case(
        "CCY-OFFSHORE-YUAN",
        "The offshore yuan in GIRR and FX read as the yuan: the GIRR curves stay distinct "
        "risk factors, the FX positions net into one",
        ("GIRR-RISK-FACTORS", "FX-RISK-FACTORS"),
        {"In_Delta": [["M01", "GIRR", "CNH", "CNH_HIBOR", "YIELD", 5, 1_000_000],
                      ["M02", "GIRR", "CNY", "CNY_SHIBOR", "YIELD", 5, 400_000],
                      ["M03", "FX", "CNH", "CNH", None, None, 900_000],
                      ["M04", "FX", "CNY", "CNY", None, None, -300_000]],
         "In_Vega": [["M05", "FX", "CNH", "CNH", None, 1, None, 80_000]]},
        source="#640",
    ),
    Case(
        "CCY-METAL-COMMODITY",
        "Gold and silver as commodities of bucket 7, the precious metals, with a spot and a "
        "forward tenor",
        ("COM-PRECIOUS-METALS", "COM-RHO"),
        {"In_Delta": [["M11", "COM", 7, "XAU", "LONDON", 0.25, 1_200_000],
                      ["M12", "COM", 7, "XAU", "LONDON", 1, -500_000],
                      ["M13", "COM", 7, "XAG", "LONDON", 0.25, 300_000]]},
        source="#640",
    ),
    Case(
        "CCY-METAL-REJECTED",
        "A precious metal named as an FX or a GIRR bucket and an unknown currency code: each row "
        "is rejected and the result is marked incomplete",
        ("COM-PRECIOUS-METALS", "INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_Delta": [["M21", "FX", "USD", "USD", None, None, 500_000],
                      ["M22", "FX", "XAU", "XAU", None, None, 1_000_000],
                      ["M23", "FX", "QQQ", "QQQ", None, None, 200_000]],
         "In_Curvature": [["M24", "GIRR", "XPT", "XPT_LEASE", None, 1_000, 800, None]]},
        source="#640",
        rejected=("M22", "M23", "M24"),
    ),
    # ------------------------------------------------------------------
    # CSR non-securitization delta
    # ------------------------------------------------------------------
    Case(
        "CSR-WITHIN-BUCKET",
        "Two financial issuers in bucket 4, one with a bond and a CDS curve at two tenors: the "
        "correlations of name, tenor and basis",
        ("CSR-RISK-FACTORS", "CSR-RHO", "CSR-BUCKETS-RW"),
        {"In_Delta": [["N01", "CSR_NS", 4, "LENDER_A", "BOND", 3, 1_000_000],
                      ["N02", "CSR_NS", 4, "LENDER_A", "CDS", 3, -700_000],
                      ["N03", "CSR_NS", 4, "LENDER_A", "BOND", 10, 400_000],
                      ["N04", "CSR_NS", 4, "LENDER_B", "BOND", 5, 600_000]]},
    ),
    Case(
        "CSR-BUCKET-10",
        "Covered bonds of bucket 10 at both credit quality steps: two risk weights, one bucket",
        ("CSR-BUCKET-10", "CSR-BUCKETS-RW"),
        {"In_Delta": [["N11", "CSR_NS", "10A", "COVERED_HI", "BOND", 5, 900_000],
                      ["N12", "CSR_NS", "10B", "COVERED_LO", "BOND", 5, 700_000],
                      ["N13", "CSR_NS", "10A", "COVERED_HI", "BOND", 1, -300_000]]},
    ),
    Case(
        "CSR-OTHER-AND-INDEX",
        "Two names in the other-sector bucket 18 and two indices in buckets 19 and 20: the "
        "other-sector aggregation and the index correlation",
        ("CSR-OTHER-SECTOR", "CSR-RHO", "CSR-GAMMA"),
        {"In_Delta": [["N21", "CSR_NS", 18, "OTHER_N1", "BOND", 5, 250_000],
                      ["N22", "CSR_NS", 18, "OTHER_N2", "BOND", 5, -180_000],
                      ["N23", "CSR_NS", 19, "IG_INDEX_A", "CDS", 5, -500_000],
                      ["N24", "CSR_NS", 19, "IG_INDEX_B", "CDS", 3, 300_000],
                      ["N25", "CSR_NS", 20, "HY_INDEX_A", "CDS", 5, 200_000]]},
    ),
    Case(
        "CSR-EVERY-BUCKET",
        "One bond in each CSR bucket, 10A and 10B included: every published risk weight and every "
        "correlation across buckets",
        ("CSR-BUCKETS-RW", "CSR-GAMMA", "CSR-RHO"),
        {"In_Delta": [[f"N3{i:02d}", "CSR_NS", bucket, f"ISSUER_{bucket}", "BOND", 5,
                       (100_000 + 10_000 * i) * (1 if i % 3 else -1)]
                      for i, bucket in enumerate([1, 2, 3, 4, 5, 6, 7, 8, 9, "10A", "10B", 11, 12,
                                                  13, 14, 15, 16, 17, 18, 19, 20], start=1)]},
    ),
    # ------------------------------------------------------------------
    # CSR securitization not in the ACTP
    # ------------------------------------------------------------------
    Case(
        "SEC-WITHIN-BUCKET",
        "Two tranches of bucket 1, one with a bond and a CDS curve: the correlations of tranche, "
        "tenor and basis",
        ("CSR-SEC-RISK-FACTORS", "CSR-SEC-RHO", "CSR-SEC-BUCKETS-RW"),
        {"In_Delta": [["S01", "CSR_SEC_NCTP", 1, "RMBS_SENIOR_1", "BOND", 5, 500_000],
                      ["S02", "CSR_SEC_NCTP", 1, "RMBS_SENIOR_1", "CDS", 5, -200_000],
                      ["S03", "CSR_SEC_NCTP", 1, "RMBS_SENIOR_1", "BOND", 1, 150_000],
                      ["S04", "CSR_SEC_NCTP", 1, "RMBS_SENIOR_2", "BOND", 3, 300_000]]},
    ),
    Case(
        "SEC-EVERY-BUCKET",
        "One tranche in each of the 25 buckets, the other-sector bucket 25 with two tranches: "
        "every weight, the correlation across buckets and bucket 25 outside the square root",
        ("CSR-SEC-BUCKETS-RW", "CSR-SEC-GAMMA", "CSR-SEC-OTHER-SECTOR"),
        {"In_Delta": [[f"S1{b:02d}", "CSR_SEC_NCTP", b, f"TRANCHE_{b}", "BOND", 3,
                       (50_000 + 5_000 * b) * (1 if b % 4 else -1)] for b in range(1, 26)]
         + [["S126", "CSR_SEC_NCTP", 25, "TRANCHE_25B", "BOND", 5, -40_000]]},
    ),
    Case(
        "SEC-VEGA-CURVATURE",
        "Vega and curvature of tranches in buckets 2 and 25: the other-sector bucket for vega "
        "and curvature",
        ("CSR-SEC-VEGA-CURVATURE", "VEGA-OTHER-SECTOR", "CURV-OTHER-SECTOR"),
        {"In_Vega": [["S21", "CSR_SEC_NCTP", 2, "CMBS_A", None, 1, None, 60_000],
                     ["S22", "CSR_SEC_NCTP", 2, "CMBS_B", None, 3, None, -20_000],
                     ["S23", "CSR_SEC_NCTP", 25, "OTHER_TR1", None, 1, None, 30_000]],
         "In_Curvature": [["S24", "CSR_SEC_NCTP", 2, "CMBS_A", None, -8_000, 3_000, None],
                          ["S25", "CSR_SEC_NCTP", 25, "OTHER_TR1", None, 2_000, -4_000, None],
                          ["S26", "CSR_SEC_NCTP", 25, "OTHER_TR2", None, -1_500, -2_500, None]]},
    ),
    # ------------------------------------------------------------------
    # CSR securitization in the ACTP
    # ------------------------------------------------------------------
    Case(
        "CTP-WITHIN-BUCKET",
        "Two underlying issuers of bucket 4, one with a bond and a CDS curve: the correlations of "
        "name, tenor and basis",
        ("CSR-CTP-RISK-FACTORS", "CSR-CTP-RHO", "CSR-CTP-BUCKETS-RW"),
        {"In_Delta": [["T01", "CSR_SEC_CTP", 4, "UNDERLYING_A", "BOND", 5, 350_000],
                      ["T02", "CSR_SEC_CTP", 4, "UNDERLYING_A", "CDS", 5, -250_000],
                      ["T03", "CSR_SEC_CTP", 4, "UNDERLYING_A", "BOND", 1, 100_000],
                      ["T04", "CSR_SEC_CTP", 4, "UNDERLYING_B", "BOND", 3, 180_000]]},
    ),
    Case(
        "CTP-EVERY-BUCKET",
        "One underlying issuer in each of the 18 ACTP buckets, the other-sector bucket 18 with "
        "two: every weight, the rating and sector correlation and bucket 18",
        ("CSR-CTP-BUCKETS-RW", "CSR-CTP-GAMMA", "CSR-CTP-OTHER-SECTOR"),
        {"In_Delta": [[f"T1{b:02d}", "CSR_SEC_CTP", b, f"UNDERLYING_{b}", "CDS", 5,
                       (40_000 + 4_000 * b) * (1 if b % 3 else -1)] for b in range(1, 19)]
         + [["T119", "CSR_SEC_CTP", 18, "UNDERLYING_18B", "CDS", 5, -30_000]]},
    ),
    Case(
        "CTP-VEGA-CURVATURE",
        "Vega and curvature of underlying issuers in buckets 4, 11 and 18",
        ("CSR-CTP-VEGA-CURVATURE", "VEGA-OTHER-SECTOR", "CURV-OTHER-SECTOR"),
        {"In_Vega": [["T21", "CSR_SEC_CTP", 4, "UNDERLYING_A", None, 1, None, 40_000],
                     ["T22", "CSR_SEC_CTP", 11, "UNDERLYING_H", None, 5, None, -25_000],
                     ["T23", "CSR_SEC_CTP", 18, "UNDERLYING_O", None, 1, None, 15_000]],
         "In_Curvature": [["T24", "CSR_SEC_CTP", 4, "UNDERLYING_A", None, -5_000, 2_000, None],
                          ["T25", "CSR_SEC_CTP", 11, "UNDERLYING_H", None, 3_000, -1_000, None],
                          ["T26", "CSR_SEC_CTP", 18, "UNDERLYING_O", None, -2_000, -1_000, None]]},
    ),
    # ------------------------------------------------------------------
    # Equity delta
    # ------------------------------------------------------------------
    Case(
        "EQ-WITHIN-BUCKET",
        "Two names of bucket 8, one with its spot price and repo rate: the correlations of name "
        "and of spot with repo",
        ("EQ-RISK-FACTORS", "EQ-RHO", "EQ-BUCKETS-RW"),
        {"In_Delta": [["E01", "EQ", 8, "LISTED_A", "SPOT", None, 1_500_000],
                      ["E02", "EQ", 8, "LISTED_A", "REPO", None, 60_000],
                      ["E03", "EQ", 8, "LISTED_B", "SPOT", None, -900_000]]},
    ),
    Case(
        "EQ-EVERY-BUCKET",
        "One name in each equity bucket and two in the other-sector bucket 11: every spot and "
        "repo weight, the correlation across buckets and bucket 11",
        ("EQ-BUCKETS-RW", "EQ-GAMMA", "EQ-OTHER-SECTOR"),
        {"In_Delta": [[f"E1{b:02d}", "EQ", b, f"STOCK_{b}", "SPOT", None,
                       (200_000 + 20_000 * b) * (1 if b % 4 else -1)] for b in range(1, 14)]
         + [["E114", "EQ", 11, "STOCK_11B", "SPOT", None, -150_000],
            ["E115", "EQ", 3, "STOCK_3", "REPO", None, 40_000]]},
    ),
    # ------------------------------------------------------------------
    # Commodity delta
    # ------------------------------------------------------------------
    Case(
        "COM-WITHIN-BUCKET",
        "Brent at two delivery locations and two tenors and WTI in bucket 2: the correlations of "
        "commodity, tenor and location",
        ("COM-RISK-FACTORS", "COM-RHO"),
        {"In_Delta": [["C01", "COM", 2, "BRENT", "SULLOM_VOE", 0.5, 700_000],
                      ["C02", "COM", 2, "BRENT", "SULLOM_VOE", 2, -400_000],
                      ["C03", "COM", 2, "BRENT", "HOUSTON", 0.5, 250_000],
                      ["C04", "COM", 2, "WTI", "CUSHING", 1, -300_000]]},
    ),
    Case(
        "COM-SPOT",
        "A spot sensitivity, entered with a tenor of 0, nets with the same commodity at the "
        "shortest vertex",
        ("COM-SPOT-VERTEX",),
        {"In_Delta": [["C11", "COM", 8, "WHEAT", "CHICAGO", 0, 500_000],
                      ["C12", "COM", 8, "WHEAT", "CHICAGO", 0.25, -200_000],
                      ["C13", "COM", 8, "CORN", "CHICAGO", 1, 150_000]]},
    ),
    Case(
        "COM-EVERY-BUCKET",
        "One commodity in each bucket, 3a and 3b included: every weight and every correlation "
        "across buckets",
        ("COM-BUCKETS-RW", "COM-GAMMA"),
        {"In_Delta": [[f"C2{i:02d}", "COM", bucket, f"COMMODITY_{bucket}", "HUB", 1,
                       (300_000 + 30_000 * i) * (1 if i % 3 else -1)]
                      for i, bucket in enumerate([1, 2, 3, "3A", "3B", 4, 5, 6, 7, 8, 9, 10, 11],
                                                 start=1)]},
    ),
    Case(
        "COM-ETS-TENORS",
        "EU ETS allowances at two tenors in bucket 3a: the transitional tenor correlation",
        ("COM-RHO-TENOR-ETS", "COM-BUCKETS-RW"),
        {"In_Delta": [["C31", "COM", "3A", "EUA", "ICE_ENDEX", 1, 800_000],
                      ["C32", "COM", "3A", "EUA", "ICE_ENDEX", 3, -600_000]]},
    ),
    # ------------------------------------------------------------------
    # FX delta
    # ------------------------------------------------------------------
    Case(
        "FX-CURRENCIES",
        "A listed pair, an unlisted one and an ERM II currency against the euro: the general "
        "weight, the divisor, the ERM II weight and the correlation across currencies",
        ("FX-RISK-FACTORS", "FX-RW", "FX-SQRT2", "FX-RW-PAIRS", "FX-GAMMA"),
        {"In_Delta": [["F01", "FX", "GBP", "GBP", None, None, 1_000_000],
                      ["F02", "FX", "PLN", "PLN", None, None, -600_000],
                      ["F03", "FX", "DKK", "DKK", None, None, 2_000_000],
                      ["F04", "FX", "JPY", "JPY", None, None, -400_000]]},
    ),
    # ------------------------------------------------------------------
    # Vega
    # ------------------------------------------------------------------
    Case(
        "VEGA-GIRR",
        "A euro volatility surface over several option and underlying maturities, with an "
        "inflation and a basis option: the vega risk factors and their correlation",
        ("VEGA-RISK-FACTORS", "VEGA-GIRR-INFLATION-XCCY", "VEGA-RHO"),
        {"In_Vega": [["V01", "GIRR", "EUR", None, None, 0.5, 1, 200_000],
                     ["V02", "GIRR", "EUR", None, None, 1, 5, -150_000],
                     ["V03", "GIRR", "EUR", None, None, 5, 10, 120_000],
                     ["V04", "GIRR", "EUR", None, None, 10, 10, -60_000],
                     ["V05", "GIRR", "EUR", "HICP_EX_TOBACCO", "INFLATION", 1, None, 40_000],
                     ["V06", "GIRR", "EUR", "USD", "XCCY", 3, None, -30_000]]},
    ),
    Case(
        "VEGA-EVERY-CLASS",
        "Vega in every risk class, equity in a large-cap, a small-cap and the other-sector "
        "bucket: every vega risk weight, the correlation across buckets and the other sectors",
        ("VEGA-RW", "VEGA-GAMMA", "VEGA-OTHER-SECTOR", "VEGA-RISK-FACTORS"),
        {"In_Vega": [["V11", "GIRR", "USD", None, None, 1, 3, 100_000],
                     ["V12", "CSR_NS", 2, "AGENCY_V", None, 1, None, 50_000],
                     ["V13", "CSR_NS", 18, "OTHER_V", None, 3, None, -20_000],
                     ["V14", "CSR_NS", "10B", "COVERED_V", None, 5, None, 30_000],
                     ["V15", "CSR_SEC_NCTP", 5, "ABS_V", None, 1, None, 25_000],
                     ["V16", "CSR_SEC_CTP", 7, "UNDERLYING_V", None, 1, None, 20_000],
                     ["V17", "EQ", 2, "LARGE_V", None, 1, None, 300_000],
                     ["V18", "EQ", 9, "SMALL_V", None, 1, None, -100_000],
                     ["V19", "EQ", 11, "OTHER_EQ_V", None, 3, None, 80_000],
                     ["V20", "COM", 4, "NAT_GAS", None, 0.5, None, 90_000],
                     ["V21", "COM", 9, "COPPER", None, 1, None, -40_000],
                     ["V22", "FX", "USD", "USD", None, 1, None, 120_000],
                     ["V23", "FX", "CHF", "CHF", None, 5, None, -60_000]]},
    ),
    # ------------------------------------------------------------------
    # Curvature
    # ------------------------------------------------------------------
    Case(
        "CURV-WITHIN-BUCKET",
        "Three names of equity bucket 8, one negative in both directions: curvature within a "
        "bucket, its correlation and the three scenarios",
        ("CURV-RISK-FACTORS", "CURV-KB", "CURV-RHO", "CURV-SCENARIOS"),
        {"In_Curvature": [["K01", "EQ", 8, "LISTED_A", None, -60_000, 30_000, None],
                          ["K02", "EQ", 8, "LISTED_B", None, 25_000, -45_000, None],
                          ["K03", "EQ", 8, "LISTED_C", None, -20_000, -10_000, None]]},
    ),
    Case(
        "CURV-ACROSS-BUCKETS",
        "Curvature in several buckets and classes, other sectors included: curvature across "
        "buckets, with the sign rule of the cross terms",
        ("CURV-ACROSS", "CURV-OTHER-SECTOR", "CURV-RISK-FACTORS"),
        {"In_Curvature": [["K11", "GIRR", "EUR", None, None, -40_000, 20_000, None],
                          ["K12", "GIRR", "USD", None, None, 15_000, -30_000, None],
                          # Both directions are negative, so GBP and JPY have negative selected sums.
                          # Their cross term must be suppressed even though their correlation is nonzero.
                          ["K19", "GIRR", "GBP", None, None, -8_000, -10_000, None],
                          ["K20", "GIRR", "JPY", None, None, -9_000, -6_000, None],
                          ["K13", "EQ", 5, "RETAIL_K", None, -30_000, 10_000, None],
                          ["K14", "EQ", 11, "OTHER_K", None, 12_000, -8_000, None],
                          ["K15", "CSR_NS", 18, "OTHER_CK", None, -9_000, 4_000, None],
                          ["K16", "CSR_NS", 6, "INDUSTRY_K", None, 7_000, -11_000, None],
                          ["K17", "COM", 2, "BRENT", None, -20_000, 5_000, None],
                          ["K18", "COM", 11, "OTHER_COM", None, 6_000, -3_000, None]]},
    ),
    Case(
        "CURV-FX-DIVISOR",
        "FX curvature with the divisor switched on: an option that does not reference the "
        "reporting currency is divided by 1.5, one that does is not",
        ("CURV-FX-DIVISOR",),
        {"In_Curvature": [["K21", "FX", "USD", "USD", None, -40_000, 25_000, True],
                          ["K22", "FX", "GBP", "GBP", None, -30_000, 20_000, False],
                          ["K23", "FX", "JPY", "JPY", None, 10_000, -15_000, None]]},
        settings=(("Control", "SETTINGS", "FX_CURVATURE_DIVISOR", 2, True),),
    ),
    # ------------------------------------------------------------------
    # DRC, non-securitizations
    # ------------------------------------------------------------------
    Case(
        "DRC-SENIORITY",
        "One long position of each seniority, each with a different obligor: the gross JTD and "
        "the LGD of each seniority",
        ("DRC-GROSS-JTD", "DRC-LGD", "DRC-BUCKET-CHARGE"),
        {"In_DRC": [["J01", "ISSUER_EQ", "CORP", "CQS3", "EQUITY", 1_000_000, 1_000_000, 1, None],
                    ["J02", "ISSUER_NS", "CORP", "CQS3", "NON_SENIOR", 1_000_000, 950_000, 1, None],
                    ["J03", "ISSUER_SR", "CORP", "CQS3", "SENIOR", 1_000_000, 1_020_000, 1, None],
                    ["J04", "ISSUER_CV", "CORP", "CQS3", "COVERED", 1_000_000, 1_000_000, 1, None],
                    ["J05", "ISSUER_LOSS", "CORP", "CQS3", "SENIOR", 1_000_000, 200_000, 1, None]]},
    ),
    Case(
        "DRC-LGD-OVERRIDE",
        "Two positions with an LGD of their own beside one with the LGD of its seniority",
        ("DRC-LGD-ROW", "DRC-GROSS-JTD"),
        {"In_DRC": [["J11", "ISSUER_P", "CORP", "CQS2", "SENIOR", 2_000_000, 2_000_000, 1, 0.4],
                    ["J12", "ISSUER_Q", "CORP", "CQS2", "SENIOR", -1_000_000, -1_000_000, 1, 0.9],
                    ["J13", "ISSUER_R", "CORP", "CQS2", "SENIOR", 1_500_000, 1_500_000, 1, None]]},
    ),
    Case(
        "DRC-NETTING",
        "One obligor long in its senior debt and short in junior and senior debt: a short offsets "
        "a long of equal or higher seniority only",
        ("DRC-NETTING", "DRC-BUCKET-CHARGE"),
        {"In_DRC": [["J21", "ISSUER_N", "CORP", "CQS4", "SENIOR", 3_000_000, 3_000_000, 1, None],
                    ["J22", "ISSUER_N", "CORP", "CQS4", "NON_SENIOR", -1_000_000, -1_000_000, 1, None],
                    ["J23", "ISSUER_N", "CORP", "CQS4", "EQUITY", 500_000, 500_000, 1, None],
                    ["J24", "ISSUER_N", "CORP", "CQS4", "SENIOR", -800_000, -800_000, 1, None]]},
    ),
    Case(
        "DRC-MATURITY",
        "Positions below the three-month floor, between floor and cap, above the one-year cap "
        "and without a maturity",
        ("DRC-MATURITY", "DRC-BLANK-MATURITY"),
        {"In_DRC": [["J31", "ISSUER_M1", "CORP", "CQS5", "SENIOR", 1_000_000, 1_000_000, 0.1, None],
                    ["J32", "ISSUER_M2", "CORP", "CQS5", "SENIOR", 1_000_000, 1_000_000, 0.6, None],
                    ["J33", "ISSUER_M3", "CORP", "CQS5", "SENIOR", 1_000_000, 1_000_000, 4, None],
                    ["J34", "ISSUER_M4", "CORP", "CQS5", "SENIOR", 1_000_000, 1_000_000, None, None]]},
    ),
    Case(
        "DRC-EQUITY-MATURITY",
        "Cash equity at three months and at one year, and at six months with the transitional "
        "treatment that lets it take any maturity",
        ("DRC-EQUITY-MATURITY", "DRC-MATURITY"),
        {"In_DRC": [["J41", "STOCK_E1", "CORP", "CQS3", "EQUITY", 800_000, 800_000, 0.25, None],
                    ["J42", "STOCK_E2", "CORP", "CQS3", "EQUITY", 800_000, 800_000, 1, None],
                    ["J43", "STOCK_E3", "CORP", "CQS3", "EQUITY", 800_000, 800_000, 0.5, None]]},
        settings=(("P_DRC", "DRC_PARAMS", "EQUITY_ANY_MATURITY", 2, True),),
    ),
    Case(
        "DRC-EVERY-WEIGHT",
        "One obligor at each credit quality, in the three buckets, with the 0% weight of a "
        "sovereign: every default risk weight and bucket",
        ("DRC-RW", "DRC-ZERO-RW", "DRC-BUCKETS", "DRC-BUCKET-CHARGE"),
        {"In_DRC": [["J51", "CORP_1", "CORP", "CQS1", "SENIOR", 1_000_000, 1_000_000, 1, None],
                    ["J52", "CORP_2", "CORP", "CQS2", "SENIOR", 1_000_000, 1_000_000, 1, None],
                    ["J53", "CORP_3", "CORP", "CQS3", "SENIOR", -1_000_000, -1_000_000, 1, None],
                    ["J54", "CORP_4", "CORP", "CQS4", "SENIOR", 1_000_000, 1_000_000, 1, None],
                    ["J55", "CORP_5", "CORP", "CQS5", "SENIOR", 1_000_000, 1_000_000, 1, None],
                    ["J56", "CORP_6", "CORP", "CQS6", "SENIOR", -1_000_000, -1_000_000, 1, None],
                    ["J57", "CORP_U", "CORP", "UNRATED", "SENIOR", 1_000_000, 1_000_000, 1, None],
                    ["J58", "CORP_D", "CORP", "DEFAULTED", "SENIOR", 1_000_000, 300_000, 1, None],
                    ["J59", "STATE_Z", "SOV", "ZERO_RW", "SENIOR", 5_000_000, 5_000_000, 1, None],
                    ["J60", "STATE_3", "SOV", "CQS3", "SENIOR", 2_000_000, 2_000_000, 1, None],
                    ["J61", "STATE_2", "SOV", "CQS2", "SENIOR", -1_000_000, -1_000_000, 1, None],
                    ["J62", "CITY_1", "LGM", "CQS1", "SENIOR", 3_000_000, 3_000_000, 1, None]]},
    ),
    Case(
        "DRC-TWO-QUALITIES",
        "One obligor entered with two credit qualities: the run takes the worse one",
        ("DRC-CREDIT-QUALITY", "DRC-NETTING"),
        {"In_DRC": [["J71", "ISSUER_W", "CORP", "CQS2", "SENIOR", 2_000_000, 2_000_000, 1, None],
                    ["J72", "ISSUER_W", "CORP", "CQS4", "SENIOR", -500_000, -500_000, 1, None],
                    ["J73", "ISSUER_X", "CORP", "CQS3", "SENIOR", 1_000_000, 1_000_000, 1, None]]},
    ),
    # ------------------------------------------------------------------
    # DRC, securitizations
    # ------------------------------------------------------------------
    Case(
        "DRCSEC-NOT-ACTP",
        "Securitizations not in the ACTP: netting within a tranche, a cash position capped at its "
        "fair value, the weight factor and a residual bucket",
        ("DRC-SEC-JTD", "DRC-SEC-RW", "DRC-SEC-CAP", "DRC-SEC-BUCKETS", "DRC-SEC-NCTP-CHARGE"),
        {"In_DRC_SEC": [["Q01", "NCTP", "POOL_AUTO", "A", "AUTO_EUROPE", "TRANCHED", 0.25, None,
                         3_000_000, 4, "Y"],
                        ["Q02", "NCTP", "POOL_AUTO", "A", "AUTO_EUROPE", "TRANCHED", 0.25, None,
                         -1_000_000, 0.5, "N"],
                        ["Q03", "NCTP", "POOL_CARD", "M", "CREDIT_CARDS_EUROPE", "TRANCHED", 1.5,
                         None, -800_000, 2, "N"],
                        ["Q04", "NCTP", "POOL_SME", "B", "SME_EUROPE", "TRANCHED", 3, None,
                         400_000, 1, "Y"],
                        ["Q05", "NCTP", "POOL_RESID", "A", "OTHER_RETAIL_ASIA", "TRANCHED", 0.6,
                         None, 600_000, 1, "N"]]},
    ),
    Case(
        "DRCSEC-GROUPS",
        "A tranche entered with two risk weights, which takes one with a warning, and a tranche "
        "entered in two buckets, which is rejected",
        ("DRC-SEC-GROUP", "INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_DRC_SEC": [["Q11", "NCTP", "POOL_W", "A", "RMBS_EUROPE", "TRANCHED", 0.2, None,
                         1_000_000, 1, "N"],
                        ["Q12", "NCTP", "POOL_W", "A", "RMBS_EUROPE", "TRANCHED", 0.4, None,
                         500_000, 1, "N"],
                        ["Q13", "NCTP", "POOL_S", "B", "RMBS_EUROPE", "TRANCHED", 0.5, None,
                         700_000, 1, "N"],
                        ["Q14", "NCTP", "POOL_S", "B", "CMBS_EUROPE", "TRANCHED", 0.5, None,
                         -300_000, 1, "N"]]},
        rejected=("Q13", "Q14"),
    ),
    Case(
        "DRCSEC-ACTP",
        "The ACTP: tranches and their index in two index buckets, one net short, with one hedge "
        "benefit ratio over the portfolio and the factor of a negative bucket",
        ("DRC-SEC-ACTP-CHARGE", "DRC-SEC-JTD", "DRC-SEC-RW", "DRC-SEC-TOTAL"),
        {"In_DRC_SEC": [["Q21", "CTP", "INDEX_EU_S1", "3-7%", "INDEX_EU", "TRANCHED", 0.7, None,
                         2_000_000, 5, None],
                        ["Q22", "CTP", "INDEX_EU_S1", None, "INDEX_EU", "NON_TRANCHED", None,
                         "CQS3", -3_000_000, 5, None],
                        ["Q23", "CTP", "INDEX_US_S2", "10-15%", "INDEX_US", "TRANCHED", 0.25,
                         None, -2_500_000, 5, None],
                        ["Q24", "CTP", "INDEX_US_S2", None, "INDEX_US", "NON_TRANCHED", None,
                         "CQS2", 500_000, 5, None]]},
    ),
    # ------------------------------------------------------------------
    # Residual risk add-on
    # ------------------------------------------------------------------
    Case(
        "RRAO-CATEGORIES",
        "Exotic and other residual risks, beside the categories with a multiplier of 0",
        ("RRAO-CHARGE", "RRAO-MULTIPLIER"),
        {"In_RRAO": [["R01", "EXOTIC", 4_000_000],
                     ["R02", "OTHER", 15_000_000],
                     ["R03", "REALIZED_VOL", 2_000_000],
                     ["R04", "BERMUDAN", 3_000_000],
                     ["R05", "CMS_SPREAD", 1_000_000],
                     ["R06", "EXOTIC_HEDGE", 500_000],
                     ["R07", "OTHER_HEDGE", 700_000]]},
    ),
    # ------------------------------------------------------------------
    # Rejected rows, one case per input sheet
    # ------------------------------------------------------------------
    Case(
        "REJECT-DELTA",
        "Delta rows that break an input rule, beside a valid one: each is rejected and the "
        "result is marked incomplete",
        ("INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_Delta": [["X0", "GIRR", "EUR", "ESTR", "YIELD", 5, 1_000_000]]
         + acceptance.INVALID_ROWS["In_Delta"]},
        rejected=tuple(row[0] for row in acceptance.INVALID_ROWS["In_Delta"]),
    ),
    Case(
        "REJECT-VEGA",
        "Vega rows that break an input rule, beside a valid one",
        ("INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_Vega": [["Y0", "EQ", 8, "LISTED_A", None, 1, None, 100_000]]
         + acceptance.INVALID_ROWS["In_Vega"]
         + acceptance.UNDEFINED_SUB_TYPE_ROWS["In_Vega"]},
        rejected=tuple(row[0] for row in acceptance.INVALID_ROWS["In_Vega"]
                       + acceptance.UNDEFINED_SUB_TYPE_ROWS["In_Vega"]),
    ),
    Case(
        "REJECT-CURVATURE",
        "Curvature rows that break an input rule, beside a valid one",
        ("INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_Curvature": [["Z0", "EQ", 8, "LISTED_A", None, -10_000, 5_000, None]]
         + acceptance.INVALID_ROWS["In_Curvature"]
         + acceptance.UNDEFINED_SUB_TYPE_ROWS["In_Curvature"]},
        rejected=tuple(row[0] for row in acceptance.INVALID_ROWS["In_Curvature"]
                       + acceptance.UNDEFINED_SUB_TYPE_ROWS["In_Curvature"]),
    ),
    Case(
        "REJECT-DRC",
        "DRC rows that break an input rule and an obligor entered in two buckets, beside a "
        "valid position",
        ("INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_DRC": [["K0", "ISSUER_OK", "CORP", "CQS2", "SENIOR", 1_000_000, 1_000_000, 1, None],
                    ["K1", "ISSUER_A", "CORP", "ZZZ", "SENIOR", 1, 1, 1, None],
                    ["K2", "ISSUER_A", "XXX", "CQS2", "SENIOR", 1, 1, 1, None],
                    ["K3", "ISSUER_A", "CORP", "CQS2", "JUNK", 1, 1, 1, None],
                    ["K5", "ISSUER_C", "CORP", "CQS2", "SENIOR", 1000, 1000, "abc", None],
                    ["K6", "ISSUER_C", "CORP", "CQS2", "SENIOR", 1000, 1000, 1, "x"],
                    ["K7", "ISSUER_D", "CORP", "CQS2", "EQUITY", 1000, 1000, 0.5, None],
                    ["K8", "ISSUER_S", "SOV", "CQS3", "SENIOR", 100, 100, 1, None],
                    ["K9", "ISSUER_S", "CORP", "CQS3", "SENIOR", 100, 100, 1, None]]},
        rejected=("K1", "K2", "K3", "K5", "K6", "K7", "K8", "K9"),
    ),
    Case(
        "REJECT-DRC-SEC",
        "Securitization rows that break an input rule, beside a valid position",
        ("INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_DRC_SEC": [["W0", "NCTP", "POOL_OK", "A", "RMBS_EUROPE", "TRANCHED", 0.2, None,
                         1_000_000, 1, "N"],
                        ["W1", "XXX", "POOL_X", "A", "RMBS_EUROPE", "TRANCHED", 0.2, None,
                         1_000_000, 1, "N"],
                        ["W2", "NCTP", None, "A", "RMBS_EUROPE", "TRANCHED", 0.2, None,
                         1_000_000, 1, "N"],
                        ["W3", "NCTP", "POOL_Y", "A", "NOT_A_BUCKET", "TRANCHED", 0.2, None,
                         1_000_000, 1, "N"],
                        ["W4", "NCTP", "POOL_Z", "A", "RMBS_EUROPE", "TRANCHED", 0.2, None,
                         "abc", 1, "N"],
                        ["W5", "CTP", "INDEX_Q", None, "INDEX_Q", "NON_TRANCHED", None, "AAA",
                         1_000_000, 1, None]]},
        rejected=("W1", "W2", "W3", "W4", "W5"),
    ),
    Case(
        "REJECT-RRAO",
        "RRAO rows with an unknown category or a negative notional, beside a valid one",
        ("INPUT-REJECTED-ROWS", "INPUT-COMPLETENESS"),
        {"In_RRAO": [["Q0", "EXOTIC", 1_000_000]] + acceptance.INVALID_ROWS["In_RRAO"]},
        rejected=tuple(row[0] for row in acceptance.INVALID_ROWS["In_RRAO"]),
    ),
)

CASE_IDS = tuple(case.id for case in CASES)


def case_by_id(case_id: str) -> Case:
    for case in CASES:
        if case.id == case_id:
            return case
    raise KeyError(f"no case {case_id} in the benchmark suite")


# ---------------------------------------------------------------------------
# Writing a case into a workbook
# ---------------------------------------------------------------------------
def set_table_value(wb: openpyxl.Workbook, sheet: str, tag: str, key: str, column: int,
                    value: Any) -> None:
    """Set column (1 = first table column) of the row whose first cell is key in table [tag]."""
    in_table = False
    for row in wb[sheet].iter_rows(min_col=FIRST_COL):
        first = row[0].value
        if isinstance(first, str) and first.startswith("["):
            in_table = first.startswith(f"[{tag}]")
            continue
        if in_table and first is not None and str(first).strip().upper() == str(key).upper():
            row[column - 1].value = value
            return
    raise KeyError((sheet, tag, key))


def apply_case(wb: openpyxl.Workbook, case: Case) -> None:
    """Empty every input sheet, write the case's rows and parameter changes."""
    for sheet in INPUT_SHEETS:
        ws = wb[sheet]
        if ws.max_row >= FIRST_DATA_ROW:
            ws.delete_rows(FIRST_DATA_ROW, ws.max_row - FIRST_DATA_ROW + 1)
        for r, values in enumerate(case.rows.get(sheet, []), start=FIRST_DATA_ROW):
            for c, value in enumerate(values, start=FIRST_COL):
                ws.cell(r, c).value = value
    for sheet, tag, key, column, value in case.settings:
        set_table_value(wb, sheet, tag, key, column, value)
