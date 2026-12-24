"""Reconciliation of the VBA engine (run in LibreOffice) with the reference.

The VBA modules are executed headless by tools/lo_runner.py; every output
cell is compared with tests/frtb_reference.py computed on the same
parameters and inputs. LibreOffice's VBA support is not Excel: these tests
show that the engine logic is right, not that Excel compiles or runs it.
"""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

import openpyxl
import pytest

import acceptance_cases as cases
import frtb_reference as ref
import lo_runner
import regulatory_defaults as reg

REL = 1e-9
ABS = 1e-6


def close(a, b):
    return math.isclose(float(a), float(b), rel_tol=REL, abs_tol=ABS)


FIRST_COL = 3  # tables start in column C
FIRST_DATA_ROW = 6  # header in row 5


def sheet_rows(wb, name, min_row=FIRST_DATA_ROW):
    rows = wb[name].iter_rows(min_row=min_row, min_col=FIRST_COL, values_only=True)
    return [r for r in rows if r and r[0] not in (None, "")]


def reconcile(wb):  # noqa: C901 -- one pass over every output table of the engine
    """Return a list of mismatch descriptions (empty when everything agrees)."""
    p = ref.params_from_workbook(wb)
    res = ref.run(p, ref.inputs_from_workbook(wb))
    problems = []

    rows = sheet_rows(wb, "Out_RiskClass")
    if len(rows) != len(ref.RISK_CLASSES) * len(ref.COMPONENTS) * len(ref.SCENARIOS):
        problems.append(f"Out_RiskClass has {len(rows)} rows")
    for rc, comp, scen, cap, _n, alt in (r[:6] for r in rows):
        if not close(cap, res["capital"][(rc, comp, scen)]):
            problems.append(f"capital {rc}/{comp}/{scen}: vba={cap} ref={res['capital'][(rc, comp, scen)]}")
        if (alt == "Y") != res["alt"][(rc, comp, scen)]:
            problems.append(f"alt flag {rc}/{comp}/{scen}")

    vba_buckets = {(r[0], r[1], r[2], str(r[3])): r[4:8] for r in sheet_rows(wb, "Out_Buckets")}
    if set(vba_buckets) != set(res["buckets"]):
        problems.append(f"bucket keys differ: {set(vba_buckets) ^ set(res['buckets'])}")
    for key, (kb, sb, n, note) in res["buckets"].items():
        v = vba_buckets.get(key)
        if v is None:
            continue
        if not (close(v[0], kb) and close(v[1], sb) and v[2] == n and (v[3] or "") == note):
            problems.append(f"bucket {key}: vba={v} ref={(kb, sb, n, note)}")

    summary = {r[0]: r[1] for r in sheet_rows(wb, "Out_Summary")}
    for key, value in res["summary"].items():
        if isinstance(value, str):
            if summary.get(key) != value:
                problems.append(f"summary {key}: vba={summary.get(key)} ref={value}")
        elif not close(summary.get(key), value):
            problems.append(f"summary {key}: vba={summary.get(key)} ref={value}")
    # #640: the rows left out of the run mark the results incomplete
    for key, value in res["completeness"].items():
        if summary.get(key) != value:
            problems.append(f"summary {key}: vba={summary.get(key)} ref={value}")

    drc_rows = sheet_rows(wb, "Out_DRC")
    vba_obl = {r[0]: r[1:6] for r in drc_rows}
    if set(vba_obl) != set(res["drc_obligors"]):
        problems.append("DRC obligor sets differ")
    for name, (bucket, quality, rw, lg, sh) in res["drc_obligors"].items():
        v = vba_obl.get(name)
        if v and not (v[0] == bucket and v[1] == quality and close(v[2], rw) and close(v[3], lg) and close(v[4], sh)):
            problems.append(f"DRC obligor {name}: vba={v} ref={(bucket, quality, rw, lg, sh)}")
    vba_drc_buckets = {
        r[7]: r[8:14]
        for r in wb["Out_DRC"].iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL, values_only=True)
        if len(r) > 7 and r[7]
    }
    for b, vals in res["drc_buckets"].items():
        v = vba_drc_buckets.get(b)
        if v is None or not all(close(x, y) for x, y in zip(v, vals)):
            problems.append(f"DRC bucket {b}: vba={v} ref={vals}")
    return problems + reconcile_drc_sec(wb, res)


def reconcile_drc_sec(wb, res):
    """Compare the two tables of Out_DRC_SEC with the reference (#540)."""
    problems = []
    rows = list(wb["Out_DRC_SEC"].iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL, max_col=FIRST_COL + 18,
                                            values_only=True))
    groups = {(r[0], r[1], r[2] or "", r[3]): r[4:10] for r in rows if r[0] not in (None, "")}
    if set(groups) != set(res["drc_sec_groups"]):
        problems.append(f"DRC_SEC groups differ: vba={sorted(groups)} ref={sorted(res['drc_sec_groups'])}")
    for key, (bucket, weight, lg, sh, wl, wsh, capped) in res["drc_sec_groups"].items():
        v = groups.get(key)
        expected = (bucket, weight, lg, sh, wl + wsh, "Y" if capped else "N")
        if v and not (v[0] == bucket and v[5] == expected[5] and all(close(x, y) for x, y in zip(v[1:5], expected[1:5]))):
            problems.append(f"DRC_SEC group {key}: vba={v} ref={expected}")
    buckets = {(r[11], r[12]): r[13:19] for r in rows if len(r) > 12 and r[11] not in (None, "")}
    if list(buckets) != list(res["drc_sec_buckets"]):
        problems.append(f"DRC_SEC buckets differ: vba={list(buckets)} ref={list(res['drc_sec_buckets'])}")
    for key, vals in res["drc_sec_buckets"].items():
        v = buckets.get(key)
        if v is None or not all(close(x, y) for x, y in zip(v, vals)):
            problems.append(f"DRC_SEC bucket {key}: vba={v} ref={vals}")
    return problems


def log_rows(wb, level=None):
    rows = sheet_rows(wb, "Log")
    return [r for r in rows if level is None or r[0] == level]


# --------------------------------------------------------------------------
# Default sample portfolio
# --------------------------------------------------------------------------
def set_table_value(wb, sheet, tag, key, column, value):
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


def run_rows(lo_default_path, tmp_path, name, rows, edit=None, macros=("M_Main.RunFRTB_Silent",), expected=None):
    """Run the engine on the given sensitivity rows alone, after edit(wb) has changed the parameters;
    macros run in order, and expected maps a macro to the value it must return."""
    wb = openpyxl.load_workbook(lo_default_path)
    for sheet in ("In_Delta", "In_Vega", "In_Curvature"):
        ws = wb[sheet]
        ws.delete_rows(FIRST_DATA_ROW, ws.max_row)
        for r, line in enumerate(rows.get(sheet, []), start=FIRST_DATA_ROW):
            for c, v in enumerate(line, start=FIRST_COL):
                ws.cell(r, c).value = v
    if edit is not None:
        edit(wb)
    source = tmp_path / f"{name}-in.xlsx"
    wb.save(source)
    out = tmp_path / f"{name}-out.xlsx"
    assert lo_runner.run(out, list(macros), input_book=source, expected_results=expected) == []
    return openpyxl.load_workbook(out, data_only=True)


def bucket_rows(wb, rc, comp, scenario="MEDIUM"):
    """{bucket: (Kb, Sb)} of a risk class and component in a scenario."""
    return {str(r[3]): r[4:6] for r in sheet_rows(wb, "Out_Buckets") if r[:3] == (rc, comp, scenario)}


def capital(wb, rc, comp, scenario="MEDIUM"):
    return {(r[0], r[1], r[2]): r[3] for r in sheet_rows(wb, "Out_RiskClass")}[(rc, comp, scenario)]


def test_default_run_reconciles_with_reference(lo_default_run):
    assert reconcile(lo_default_run) == []


def tie_notes(wb):
    return [v for row in wb["Results"].iter_rows(min_row=FIRST_DATA_ROW, values_only=True)
            for v in row if isinstance(v, str) and v.startswith("Scenario tie")]


def test_default_run_has_no_tie_note(lo_default_run):
    assert tie_notes(lo_default_run) == []


def test_default_run_has_clean_log(lo_default_run):
    assert log_rows(lo_default_run, "ERROR") == []
    assert log_rows(lo_default_run, "WARN") == []


# CSR delta rows of tests/test_reference.py: buckets 1 and 3 give a negative radicand, so the
# alternative Sb is used (CRR Article 325f(8)); bucket 18 inside the square root makes it positive (#458).
# Since #458 the sample no longer triggers the alternative Sb, so these runs cover it in the VBA.
CSR_ALT_ROWS = [
    ["A1", "CSR_NS", 1, "ITALY", "BOND", 5, 3_000_000],
    ["A2", "CSR_NS", 1, "SPAIN", "BOND", 5, 3_000_000],
    ["A3", "CSR_NS", 3, "REGION_X", "BOND", 3, -2_000_000],
    ["A4", "CSR_NS", 3, "REGION_Y", "BOND", 5, -1_800_000],
]
CSR_OTHER_ROWS = [
    ["A5", "CSR_NS", 18, "MISC_CO", "BOND", 5, 200_000],
    ["A6", "CSR_NS", 18, "MISC_CO2", "BOND", 5, -150_000],
]


@pytest.mark.parametrize("rows, alt_used", [(CSR_ALT_ROWS, True), (CSR_ALT_ROWS + CSR_OTHER_ROWS, False)],
                         ids=["alternative-sb", "other-bucket-in-radicand"])
def test_alternative_sb_and_other_bucket_reconcile(lo_default_path, tmp_path, rows, alt_used):
    wb = openpyxl.load_workbook(lo_default_path)
    ws = wb["In_Delta"]
    ws.delete_rows(FIRST_DATA_ROW, ws.max_row)
    for r, values in enumerate(rows, start=FIRST_DATA_ROW):
        for c, v in enumerate(values, start=FIRST_COL):
            ws.cell(r, c).value = v
    source = tmp_path / "csr-in.xlsx"
    wb.save(source)
    out = tmp_path / "csr-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []
    csr = {r[2]: r for r in sheet_rows(result, "Out_RiskClass") if r[:2] == ("CSR_NS", "DELTA")}
    assert (csr["MEDIUM"][5] == "Y") is alt_used
    k1 = 15_000 * math.sqrt(2.7)
    k2 = math.sqrt(20_000**2 + 18_000**2 + 2 * 0.35 * 0.65 * 20_000 * 18_000)
    if alt_used:
        s1, s2 = min(30_000.0, k1), max(-38_000.0, -k2)
        assert csr["MEDIUM"][3] == pytest.approx(math.sqrt(k1**2 + k2**2 + 2 * 0.75 * s1 * s2))
    else:
        radicand = k1**2 + k2**2 + 42_000**2 + 2 * 0.75 * 30_000 * -38_000
        assert csr["MEDIUM"][3] == pytest.approx(math.sqrt(radicand))


def test_csr_sub_buckets_reconcile(lo_default_path, tmp_path):
    # CRR Article 325ah, Table 4: bucket 10 weighs 1.5% (10A) or 2.5% (10B), aggregated in bucket
    # 10; a delta row in bucket 10 without the step is rejected, vega and curvature take bucket 10.
    wb = openpyxl.load_workbook(lo_default_path)
    rows: dict[str, list[list[Any]]] = {
        "In_Delta": [["S1", "CSR_NS", "10A", "COVERED_A", "BOND", 5, 1_000_000],
                     ["S2", "CSR_NS", "10b", "COVERED_B", "CDS", 3, -600_000],
                     ["S3", "CSR_NS", 10, "COVERED_C", "BOND", 5, 1_000_000]],
        "In_Vega": [["S4", "CSR_NS", "10A", "COVERED_A", "BOND", 1, None, 40_000],
                    ["S5", "CSR_NS", 10, "COVERED_C", "BOND", 1, None, 20_000]],
        "In_Curvature": [["S6", "CSR_NS", "10B", "COVERED_B", "BOND", -3_000, 2_000, None]],
    }
    for sheet, values in rows.items():
        ws = wb[sheet]
        ws.delete_rows(FIRST_DATA_ROW, ws.max_row)
        for r, line in enumerate(values, start=FIRST_DATA_ROW):
            for c, v in enumerate(line, start=FIRST_COL):
                ws.cell(r, c).value = v
    source = tmp_path / "sub-in.xlsx"
    wb.save(source)
    out = tmp_path / "sub-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []
    errors = log_rows(result, "ERROR")
    assert len(errors) == 1 and "SBM-CSR-SUBBUCKET" in errors[0] and "10A, 10B" in str(errors[0][2]), errors
    buckets = {(r[0], r[1], str(r[3])) for r in sheet_rows(result, "Out_Buckets") if r[0] == "CSR_NS"}
    assert {b for _, _, b in buckets} == {"10"}
    csr = {r[2]: r for r in sheet_rows(result, "Out_RiskClass") if r[:2] == ("CSR_NS", "DELTA")}
    a, b = 15_000.0, -15_000.0  # 1.5% x 1,000,000 and 2.5% x -600,000
    rho = 0.35 * 0.65 * 0.999
    assert csr["MEDIUM"][3] == pytest.approx(math.sqrt(a * a + b * b + 2 * rho * a * b))


CSR_SEC_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [["Q1", "CSR_SEC_NCTP", 1, "T_A", "BOND", 5, 100_000], ["Q2", "CSR_SEC_NCTP", 1, "T_A", "CDS", 3, -50_000],
                 ["Q3", "CSR_SEC_NCTP", 2, "T_C", None, 5, -100_000], ["Q4", "CSR_SEC_NCTP", 25, "T_X", "BOND", 5, 100_000],
                 ["Q5", "CSR_SEC_NCTP", 25, "T_Y", "CDS", 1, -40_000]],
    "In_Vega": [["Q6", "CSR_SEC_NCTP", 1, "T_A", "BOND", 1, None, 100_000], ["Q7", "CSR_SEC_NCTP", 1, "T_B", None, 5, None, -80_000],
                ["Q8", "CSR_SEC_NCTP", 25, "T_X", None, 1, None, 30_000]],
    "In_Curvature": [["Q9", "CSR_SEC_NCTP", 1, "T_A", "BOND", 10_000, -5_000, None],
                     ["Q10", "CSR_SEC_NCTP", 1, "T_B", "CDS", -3_000, 6_000, None],
                     ["Q11", "CSR_SEC_NCTP", 25, "T_X", None, 3_000, -2_000, None]],
}


@pytest.mark.parametrize("added", [True, False])
def test_csr_sec_reconciles_with_the_other_bucket_added_or_inside(lo_default_path, tmp_path, added):
    # CRR Articles 325am-325ao (#538): Table 7 weights, the tranche, tenor and basis correlations,
    # gamma 0%, and bucket 25 added outside the square root while OTHER_ADDED is TRUE
    def edit(wb):
        set_table_value(wb, "P_CSR_SEC", "CSR_SEC_NCTP_PARAMS", "OTHER_ADDED", 2, added)

    result = run_rows(lo_default_path, tmp_path, f"csr-sec-{added}", CSR_SEC_ROWS, edit)
    assert reconcile(result) == []
    assert log_rows(result, "ERROR") == []
    notes = {(r[1], str(r[3])): r[7] for r in sheet_rows(result, "Out_Buckets") if r[0] == "CSR_SEC_NCTP" and r[2] == "MEDIUM"}
    assert notes[("DELTA", "25")] == ("OTHER;ADDED" if added else "OTHER")
    assert notes[("CURVATURE", "25")] == ("UP;OTHER;ADDED" if added else "UP;OTHER")
    k1 = math.sqrt(900**2 + 450**2 - 2 * 0.8 * 0.999 * 900 * 450)
    inside = k1**2 + 1_500**2
    expected = math.sqrt(inside) + 4_900 if added else math.sqrt(inside + 4_900**2)
    assert capital(result, "CSR_SEC_NCTP", "DELTA") == pytest.approx(expected)


CSR_CTP_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [["P1", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 5, 100_000], ["P2", "CSR_SEC_CTP", 4, "BANK_X", "CDS", 3, -50_000],
                 ["P3", "CSR_SEC_CTP", 13, "BANK_Z", None, 5, -50_000], ["P4", "CSR_SEC_CTP", 18, "OTHER_U", "BOND", 5, 50_000],
                 ["P5", "CSR_SEC_CTP", 18, "OTHER_V", "CDS", 1, -30_000]],
    "In_Vega": [["P6", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 1, None, 100_000], ["P7", "CSR_SEC_CTP", 4, "BANK_Y", None, 5, None, -80_000],
                ["P8", "CSR_SEC_CTP", 18, "OTHER_U", None, 1, None, 30_000]],
    "In_Curvature": [["P9", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 10_000, -5_000, None],
                     ["P10", "CSR_SEC_CTP", 4, "BANK_Y", "CDS", -3_000, 6_000, None],
                     ["P11", "CSR_SEC_CTP", 13, "BANK_Z", None, 3_000, -2_000, None]],
}


def test_csr_ctp_reconciles_with_the_rating_and_sector_gamma(lo_default_path, tmp_path):
    # CRR Articles 325ak and 325al (#539): Table 6 weights, the name, tenor and basis correlations
    # of Article 325ai with a basis of 99.00%, the gamma of Article 325aj (rating factor 50% between
    # buckets 4 and 13, same sector), and bucket 18 as a simple sum inside the square root
    result = run_rows(lo_default_path, tmp_path, "csr-ctp", CSR_CTP_ROWS)
    assert reconcile(result) == []
    assert log_rows(result, "ERROR") == []
    notes = {(r[1], str(r[3])): r[7] for r in sheet_rows(result, "Out_Buckets") if r[0] == "CSR_SEC_CTP" and r[2] == "MEDIUM"}
    assert notes[("DELTA", "18")] == "OTHER"
    k4 = math.sqrt(8_000**2 + 4_000**2 - 2 * 0.65 * 0.99 * 8_000 * 4_000)
    expected = math.sqrt(k4**2 + 8_000**2 + 10_400**2 + 2 * 0.5 * 4_000 * -8_000)
    assert capital(result, "CSR_SEC_CTP", "DELTA") == pytest.approx(expected)


def test_in_workbook_regression_test_passes(lo_default_run):
    ws = lo_default_run["Test_Expected"]
    assert str(ws["C3"].value).startswith("Result: PASS")
    statuses = [r[4] for r in ws.iter_rows(min_row=7, min_col=FIRST_COL, values_only=True) if r[0]]
    assert len(statuses) == 76 and set(statuses) == {"PASS"}


def test_workbook_layout(lo_default_run):
    expected = [
        "Cover", "Home", "Control", "Results", "In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO",
        "Import_Delta", "Import_Vega", "Import_Curvature", "Import_DRC", "Import_DRC_SEC", "Import_RRAO", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC", "Log", "P_General", "P_GIRR", "P_CSR", "P_CSR_SEC",
        "P_EQ", "P_COM", "P_FX", "P_DRC", "P_RRAO", "Test_Expected", "README",
    ]
    # The delivered parameters follow, on a hidden sheet (#534)
    assert lo_default_run.sheetnames == [*expected, "Delivered"]
    assert lo_default_run["Delivered"].sheet_state == "hidden"


def test_rewritten_outputs_keep_the_workbook_style(lo_default_run):
    # Clear outputs resets the cells to the Normal style; every output cell a
    # run writes is Aptos, vertically centered, under a navy header (#206)
    for name in ("Results", "Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC", "Out_DRC_SEC", "Log"):
        ws = lo_default_run[name]
        assert ws["C5"].fill.fgColor.rgb == "FF1F3864", name
        assert ws["C5"].font.sz == 11, name                       # headers are 11 pt (#351)
        for row in ws.iter_rows(min_row=5, max_row=min(ws.max_row, 40), min_col=FIRST_COL, max_col=FIRST_COL + 5):
            for cell in row:
                if cell.value not in (None, ""):
                    assert cell.font.name == "Aptos", (name, cell.coordinate, cell.font.name)
                    assert cell.alignment.vertical == "center", (name, cell.coordinate)
    results = lo_default_run["Results"]
    binding = [c for c in results["C"] if c.value == "Binding correlation scenario"][0]
    assert results.cell(binding.row, FIRST_COL + 2).alignment.horizontal == "right"


# --------------------------------------------------------------------------
# Parameters written by M_Setup vs the independently typed defaults
# --------------------------------------------------------------------------
def test_parameter_sheets_match_regulatory_defaults(lo_default_run):
    got = ref.params_from_workbook(lo_default_run)
    exp = reg.build_params()
    assert (got.reporting_ccy, got.girr_specified_on, got.fx_specified_on) == ("EUR", True, True)
    assert (got.girr_specified_on, got.fx_specified_on) == (exp.girr_specified_on, exp.fx_specified_on)
    assert (got.sbm_multiplier, got.market_risk_multiplier) == (0.9, 1.0)
    assert (got.sbm_multiplier, got.market_risk_multiplier) == (exp.sbm_multiplier, exp.market_risk_multiplier)
    assert (got.com_spot_tenor, got.offshore_ccy_map) == ("CRR", True) == (exp.com_spot_tenor, exp.offshore_ccy_map)
    assert got.currencies == exp.currencies
    assert (got.currency_map, got.currency_map_com) == (exp.currency_map, exp.currency_map_com)
    assert not (set(got.currency_map) | set(got.currency_map_com)) & got.currencies
    assert got.girr_rw == pytest.approx(exp.girr_rw)
    assert got.girr == pytest.approx(exp.girr)
    assert got.girr_specified == exp.girr_specified
    assert got.girr_inflation_factor == exp.girr_inflation_factor == "CURRENCY"
    assert got.girr_xccy_bases == exp.girr_xccy_bases
    assert got.girr_gamma_pairs == pytest.approx(exp.girr_gamma_pairs)
    assert got.csr_buckets == exp.csr_buckets
    assert got.csr == pytest.approx(exp.csr)
    assert got.csr_sector == pytest.approx(exp.csr_sector)
    assert got.csr_rating == pytest.approx(exp.csr_rating)
    assert set(got.eq_buckets) == set(exp.eq_buckets)
    for b in exp.eq_buckets:
        assert got.eq_buckets[b]["type"] == exp.eq_buckets[b]["type"]
        assert got.eq_buckets[b]["rw_spot"] == pytest.approx(exp.eq_buckets[b]["rw_spot"])
        assert got.eq_buckets[b]["rw_repo"] == pytest.approx(exp.eq_buckets[b]["rw_repo"])
        assert got.eq_buckets[b]["rho"] == pytest.approx(exp.eq_buckets[b]["rho"])
    assert got.eq_gamma == pytest.approx(exp.eq_gamma)
    assert set(got.com_buckets) == set(exp.com_buckets)
    for b, v in exp.com_buckets.items():
        assert got.com_buckets[b]["rw"] == pytest.approx(v["rw"])
        assert got.com_buckets[b]["rho"] == pytest.approx(v["rho"])
        assert got.com_buckets[b]["div"] == pytest.approx(v["div"])
    assert got.com == pytest.approx(exp.com)
    assert got.com_gamma == pytest.approx(exp.com_gamma)
    assert got.fx == pytest.approx(exp.fx)
    assert got.fx_pairs == exp.fx_pairs and len(got.fx_pairs) == 202
    assert got.fx_first_order_crosses is exp.fx_first_order_crosses is False
    assert got.fx_rw_pairs == exp.fx_rw_pairs
    assert got.drc_rw == pytest.approx(exp.drc_rw)
    assert got.drc_seniority == exp.drc_seniority
    assert got.drc == pytest.approx(exp.drc)
    assert got.drc_equity_any_maturity is exp.drc_equity_any_maturity is False
    assert got.drc_buckets == exp.drc_buckets
    assert got.drc_sec == pytest.approx(exp.drc_sec) == {"RW_FACTOR": 0.08, "ACTP_NEGATIVE_FACTOR": 0.5}
    assert got.drc_sec_buckets == exp.drc_sec_buckets and len(got.drc_sec_buckets) == 45
    assert got.rrao_rw == pytest.approx(exp.rrao_rw) and len(got.rrao_rw) == 7
    assert got.rrao_multiplier == pytest.approx(exp.rrao_multiplier)
    assert got.vertices == exp.vertices
    assert sorted(got.vega_weights) == sorted(exp.vega_weights)
    assert (got.high_mult, got.low_mult, got.vega_alpha) == (1.25, 0.75, 0.01)


# --------------------------------------------------------------------------
# Discretions switched on and invalid input rows
# --------------------------------------------------------------------------
@pytest.fixture(scope="module")
def lo_variant_run(lo_default_path, tmp_path_factory):
    wb = openpyxl.load_workbook(lo_default_path)
    cases.apply_variant(wb)
    folder = tmp_path_factory.mktemp("lo-variant")
    source = folder / "variant-in.xlsx"
    wb.save(source)
    out = folder / "variant-out.xlsx"
    errors = lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source)
    assert errors == [], errors
    return openpyxl.load_workbook(out, data_only=True)


def test_variant_run_reconciles_with_reference(lo_variant_run):
    assert reconcile(lo_variant_run) == []


def test_variant_run_logs_every_invalid_row(lo_variant_run):
    errors = log_rows(lo_variant_run, "ERROR")
    sources = sorted(r[1] for r in errors)
    assert len(errors) == cases.EXPECTED_ERRORS, errors
    assert sum(s.startswith("In_Delta") for s in sources) == 7
    assert sum(s.startswith("In_DRC") for s in sources) == 7
    assert any("Cash equity maturity" in r[2] for r in errors)
    flag_errors = sorted(r[1] for r in errors if "(RefReportingCcy) must be TRUE, FALSE or blank" in r[2])
    assert len(flag_errors) == 4 and all(s.startswith("In_Curvature") for s in flag_errors), flag_errors
    # BANK_B, split across CORP and SOV, is skipped; BANK_A takes its worst quality (#142)
    assert any("BANK_B has positions in several buckets" in r[2] for r in errors)
    warnings = log_rows(lo_variant_run, "WARN")
    assert len(warnings) == cases.EXPECTED_WARNINGS
    assert any("the worst, CQS3, is used" in r[2] for r in warnings), warnings
    # The variant switches on the FX curvature divisor, which the template leaves off (#534)
    assert [r[5] for r in warnings if r[5].startswith("PARAM-")] == ["PARAM-MODIFIED"]
    drc = {r[0]: r for r in sheet_rows(lo_variant_run, "Out_DRC")}
    assert "BANK_B" not in drc and drc["BANK_A"][2] == "CQS3"
    # #640: every row skipped with an ERROR and each position of BANK_B are left out of the run
    skipped = sum(r[2].endswith("; row skipped") for r in errors)
    bank_b = sum(r[1] == "BANK_B" for r in sheet_rows(lo_variant_run, "In_DRC"))
    summary = {r[0]: r[1] for r in sheet_rows(lo_variant_run, "Out_Summary")}
    assert bank_b > 1 and (summary["RESULT_STATUS"], summary["REJECTED_ROWS"]) == ("INCOMPLETE", skipped + bank_b)


def test_variant_run_applies_discretions(lo_variant_run, lo_default_run):
    # The two sqrt(2) switches are on in the template, as the CRR requires, so the variant
    # leaves the GIRR and FX delta charges as they are
    assert capital(lo_variant_run, "GIRR", "DELTA") == pytest.approx(capital(lo_default_run, "GIRR", "DELTA"))
    assert capital(lo_variant_run, "FX", "DELTA") == pytest.approx(capital(lo_default_run, "FX", "DELTA"))
    # The FX curvature divisor skips the USD row, flagged as referencing EUR (#144)
    fx = fx_curvature_buckets(lo_variant_run)
    assert fx["GBP"][0] == pytest.approx(15_000 / 1.5) and fx["USD"][1] == pytest.approx(-35_000)
    # The Boolean-formatted 2 on JPY shows TRUE, so that row is not divided either
    assert fx["JPY"][0] == pytest.approx(9_000)


def fx_curvature_buckets(wb):
    """{bucket: (Kb, Sb)} for FX curvature in the medium scenario."""
    return {r[3]: r[4:6] for r in sheet_rows(wb, "Out_Buckets") if r[:3] == ("FX", "CURVATURE", "MEDIUM")}


def test_sqrt2_switches_off_multiply_the_girr_and_fx_delta(lo_default_run, lo_default_path, tmp_path):
    # The switches stay on Control. Off, the weights are not divided: the sample GIRR is EUR
    # and USD only, inflation and cross-currency basis included (#136), and every sample FX
    # currency is in a most liquid pair with EUR
    wb = openpyxl.load_workbook(lo_default_path)
    for code in ("GIRR_SPECIFIED_CCY_DISCRETION", "FX_SPECIFIED_PAIR_DISCRETION"):
        set_table_value(wb, "Control", "SETTINGS", code, 2, False)
    source = tmp_path / "switches-off-in.xlsx"
    wb.save(source)
    out = tmp_path / "switches-off-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []
    for rc in ("GIRR", "FX"):
        assert capital(result, rc, "DELTA") == pytest.approx(capital(lo_default_run, rc, "DELTA") * math.sqrt(2))


# --------------------------------------------------------------------------
# GIRR and FX parameters of the CRR (docs/crr3-differences.md, G1-G4 and F1-F3)
# --------------------------------------------------------------------------
GIRR_FX_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [["G1", "GIRR", "EUR", "HICP", "INFLATION", None, 1_000_000],
                 ["G2", "GIRR", "EUR", "FR_CPI", "INFLATION", None, -400_000],
                 ["G3", "GIRR", "GBP", "EUR", "XCCY", None, 500_000],
                 ["G4", "GIRR", "GBP", "JPY", "XCCY", None, 9_000_000],
                 ["G5", "GIRR", "DKK", "CIBOR", "YIELD", 10, -1_000_000],
                 ["G6", "GIRR", "EUR", "ESTR", "YIELD", 10, 1_000_000],
                 ["F1", "FX", "DKK", "DKK", None, None, 2_000_000],
                 ["F2", "FX", "PLN", "PLN", None, None, 1_000_000]],
    "In_Vega": [["V1", "GIRR", "EUR", "HICP", "INFLATION", 1, None, 300_000],
                ["V2", "GIRR", "EUR", "FR_CPI", "INFLATION", 1, None, -100_000],
                ["V3", "GIRR", "EUR", "GBP", "XCCY", 1, None, 50_000]],
}


def test_girr_and_fx_crr_parameters_reconcile(lo_default_path, tmp_path):
    result = run_rows(lo_default_path, tmp_path, "girr-fx", GIRR_FX_ROWS)
    assert reconcile(result) == []
    # Article 325l(6): a basis over JPY or GBP is not a risk factor; the log names the admitted bases
    errors = log_rows(result, "ERROR")
    assert sorted(r[1].split(" ")[0] for r in errors) == ["In_Delta", "In_Vega"], errors
    assert all("SBM-GIRR-XCCY-BASE" in r and "(EUR, USD)" in str(r[2]) for r in errors), errors
    s2 = math.sqrt(2)
    # Article 325l(5): the two inflation curves of the euro net into one risk factor
    i, y = 0.016 / s2 * 600_000, 11_000.0 / s2
    k_eur, s_eur = math.sqrt(i * i + y * y + 2 * 0.40 * i * y), i + y
    x = 0.016 / s2 * 500_000         # the pound is a most liquid currency
    d = -11_000.0 / s2               # and the krone, an ERM II currency (Article 325bd(5a))
    buckets = bucket_rows(result, "GIRR", "DELTA")
    assert buckets["EUR"] == pytest.approx((k_eur, s_eur))
    assert buckets["GBP"] == pytest.approx((x, x)) and buckets["DKK"] == pytest.approx((-d, d))
    # Article 325ag(2): 80% between the euro and the krone, 50% elsewhere
    cross = 0.80 * s_eur * d + 0.50 * s_eur * x + 0.50 * x * d
    assert capital(result, "GIRR", "DELTA") == pytest.approx(math.sqrt(k_eur**2 + x * x + d * d + 2 * cross))
    assert capital(result, "GIRR", "VEGA") == pytest.approx(200_000.0)  # one inflation risk factor, weight 100%
    # Article 325av(3): the krone weighs its band against the euro; the zloty is in no list
    a, b = 0.0225 * 2_000_000, 0.15 * 1_000_000
    assert bucket_rows(result, "FX", "DELTA") == {"DKK": pytest.approx((a, a)), "PLN": pytest.approx((b, b))}
    assert capital(result, "FX", "DELTA") == pytest.approx(math.sqrt(a * a + b * b + 2 * 0.60 * a * b))


XCCY_OWN_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [["X1", "GIRR", "EUR", "EUR", "XCCY", None, 1_000_000],
                 ["X2", "GIRR", "USD", "USD", "XCCY", None, 1_000_000],
                 ["X3", "GIRR", "GBP", "EUR", "XCCY", None, 500_000],
                 ["X4", "GIRR", "GBP", "USD", "XCCY", None, 300_000]],
    "In_Vega": [["W1", "GIRR", "EUR", "EUR", "XCCY", 1, None, 50_000],
                ["W2", "GIRR", "USD", "USD", "XCCY", 1, None, 50_000],
                ["W3", "GIRR", "GBP", "USD", "XCCY", 1, None, 20_000]],
}


@pytest.mark.parametrize("bases", ["listed", "none"])
def test_girr_cross_currency_basis_over_its_own_currency_is_rejected(lo_default_path, tmp_path, bases):
    # #533: a basis of a currency over itself is a mapping error, whatever GIRR_XCCY_BASES holds
    def edit(wb):
        if bases == "none":
            for base in ("EUR", "USD"):
                set_table_value(wb, "P_GIRR", "GIRR_XCCY_BASES", base, 1, None)

    result = run_rows(lo_default_path, tmp_path, f"xccy-own-{bases}", XCCY_OWN_ROWS, edit)
    assert reconcile(result) == []
    errors = log_rows(result, "ERROR")
    assert sorted(str(r[4]) for r in errors) == ["W1", "W2", "X1", "X2"], errors
    assert all("SBM-GIRR-XCCY-OWN" in r and "is over its own currency" in str(r[2]) for r in errors), errors
    # the pound over the euro and over the US dollar: two risk factors at 0%
    a, b = 0.016 / math.sqrt(2) * 500_000, 0.016 / math.sqrt(2) * 300_000
    assert capital(result, "GIRR", "DELTA") == pytest.approx(math.sqrt(a * a + b * b))
    assert capital(result, "GIRR", "VEGA") == pytest.approx(20_000.0)


def test_girr_and_fx_parameters_carry_other_values(lo_default_path, tmp_path):
    # The same tables hold another regime: one inflation risk factor per curve, any
    # cross-currency basis, first-order crosses, and a pair weight given as a divisor
    def edit(wb):
        set_table_value(wb, "Control", "SETTINGS", "REPORTING_CCY", 2, "DKK")
        set_table_value(wb, "P_GIRR", "GIRR_PARAMS", "INFLATION_RISK_FACTOR", 2, "curve")
        for base in ("EUR", "USD"):
            set_table_value(wb, "P_GIRR", "GIRR_XCCY_BASES", base, 1, None)
        set_table_value(wb, "P_FX", "FX_PARAMS", "FIRST_ORDER_CROSSES", 2, True)
        set_table_value(wb, "P_FX", "FX_RW_PAIRS", "EUR/DKK", 3, 3)
        set_table_value(wb, "P_FX", "FX_RW_PAIRS", "EUR/DKK", 2, "divisor")

    rows = dict(GIRR_FX_ROWS)
    rows["In_Delta"] = GIRR_FX_ROWS["In_Delta"][:6] + [["F1", "FX", "EUR", "EUR", None, None, 2_000_000],
                                                      ["F2", "FX", "AUD", "AUD", None, None, 1_000_000],
                                                      ["F3", "FX", "PLN", "PLN", None, None, 1_000_000]]
    result = run_rows(lo_default_path, tmp_path, "girr-fx-other", rows, edit)
    assert reconcile(result) == []
    assert log_rows(result, "ERROR") == []
    s2 = math.sqrt(2)
    i1, i2, y = 0.016 / s2 * 1_000_000, 0.016 / s2 * -400_000, 11_000.0 / s2
    k_eur = math.sqrt(i1 * i1 + i2 * i2 + y * y + 2 * (0.999 * i1 * i2 + 0.40 * i1 * y + 0.40 * i2 * y))
    buckets = bucket_rows(result, "GIRR", "DELTA")
    assert buckets["EUR"] == pytest.approx((k_eur, i1 + i2 + y))
    x1, x2 = 0.016 / s2 * 500_000, 0.016 / s2 * 9_000_000
    assert buckets["GBP"] == pytest.approx((math.sqrt(x1 * x1 + x2 * x2), x1 + x2))  # two bases, 0% between them
    assert buckets["DKK"] == pytest.approx((11_000.0 / s2, -11_000.0 / s2))         # the domestic currency
    # EUR/DKK: 15% / 3; AUD/DKK: a cross of USD/AUD and USD/DKK; the zloty is in no list
    fx = bucket_rows(result, "FX", "DELTA")
    assert fx["EUR"][0] == pytest.approx(0.05 * 2_000_000)
    assert fx["AUD"][0] == pytest.approx(0.15 / s2 * 1_000_000) and fx["PLN"][0] == pytest.approx(0.15 * 1_000_000)


def append_table_row(wb, sheet, tag, values):
    """Write values on the first blank row below the data rows of table [tag]."""
    ws = wb[sheet]
    start = next(row[0].row for row in ws.iter_rows(min_col=FIRST_COL, max_col=FIRST_COL)
                 if isinstance(row[0].value, str) and row[0].value.startswith(f"[{tag}]"))
    row = start + 2
    while ws.cell(row, FIRST_COL).value not in (None, ""):
        row += 1
    for offset, value in enumerate(values):
        ws.cell(row, FIRST_COL + offset).value = value


def test_girr_and_fx_buckets_are_currencies_of_the_table(lo_default_path, tmp_path):
    # #532: a GIRR or FX bucket must be a currency of CURRENCIES on P_General. A mistyped code
    # is skipped with SBM-BUCKET-INVALID in delta, vega and curvature; a code added as a row,
    # ZWL, which ISO 4217 no longer lists, is accepted as its own bucket
    rows = {
        "In_Delta": [["K1", "GIRR", "ZWL", "ZWL_OIS", "YIELD", 5, 1_000_000],
                     ["K2", "GIRR", "EUT", "ESTR", "YIELD", 5, 1_000_000],
                     ["K3", "FX", "zwl", "ZWL", None, None, 1_000_000],
                     ["K4", "FX", "USX", "USX", None, None, 1_000_000]],
        "In_Vega": [["K5", "GIRR", "ZWL", "ZWL_OIS", None, 1, 5, 100_000],
                    ["K6", "FX", "XDR", "XDR", None, 1, None, 100_000]],
        "In_Curvature": [["K7", "FX", "ZWL", "ZWL", None, 1000, 800, None],
                         ["K8", "GIRR", "EUT", "ESTR", None, 1000, 800, None]],
    }

    def edit(wb):
        append_table_row(wb, "P_General", "CURRENCIES", ["ZWL", "Zimbabwe Dollar"])

    result = run_rows(lo_default_path, tmp_path, "currencies", rows, edit)
    assert reconcile(result) == []
    found = [(r[4], r[5], r[6]) for r in log_rows(result, "ERROR")]
    assert found == [(ref_id, "SBM-BUCKET-INVALID", "Bucket") for ref_id in ("K2", "K4", "K6", "K8")]
    assert set(bucket_rows(result, "GIRR", "DELTA")) == {"ZWL"}
    assert set(bucket_rows(result, "FX", "DELTA")) == {"ZWL"}
    assert set(bucket_rows(result, "GIRR", "VEGA")) == {"ZWL"}
    assert set(bucket_rows(result, "FX", "CURVATURE")) == {"ZWL"}
    assert bucket_rows(result, "GIRR", "CURVATURE") == {} and bucket_rows(result, "FX", "VEGA") == {}


def test_currency_map_reads_offshore_codes_and_skips_metals(lo_default_path, tmp_path):
    # #640: CURRENCY_MAP on P_General reads CNH as CNY in GIRR and FX (CRR Article 325q(4)), the
    # GIRR curves keeping their qualifier, and skips a precious metal named as a GIRR or FX
    # bucket, which belongs to commodity bucket 7 (CRR Article 325as, Table 9). CNH added to
    # CURRENCIES as well gets a warning, and the map prevails. Validate inputs runs first, so the
    # run must count its mapped rows afresh.
    rows = {
        "In_Delta": [["M1", "GIRR", "CNH", "CNH_OIS", "YIELD", 5, 1_000_000],
                     ["M2", "GIRR", "CNY", "CNY_REPO", "YIELD", 5, 500_000],
                     ["M3", "FX", "cnh", "CNH", None, None, 1_000_000],
                     ["M4", "FX", "CNY", "CNY", None, None, -400_000],
                     ["M5", "FX", "XAU", "XAU", None, None, 1_000_000],
                     ["M6", "COM", 7, "XAU", "LONDON", 0.25, 1_000_000]],
        "In_Vega": [["M7", "FX", "CNH", "CNH", None, 1, None, 100_000]],
        "In_Curvature": [["M8", "GIRR", "XAG", "XAG_LEASE", None, 1000, 800, None]],
    }

    def edit(wb):
        append_table_row(wb, "P_General", "CURRENCIES", ["CNH", "Offshore yuan"])

    result = run_rows(lo_default_path, tmp_path, "currency-map", rows, edit,
                      macros=("M_Main.ValidateInputs_Silent", "M_Main.RunFRTB_Silent"))
    assert reconcile(result) == []
    errors = [(r[4], r[5], r[6]) for r in log_rows(result, "ERROR")]
    assert errors == [("M5", "SBM-METAL-INVALID", "Bucket"), ("M8", "SBM-METAL-INVALID", "Bucket")]
    assert "enter it as a COM row of bucket 7" in log_rows(result, "ERROR")[0][2]
    warnings = [(r[1], r[4], r[5]) for r in log_rows(result, "WARN")]
    assert warnings == [("P_General", "CNH", "PARAM-CURRENCY-MAPPED"), ("P_General", "CNH", "PARAM-ADDED")]
    mapped = [r for r in log_rows(result, "INFO") if r[5] == "SBM-CCY-MAPPED"]
    assert [(r[1], r[4]) for r in mapped] == [("In_Delta, In_Vega", "CNH")]
    assert mapped[0][2] == ("CNH is read as CNY (CURRENCY_MAP, P_General) on 3 rows; GIRR curves keep their "
                            "qualifier, so distinct curves stay distinct")
    p = ref.params_from_workbook(result)
    assert ref.mapped_codes(p, ref.inputs_from_workbook(result)) == {"CNH": ("CNY", 3, ["In_Delta", "In_Vega"], True)}
    counts = {(r[0], r[1], str(r[3])): r[6] for r in sheet_rows(result, "Out_Buckets") if r[2] == "MEDIUM"}
    assert counts[("GIRR", "DELTA", "CNY")] == 2  # two curves, two risk factors
    assert counts[("FX", "DELTA", "CNY")] == 1    # CNH and CNY net into one risk factor
    assert counts[("FX", "VEGA", "CNY")] == 1 and counts[("COM", "DELTA", "7")] == 1
    assert not any("CNH" in key or "XAU" in key or "XAG" in key for key in counts)
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert (summary["RESULT_STATUS"], summary["REJECTED_ROWS"]) == ("INCOMPLETE", 2)


def test_offshore_codes_stay_apart_with_the_map_off(lo_default_path, tmp_path):
    # #669: OFFSHORE_CCY_MAP = FALSE reads CNH as CNH: a GIRR or FX row of CNH is skipped as an invalid
    # bucket while CURRENCIES does not list it, and a metal is still skipped as a metal
    rows = {
        "In_Delta": [["M1", "GIRR", "CNH", "CNH_OIS", "YIELD", 5, 1_000_000],
                     ["M2", "FX", "CNH", "CNH", None, None, 1_000_000],
                     ["M3", "FX", "CNY", "CNY", None, None, -400_000],
                     ["M4", "FX", "XAU", "XAU", None, None, 1_000_000]],
    }

    def edit(wb):
        set_table_value(wb, "Control", "SETTINGS", "OFFSHORE_CCY_MAP", 2, False)

    result = run_rows(lo_default_path, tmp_path, "currency-map-off", rows, edit)
    assert reconcile(result) == []
    errors = [(r[4], r[5]) for r in log_rows(result, "ERROR")]
    assert errors == [("M1", "SBM-BUCKET-INVALID"), ("M2", "SBM-BUCKET-INVALID"), ("M4", "SBM-METAL-INVALID")]
    assert not [r for r in log_rows(result, "INFO") if r[5] == "SBM-CCY-MAPPED"]
    treatment = [r[2] for r in log_rows(result, "INFO") if r[5] == "RUN-TREATMENT"]
    assert treatment == ["Treatments: COM_SPOT_TENOR CRR, OFFSHORE_CCY_MAP FALSE"]
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert (summary["COM_SPOT_TENOR"], summary["OFFSHORE_CCY_MAP"]) == ("CRR", "FALSE")
    assert (summary["RESULT_STATUS"], summary["REJECTED_ROWS"]) == ("INCOMPLETE", 3)
    counts = {(r[0], r[1], str(r[3])): r[6] for r in sheet_rows(result, "Out_Buckets") if r[2] == "MEDIUM"}
    assert list(counts) == [("FX", "DELTA", "CNY")]


def test_the_reference_takes_girr_and_fx_buckets_from_the_currency_table():
    p = reg.build_params()
    assert ref._bucket_valid(p, "GIRR", "EUR") and ref._bucket_valid(p, "FX", "USD")
    assert not ref._bucket_valid(p, "GIRR", "EUT") and not ref._bucket_valid(p, "FX", "ZWL")
    assert not ref._bucket_valid(p, "FX", "EUR")  # the reporting currency is not an FX bucket
    p.currencies.add("ZWL")
    assert ref._bucket_valid(p, "GIRR", "ZWL") and ref._bucket_valid(p, "FX", "ZWL")


# --------------------------------------------------------------------------
# Commodity parameters of the CRR (docs/crr3-differences.md, M1-M4, O5 and O6)
# --------------------------------------------------------------------------
COM_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [["M1", "COM", 3, "POWER_DE", "EEX", 1, 100_000],
                 ["M2", "COM", "3A", "EUA", "ICE", 1, 1_000_000],
                 ["M3", "COM", "3a", "EUA", "ICE", 2, -1_000_000],
                 ["M4", "COM", "3B", "CCA", "ICE", 1, 100_000],
                 ["M5", "COM", 7, "GOLD", "LONDON", 0, 1_000_000],
                 ["M6", "COM", 7, "GOLD", "LONDON", 0.25, -400_000],
                 ["M7", "COM", "3C", "X", "Y", 1, 5],
                 ["M8", "COM", 11, "OTHER", "X", 1, 100_000]],
    "In_Vega": [["V1", "COM", "3A", "EUA", None, 1, None, 50_000]],
    "In_Curvature": [["C1", "COM", "3B", "CCA", None, 2_000, 1_000, None]],
}


def test_commodity_crr_parameters_reconcile(lo_default_path, tmp_path):
    result = run_rows(lo_default_path, tmp_path, "commodity", COM_ROWS)
    assert reconcile(result) == []
    # 3C is no row of COM_BUCKETS
    errors = log_rows(result, "ERROR")
    assert len(errors) == 1 and errors[0][1] == f"In_Delta row {FIRST_DATA_ROW + 6}", errors
    # Article 325p(2) has no 0-year vertex: the spot row goes to 0.25 years (O6), with a warning
    warnings = log_rows(result, "WARN")
    assert len(warnings) == 1 and warnings[0][1] == f"In_Delta row {FIRST_DATA_ROW + 4}", warnings
    assert "SBM-COM-SPOT-VERTEX" in warnings[0] and "0.25-year vertex" in str(warnings[0][2]), warnings
    buckets = bucket_rows(result, "COM", "DELTA")
    assert list(buckets) == ["3", "3A", "3B", "7", "11"]     # a label with letters follows its number
    # Article 325as, Table 9: 60%, 40% and 60%; Article 495r: 99% / 99.1% between two tenors in 3A
    k3a = math.sqrt(2 * 400_000.0**2 * (1 - 0.99 / 0.991))
    assert buckets["3"] == pytest.approx((60_000, 60_000)) and buckets["3B"] == pytest.approx((60_000, 60_000))
    assert buckets["3A"][0] == pytest.approx(k3a) and buckets["3A"][1] == pytest.approx(0, abs=1e-6)
    assert buckets["7"] == pytest.approx((120_000, 120_000))    # the spot row nets with the 0.25-year row
    assert buckets["11"] == pytest.approx((50_000, 50_000))
    # Article 325au: 20% within buckets 1 to 10, 3A and 3B included (O5); 0% with bucket 11
    cross = 0.20 * (60_000 * 60_000 + 2 * 60_000 * 120_000)
    k2 = 2 * 60_000**2 + k3a**2 + 120_000**2 + 50_000**2
    assert capital(result, "COM", "DELTA") == pytest.approx(math.sqrt(k2 + 2 * cross))
    assert capital(result, "COM", "VEGA") == pytest.approx(50_000.0)
    assert list(bucket_rows(result, "COM", "CURVATURE")) == ["3B"]


def test_commodity_parameters_carry_other_values(lo_default_path, tmp_path):
    # The same tables hold another regime: a 0-year vertex, so a spot sensitivity stays there, and
    # no divisor of the tenor correlation
    def edit(wb):
        set_table_value(wb, "P_General", "VERTICES", "COM_TENORS", 2, "0,0.25,0.5,1,2,3,5,10,15,20,30")
        set_table_value(wb, "P_COM", "COM_PARAMS", "SPOT_VERTEX", 2, 0)
        set_table_value(wb, "P_COM", "COM_BUCKETS", "3A", 5, 1)

    result = run_rows(lo_default_path, tmp_path, "commodity-other", COM_ROWS, edit)
    assert reconcile(result) == []
    # Only the three parameters that differ from the delivered values warn (#534)
    assert len(log_rows(result, "ERROR")) == 1
    assert [r[5] for r in log_rows(result, "WARN")] == ["PARAM-MODIFIED"] * 3
    buckets = bucket_rows(result, "COM", "DELTA")
    assert buckets["3A"][0] == pytest.approx(math.sqrt(2 * 400_000.0**2 * (1 - 0.99)))
    a, b = 200_000.0, -80_000.0
    assert buckets["7"] == pytest.approx((math.sqrt(a * a + b * b + 2 * 0.99 * a * b), a + b))


def test_mar_treatment_keeps_the_commodity_spot_row_at_0(lo_default_path, tmp_path):
    # #669: COM_SPOT_TENOR = MAR keeps the spot row at 0, the first vertex of MAR21.13, with no 0 in
    # COM_TENORS and no SBM-COM-SPOT-VERTEX warning: the same result as the other regime above
    def edit(wb):
        set_table_value(wb, "Control", "SETTINGS", "COM_SPOT_TENOR", 2, "mar")

    result = run_rows(lo_default_path, tmp_path, "commodity-mar", COM_ROWS, edit)
    assert reconcile(result) == []
    assert ref.params_from_workbook(result).com_spot_tenor == "MAR"
    assert [r[5] for r in log_rows(result, "WARN")] == ["PARAM-MODIFIED"]
    a, b = 200_000.0, -80_000.0
    assert bucket_rows(result, "COM", "DELTA")["7"] == pytest.approx((math.sqrt(a * a + b * b + 2 * 0.99 * a * b), a + b))
    treatment = [r[2] for r in log_rows(result, "INFO") if r[5] == "RUN-TREATMENT"]
    assert treatment == ["Treatments: COM_SPOT_TENOR MAR, OFFSHORE_CCY_MAP TRUE"]
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert (summary["COM_SPOT_TENOR"], summary["OFFSHORE_CCY_MAP"]) == ("MAR", "TRUE")


def test_an_unknown_spot_treatment_stops_the_run(lo_default_path, tmp_path):
    def edit(wb):
        set_table_value(wb, "Control", "SETTINGS", "COM_SPOT_TENOR", 2, "BASEL")

    result = run_rows(lo_default_path, tmp_path, "commodity-basel", COM_ROWS, edit)
    failed = [r[2] for r in log_rows(result, "ERROR") if r[5] == "RUN-FAILED"]
    assert len(failed) == 1 and "COM_SPOT_TENOR must be CRR or MAR" in failed[0]


VEGA_ROWS: dict[str, list[list[Any]]] = {
    "In_Vega": [["V1", "EQ", 1, "A", None, 1, None, 100_000],
                ["V2", "EQ", 9, "B", None, 1, None, 100_000],
                ["V3", "EQ", 12, "IDX", None, 1, None, 100_000],
                ["V4", "GIRR", "EUR", "EUR-OIS", "YIELD", 1, 5, 100_000]],
}


def test_vega_risk_weights_reconcile(lo_default_path, tmp_path):
    # CRR Article 325ax(2), Table 1: 77.78% for equity large cap and indices, 100% elsewhere
    result = run_rows(lo_default_path, tmp_path, "vega", VEGA_ROWS)
    assert reconcile(result) == [] and log_rows(result, "ERROR") == []
    buckets = bucket_rows(result, "EQ", "VEGA")
    assert buckets["1"] == pytest.approx((77_780, 77_780)) and buckets["12"] == pytest.approx((77_780, 77_780))
    assert buckets["9"] == pytest.approx((100_000, 100_000))
    assert capital(result, "GIRR", "VEGA") == pytest.approx(100_000)


def test_vega_risk_weights_carry_other_values(lo_default_path, tmp_path):
    # The table holds the weights themselves; a bucket with its own row does not take the * row
    def edit(wb):
        set_table_value(wb, "P_General", "VEGA_RW", "EQ", 3, 0.5)       # the first EQ row is the * row
        set_table_value(wb, "P_General", "VEGA_RW", "GIRR", 3, 0.8)

    result = run_rows(lo_default_path, tmp_path, "vega-other", VEGA_ROWS, edit)
    assert reconcile(result) == []
    buckets = bucket_rows(result, "EQ", "VEGA")
    assert buckets["1"] == pytest.approx((50_000, 50_000)) and buckets["12"] == pytest.approx((50_000, 50_000))
    assert buckets["9"] == pytest.approx((100_000, 100_000))
    assert capital(result, "GIRR", "VEGA") == pytest.approx(80_000)


def put_rows(wb, sheet, rows):
    """Replace the data rows of an input sheet."""
    ws = wb[sheet]
    ws.delete_rows(FIRST_DATA_ROW, ws.max_row)
    for r, line in enumerate(rows, start=FIRST_DATA_ROW):
        for c, v in enumerate(line, start=FIRST_COL):
            ws.cell(r, c).value = v


DRC_ROWS: list[list[Any]] = [
    ["J1", "STATE_A", "SOV", "ZERO_RW", "SENIOR", 1_000_000, 1_000_000, 1, None],    # Article 325y(2)
    ["J2", "STATE_B", "SOV", "CQS3", "SENIOR", 1_000_000, 1_000_000, 1, None],
    ["J3", "STATE_C", "SOV", "CQS3", "SENIOR", -1_000_000, -1_000_000, 1, None],
    ["J4", "REGION_A", "LGM", "CQS1", "SENIOR", 2_000_000, 2_000_000, 1, None],      # 0.5%, not the 2% of AA
    ["J5", "CORP_A", "CORP", "CQS5", "EQUITY", 1_000_000, 1_000_000, 0.5, None],     # a cash equity at six months
    ["J6", "CORP_B", "CORP", "AA", "SENIOR", 1_000_000, 1_000_000, 1, None],         # not a credit quality of Table 2
]


def test_drc_crr_parameters_reconcile(lo_default_path, tmp_path):
    # CRR Article 325y(1) and (2): weights by credit quality step, 0% for ZERO_RW; a cash equity
    # between three months and one year is rejected (Article 325x(4))
    result = run_rows(lo_default_path, tmp_path, "drc", {}, lambda wb: put_rows(wb, "In_DRC", DRC_ROWS))
    assert reconcile(result) == []
    errors = sorted((r[1], r[2]) for r in log_rows(result, "ERROR"))
    assert [source for source, _ in errors] == ["In_DRC row 10", "In_DRC row 11"]
    assert "Cash equity maturity must be three months or at least one year (CRR Article 325x(4))" in errors[0][1]
    assert "Unknown credit quality 'AA'" in errors[1][1]
    drc = {r[0]: r for r in sheet_rows(result, "Out_DRC")}
    assert [drc[name][3] for name in ("STATE_A", "STATE_B", "REGION_A")] == pytest.approx([0, 0.06, 0.005])
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    hbr = 1_500_000 / 2_250_000
    assert summary["DRC_NONSEC"] == pytest.approx(0.06 * 750_000 * (1 - hbr) + 0.005 * 1_500_000)



SEC_ROWS: list[list[Any]] = [
    ["S1", "NCTP", "P1", "A", "CORPORATE", "", 15, None, 1_000_000, 2, "Y"],       # capped at its fair value
    ["S2", "NCTP", "P2", "A", "RMBS_EUROPE", "TRANCHED", 0.2, None, 2_000_000, 1, None],
    ["S3", "NCTP", "P2", "A", "RMBS_EUROPE", "TRANCHED", 0.5, None, -500_000, 0.1, "N"],  # mixed weights
    ["S4", "NCTP", "P3", "B", "RMBS_EUROPE", "TRANCHED", 0.2, None, -1_000_000, 1, None],
    ["S5", "NCTP", "P4", "A", "CLO_ASIA", "TRANCHED", 1, None, 300_000, 1, None],   # split across buckets
    ["S6", "NCTP", "P4", "A", "CLO_EUROPE", "TRANCHED", 1, None, 300_000, 1, None],
    ["S7", "CTP", "IDX_A", "3-6%", "IDX_A", "TRANCHED", 0.6, None, 3_000_000, 5, "Y"],  # no cap in the ACTP
    ["S8", "CTP", "IDX_A", None, "IDX_A", "NON_TRANCHED", None, "CQS3", -4_000_000, 5, None],
    ["S9", "CTP", "IDX_B", "7-15%", "IDX_B", "TRANCHED", 0.3, None, -2_000_000, 5, None],
    ["S10", "CTP", "IDX_B", None, "IDX_B", "NON_TRANCHED", None, "CQS2", 300_000, 5, None],
    ["S11", "OTHER", "P", "A", "CORPORATE", None, 0.2, None, 1, 1, None],
    ["S12", "NCTP", None, "A", "CORPORATE", None, 0.2, None, 1, 1, None],
    ["S13", "NCTP", "P", "A", "CORPORATE", "BESPOKE", 0.2, None, 1, 1, None],
    ["S14", "NCTP", "P", "A", "CORPORATE", "NON_TRANCHED", None, "CQS1", 1, 1, None],
    ["S15", "NCTP", "P", None, "CORPORATE", None, 0.2, None, 1, 1, None],
    ["S16", "NCTP", "P", "A", "RMBS_MARS", None, 0.2, None, 1, 1, None],
    ["S17", "CTP", "P", "A", None, None, 0.2, None, 1, 1, None],
    ["S18", "NCTP", "P", "A", "CORPORATE", None, 0.2, None, "abc", 1, None],
    ["S19", "NCTP", "P", "A", "CORPORATE", None, 0.2, None, 1, "abc", None],
    ["S20", "NCTP", "P", "A", "CORPORATE", None, 0.2, None, 1, 1, "MAYBE"],
    ["S21", "NCTP", "P", "A", "CORPORATE", None, -0.2, None, 1, 1, None],
    ["S22", "CTP", "P", None, "P", "NON_TRANCHED", None, "AA", 1, 1, None],
    # A "|" in a pool or a tranche does not join two different tranches
    ["S23", "NCTP", "Q|A", "B", "CORPORATE", None, 0.2, None, 1_000_000, 1, None],
    ["S24", "NCTP", "Q", "A|B", "CORPORATE", None, 0.2, None, -1_000_000, 1, None],
    # The residual buckets of Article 325aa(5): a long one counts, a short one is floored at zero
    ["S25", "NCTP", "P5", "A", "OTHER_RETAIL_REST_OF_WORLD", None, 0.5, None, 400_000, 1, None],
    ["S26", "NCTP", "P6", "A", "OTHER_WHOLESALE_ASIA", None, 1, None, -200_000, 1, None],
]


def test_drc_securitizations_reconcile_and_log_every_rejected_row(lo_default_path, tmp_path):
    # CRR Articles 325z-325ad (#540): netting per tranche, the cash cap outside the ACTP, the
    # buckets outside the ACTP, the residual ones included, and one ratio over the ACTP, with every
    # rejected row logged
    result = run_rows(lo_default_path, tmp_path, "drc-sec", {},
                      lambda wb: put_rows(wb, "In_DRC_SEC", SEC_ROWS))
    assert reconcile(result) == []
    codes = {(r[4], r[5]) for r in log_rows(result, "ERROR")}
    assert codes == {
        ("S11", "DRC-SEC-PORTFOLIO-UNKNOWN"), ("S12", "DRC-SEC-POOL-REQUIRED"), ("S13", "DRC-SEC-PRODUCT-UNKNOWN"),
        ("S14", "DRC-SEC-PRODUCT-UNKNOWN"), ("S15", "DRC-SEC-TRANCHE-REQUIRED"), ("S16", "DRC-SEC-BUCKET-INVALID"),
        ("S17", "DRC-SEC-BUCKET-INVALID"), ("S18", "DRC-SEC-AMOUNT-NOT-NUMERIC"),
        ("S19", "DRC-SEC-MATURITY-NOT-NUMERIC"), ("S20", "DRC-SEC-CASH-INVALID"), ("S21", "DRC-SEC-RW-INVALID"),
        ("S22", "DRC-SEC-QUALITY-UNKNOWN"), ("NCTP|P4|A|TRANCHED", "DRC-SEC-GROUP-SPLIT"),
    }
    warnings = [(r[4], r[5]) for r in log_rows(result, "WARN")]
    assert warnings == [("NCTP|P2|A|TRANCHED", "DRC-SEC-GROUP-WEIGHTS")]
    groups = {(r[1], r[2]): r for r in sheet_rows(result, "Out_DRC_SEC")}
    assert groups[("P1", "A")][8:10] == (pytest.approx(1_000_000), "Y")
    assert groups[("P2", "A")][5] == pytest.approx(0.04)
    assert groups[("IDX_A", "3-6%")][9] == "N"
    assert groups[("Q|A", "B")][6:8] == (pytest.approx(1_000_000), 0)
    assert groups[("Q", "A|B")][6:8] == (0, pytest.approx(1_000_000))
    buckets = {(r[11], r[12]): r[13:19] for r in result["Out_DRC_SEC"].iter_rows(
        min_row=FIRST_DATA_ROW, min_col=FIRST_COL, max_col=FIRST_COL + 18, values_only=True) if r[11] not in (None, "")}
    assert buckets[("NCTP", "OTHER_RETAIL_REST_OF_WORLD")][0] == pytest.approx(400_000)
    assert buckets[("NCTP", "OTHER_RETAIL_REST_OF_WORLD")][5] == pytest.approx(0.08 * 0.5 * 400_000)
    assert buckets[("NCTP", "OTHER_WHOLESALE_ASIA")][1] == pytest.approx(200_000)
    assert buckets[("NCTP", "OTHER_WHOLESALE_ASIA")][5] == 0
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["DRC"] == pytest.approx(summary["DRC_NONSEC"] + summary["DRC_SEC_NCTP"] + summary["DRC_SEC_CTP"])
    # #640: twelve rows rejected one by one and the two positions of the split group S5 and S6
    assert (summary["RESULT_STATUS"], summary["REJECTED_ROWS"]) == ("INCOMPLETE", 14)


def test_drc_cash_equity_takes_any_maturity_with_the_parameter(lo_default_path, tmp_path):
    # Delegated Regulation (EU) 2026/1221, Article 495q(a): with EQUITY_ANY_MATURITY the six-month
    # cash equity is accepted and scaled by its maturity
    def edit(wb):
        put_rows(wb, "In_DRC", DRC_ROWS)
        set_table_value(wb, "P_DRC", "DRC_PARAMS", "EQUITY_ANY_MATURITY", 2, True)

    result = run_rows(lo_default_path, tmp_path, "drc-equity", {}, edit)
    assert reconcile(result) == []
    assert [r[1] for r in log_rows(result, "ERROR")] == ["In_DRC row 11"]
    drc = {r[0]: r for r in sheet_rows(result, "Out_DRC")}
    assert drc["CORP_A"][3:5] == pytest.approx((0.30, 500_000))


def test_drc_rows_end_at_the_first_blank_row_and_name_their_id(lo_default_path, tmp_path):
    # The input layer reads the rows up to the first one whose first two cells are blank (#475):
    # a row without an ID counts, a row below the blank one does not, a finding names the sheet
    # row and the ID of its row, and the output layer writes the two tables of Out_DRC
    rows = [["J1", "CORP_A", "CORP", "CQS3", "SENIOR", 1_000_000, 1_000_000, 1, None],
            [None, "CORP_B", "CORP", "CQS3", "SENIOR", -1_000_000, -1_000_000, 1, None],
            [" 007 ", "CORP_C", "NO_SUCH", "CQS3", "SENIOR", 1, 1, 1, None],
            ["J4", "CORP_D", "CORP", "CQS3", "SENIOR", "abc", 1, 1, None],
            [None] * 9,
            ["J6", "CORP_E", "CORP", "CQS6", "SENIOR", 9_000_000, 9_000_000, 1, None]]
    result = run_rows(lo_default_path, tmp_path, "drc-rows", {}, lambda wb: put_rows(wb, "In_DRC", rows))
    assert reconcile(result) == []
    found = [(r[1], r[3], r[4], r[5], r[6]) for r in log_rows(result, "ERROR")]
    assert found == [("In_DRC row 8", 8, "007", "DRC-BUCKET-INVALID", "Bucket"),
                     ("In_DRC row 9", 9, "J4", "DRC-AMOUNT-NOT-NUMERIC", "Notional")]
    table = sheet_rows(result, "Out_DRC")
    assert [r[:3] for r in table] == [("CORP_A", "CORP", "CQS3"), ("CORP_B", "CORP", "CQS3")]
    assert [r[3:6] for r in table] == [pytest.approx((0.06, 750_000, 0)), pytest.approx((0.06, 0, 750_000))]
    buckets = {r[7]: r[8:14] for r in result["Out_DRC"].iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL,
                                                                  values_only=True) if r[7] is not None}
    assert buckets["CORP"] == pytest.approx((750_000, 750_000, 0.5, 45_000, 45_000, 22_500))
    assert all(values == pytest.approx((0, 0, 0, 0, 0, 0)) for name, values in buckets.items() if name != "CORP")
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["DRC_NONSEC"] == pytest.approx(22_500)


def test_drc_without_valid_rows_writes_the_headers_and_the_buckets(lo_default_path, tmp_path):
    # No valid position: Out_DRC keeps its two headers and one row per bucket at zero, as before #475
    rows = [["J1", None, "CORP", "CQS3", "SENIOR", 1, 1, 1, None]]
    result = run_rows(lo_default_path, tmp_path, "drc-none", {}, lambda wb: put_rows(wb, "In_DRC", rows))
    assert [(r[1], r[4], r[5]) for r in log_rows(result, "ERROR")] == [("In_DRC row 6", "J1", "DRC-OBLIGOR-REQUIRED")]
    sheet = result["Out_DRC"]
    header = [c.value for c in sheet[FIRST_DATA_ROW - 1][FIRST_COL - 1:FIRST_COL + 13]]
    assert header == ["Obligor", "Bucket", "Credit quality", "RW", "Net long", "Net short", None,
                      "Bucket", "Net long", "Net short", "HBR", "Weighted long", "Weighted short", "DRC"]
    assert sheet_rows(result, "Out_DRC") == []
    buckets = [r[7:14] for r in sheet.iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL, values_only=True)
               if r[7] is not None]
    assert [b[0] for b in buckets] == ["CORP", "SOV", "LGM"]
    assert all(b[1:] == pytest.approx((0, 0, 0, 0, 0, 0)) for b in buckets)
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["DRC_NONSEC"] == 0


def test_sensitivity_rows_end_at_the_first_blank_row_and_name_their_id(lo_default_path, tmp_path):
    # The input layer reads the rows of the three sensitivity sheets up to the first one whose first
    # two cells are blank (#475): a row without an ID counts, a row below the blank one does not, and
    # a finding names the sheet row and the ID of its row. In the flag column of In_Curvature a
    # number that shows TRUE or FALSE is that flag, and a plain number is rejected (#144)
    rows = {
        "In_Delta": [["S1", "EQ", 8, "A", "SPOT", None, 1000],
                     [None, "EQ", 8, "B", "SPOT", None, -500],
                     [" 007 ", "EQ", 99, "A", "SPOT", None, 1000],
                     [12345, "EQ", 8, "A", "SPOT", None, "abc"],
                     [None] * 7,
                     ["S6", "EQ", 8, "C", "SPOT", None, 9_000_000]],
        "In_Vega": [["V1", "EQ", 8, "A", None, 1, None, 1000],
                    [None, "EQ", 8, "A", "REPO", 1, None, 1000],
                    [None] * 8,
                    ["V4", "EQ", 8, "B", None, 1, None, 9_000_000]],
        "In_Curvature": [["C1", "FX", "USD", "USD", None, 1000, 1000, " true "],
                         ["C2", "FX", "JPY", "JPY", None, 9000, 6000, 2],
                         ["C3", "FX", "GBP", "GBP", None, 3000, 2000, 0],
                         ["C4", "FX", "GBP", "GBP", None, 1000, 1000, 1],
                         ["C5", "FX", "GBP", "GBP", None, 1000, 1000, 5],
                         [None] * 8,
                         ["C7", "FX", "USD", "USD", None, 9_000_000, 9_000_000, None]],
    }

    def edit(wb):
        for row in wb["Control"].iter_rows(min_row=1, min_col=FIRST_COL):
            if row[0].value == "FX_CURVATURE_DIVISOR":
                row[1].value = True
        flags = wb["In_Curvature"]
        flags.cell(FIRST_DATA_ROW + 1, FIRST_COL + 7).number_format = cases.BOOLEAN_FORMAT
        flags.cell(FIRST_DATA_ROW + 2, FIRST_COL + 7).number_format = cases.BOOLEAN_FORMAT
        flags.cell(FIRST_DATA_ROW + 4, FIRST_COL + 7).number_format = "0.00"

    result = run_rows(lo_default_path, tmp_path, "sbm-rows", rows, edit)
    assert reconcile(result) == []
    found = [(r[1], r[3], r[4], r[5], r[6]) for r in log_rows(result, "ERROR")]
    assert found == [("In_Delta row 8", 8, "007", "SBM-BUCKET-INVALID", "Bucket"),
                     ("In_Delta row 9", 9, "12345", "SBM-DELTA-NOT-NUMERIC", "Sensitivity"),
                     ("In_Vega row 7", 7, None, "SBM-EQ-SUBTYPE", "Sub-type"),
                     ("In_Curvature row 9", 9, "C4", "SBM-REF-REPORTING-CCY", "References reporting ccy"),
                     ("In_Curvature row 10", 10, "C5", "SBM-REF-REPORTING-CCY", "References reporting ccy")]
    # The two delta rows of bucket 8 are both in: the one without an ID counts, the one below the blank row does not
    delta = bucket_rows(result, "EQ", "DELTA")
    assert set(delta) == {"8"}
    # USD and JPY reference the reporting currency and keep their CVR; GBP shows FALSE and is divided by 1.5
    curvature = {str(r[3]) for r in sheet_rows(result, "Out_Buckets") if r[:3] == ("FX", "CURVATURE", "MEDIUM")}
    assert curvature == {"USD", "JPY", "GBP"}


RRAO_ROWS: list[list[Any]] = [
    ["R1", "EXOTIC", 5_000_000], ["R2", "REALIZED_VOL", 1_000_000], ["R3", "BERMUDAN", 2_000_000],
    ["R4", "CMS_SPREAD", 3_000_000], ["R5", "EXOTIC_HEDGE", 4_000_000], ["R6", "OTHER_HEDGE", 6_000_000],
]


def test_rrao_multipliers_reconcile(lo_default_path, tmp_path):
    # Delegated Regulation (EU) 2026/1221, Article 495p, and CRR Article 325u(4a): a multiplier of
    # 0, with the requirement before the multipliers on its own row
    result = run_rows(lo_default_path, tmp_path, "rrao", {}, lambda wb: put_rows(wb, "In_RRAO", RRAO_ROWS))
    assert reconcile(result) == [] and log_rows(result, "ERROR") == []
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["RRAO"] == pytest.approx(50_000)
    assert summary["RRAO_BEFORE_MULTIPLIER"] == pytest.approx(111_000)
    assert summary["TOTAL"] == pytest.approx(summary["SBM_AFTER_MULTIPLIER"] + summary["DRC"] + 50_000)
    labels = {row[0]: row[2] for row in sheet_rows(result, "Results") if isinstance(row[0], str)}
    assert labels["Residual risk add-on before multipliers"] == pytest.approx(111_000)
    assert labels["Residual risk add-on"] == pytest.approx(50_000)


def test_rrao_multipliers_carry_other_values(lo_default_path, tmp_path):
    # The multiplier is a parameter: 1 after the transitional period, or any other value
    def edit(wb):
        put_rows(wb, "In_RRAO", RRAO_ROWS)
        set_table_value(wb, "P_RRAO", "RRAO_RW", "BERMUDAN", 3, 1)
        set_table_value(wb, "P_RRAO", "RRAO_RW", "EXOTIC", 3, 0.5)

    result = run_rows(lo_default_path, tmp_path, "rrao-other", {}, edit)
    assert reconcile(result) == []
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["RRAO"] == pytest.approx(25_000 + 2_000)
    assert summary["RRAO_BEFORE_MULTIPLIER"] == pytest.approx(111_000)


def test_rrao_rows_end_at_the_first_blank_row_and_name_their_id(lo_default_path, tmp_path):
    # The input layer reads the rows up to the first one whose first two cells are blank (#475):
    # a row without an ID counts, a row below the blank one does not, and a finding names the
    # sheet row and the ID of its row, kept as text
    rows = [["R1", "EXOTIC", 1_000_000], [None, "EXOTIC", 2_000_000], [" 007 ", "NO_SUCH", 1],
            ["R4", "EXOTIC", "abc"], [None, None, 9_000_000], ["R6", "EXOTIC", 4_000_000]]
    result = run_rows(lo_default_path, tmp_path, "rrao-rows", {}, lambda wb: put_rows(wb, "In_RRAO", rows))
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["RRAO_BEFORE_MULTIPLIER"] == pytest.approx(30_000)
    found = [(r[1], r[3], r[4], r[5], r[6]) for r in log_rows(result, "ERROR")]
    assert found == [("In_RRAO row 8", 8, "007", "RRAO-CATEGORY-UNKNOWN", "Category"),
                     ("In_RRAO row 9", 9, "R4", "RRAO-NOTIONAL-NOT-NUMERIC", "Gross notional")]


def test_aggregation_multipliers_on_the_sample(lo_default_run):
    # Delegated Regulation (EU) 2026/1221, Article 495s(1): 0.9 on the largest scenario total, which
    # stays on its own row; Article 495v: the multiplier of the total is 1 unless the institution sets it
    summary = {r[0]: r[1] for r in sheet_rows(lo_default_run, "Out_Summary")}
    assert list(summary) == ["SBM_LOW", "SBM_MEDIUM", "SBM_HIGH", "SBM_SCENARIO", "SBM", "SBM_AFTER_MULTIPLIER",
                             "DRC_NONSEC", "DRC_SEC_NCTP", "DRC_SEC_CTP", "DRC", "RRAO_BEFORE_MULTIPLIER", "RRAO",
                             "TOTAL_BEFORE_MULTIPLIER", "TOTAL", "ERRORS", "WARNINGS", "PARAMETERS", "LAST_RUN",
                             "RESULT_STATUS", "REJECTED_ROWS", "COM_SPOT_TENOR", "OFFSHORE_CCY_MAP"]
    # No row of the sample is rejected, so the results are complete and Results shows no warning (#640)
    assert (summary["RESULT_STATUS"], summary["REJECTED_ROWS"]) == ("COMPLETE", 0)
    # The delivered treatments of #669 keep the results of the earlier releases
    assert (summary["COM_SPOT_TENOR"], summary["OFFSHORE_CCY_MAP"]) == ("CRR", "TRUE")
    assert lo_default_run["Results"]["C4"].value in (None, "")
    # The time of the run is text, so that no host turns it into a date (#611)
    assert re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}", summary["LAST_RUN"])
    # The template carries the delivered parameters (#534)
    assert summary["PARAMETERS"] == "AS DELIVERED"
    # CRR Articles 325v(2) and 325ab(1): the three DRC parts, added with no diversification
    assert summary["DRC"] == pytest.approx(summary["DRC_NONSEC"] + summary["DRC_SEC_NCTP"] + summary["DRC_SEC_CTP"])
    assert summary["SBM"] == pytest.approx(max(summary[f"SBM_{name}"] for name in ("LOW", "MEDIUM", "HIGH")))
    assert summary["SBM_AFTER_MULTIPLIER"] == pytest.approx(0.9 * summary["SBM"])
    total = summary["SBM_AFTER_MULTIPLIER"] + summary["DRC"] + summary["RRAO"]
    assert summary["TOTAL_BEFORE_MULTIPLIER"] == pytest.approx(total)
    assert summary["TOTAL"] == pytest.approx(total)
    labels = {row[0]: row[2] for row in sheet_rows(lo_default_run, "Results") if isinstance(row[0], str)}
    assert labels["SBM capital (max over scenarios)"] == pytest.approx(summary["SBM"])
    assert labels["SBM capital after the multiplier"] == pytest.approx(summary["SBM_AFTER_MULTIPLIER"])
    assert labels["Total before the multiplier"] == pytest.approx(total)
    assert labels["Total capital requirement"] == pytest.approx(summary["TOTAL"])


def modify_parameters(wb):
    """One setting, one risk weight and one row of a bucket table away from the delivered values, and
    another reporting currency, which is a choice of the run and not a parameter."""
    set_table_value(wb, "Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, 1.5)
    set_table_value(wb, "Control", "SETTINGS", "REPORTING_CCY", 2, "USD")
    set_table_value(wb, "P_GIRR", "GIRR_RW", "0.25", 2, 0.02)
    set_table_value(wb, "P_CSR", "CSR_BUCKETS", "1", 6, 0.01)


def parameter_warnings(wb):
    return [(r[1], r[2], r[4], r[5], r[6]) for r in log_rows(wb, "WARN") if str(r[5]).startswith("PARAM-")]


def test_parameters_that_differ_from_the_delivered_values_warn(lo_default_path, tmp_path):
    # #534: one warning for each key or row that differs, with both values, and the run goes on;
    # Out_Summary says the parameters are modified, and the reference reports the same
    result = run_rows(lo_default_path, tmp_path, "modified", {}, modify_parameters)
    status, expected = ref.parameter_findings(result)
    assert expected == [
        ("Control", "[SETTINGS] row MARKET_RISK_MULTIPLIER: Value is 1.5 (delivered 1)", "MARKET_RISK_MULTIPLIER",
         "PARAM-MODIFIED", "Value"),
        ("P_GIRR", "[GIRR_RW] row 0.25: RW is 0.02 (delivered 0.017)", "0.25", "PARAM-MODIFIED", "RW"),
        ("P_CSR", "[CSR_BUCKETS] row 1: RW is 0.01 (delivered 0.005)", "1", "PARAM-MODIFIED", "RW"),
    ]
    assert parameter_warnings(result) == expected
    assert log_rows(result, "ERROR") == [] and len(log_rows(result, "WARN")) == 3
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["PARAMETERS"] == status == "MODIFIED" and summary["WARNINGS"] == 3
    assert reconcile(result) == []
    # Validate inputs reports them too
    wb = openpyxl.load_workbook(lo_default_path)
    modify_parameters(wb)
    source = tmp_path / "modified-validate-in.xlsx"
    wb.save(source)
    out = tmp_path / "modified-validate-out.xlsx"
    assert lo_runner.run(out, ["M_Main.ValidateInputs_Silent"], input_book=source) == []
    assert parameter_warnings(openpyxl.load_workbook(out, data_only=True)) == expected


def settings(wb):
    """The [SETTINGS] table of Control, which ends where the identity table of the cover begins (#611)."""
    rows = sheet_rows(wb, "Control")
    rows = rows[:[str(r[0]).startswith("[IDENTITY]") for r in rows].index(True)]
    return {r[0]: r[1] for r in rows if r[0] not in ("Code",) and not str(r[0]).startswith("[")}


def modify_every_setting(wb):
    """The parameters of modify_parameters, every flag the other way and a setting row deleted."""
    modify_parameters(wb)
    for key in ("GIRR_SPECIFIED_CCY_DISCRETION", "FX_SPECIFIED_PAIR_DISCRETION", "FX_CURVATURE_DIVISOR"):
        set_table_value(wb, "Control", "SETTINGS", key, 2, key != "FX_CURVATURE_DIVISOR")
    set_table_value(wb, "Control", "SETTINGS", "FX_CURVATURE_DIVISOR_ALL", 1, None)
    # The two treatments of #669 the other way too
    set_table_value(wb, "Control", "SETTINGS", "COM_SPOT_TENOR", 2, "MAR")
    set_table_value(wb, "Control", "SETTINGS", "OFFSHORE_CCY_MAP", 2, False)


def test_the_restore_writes_the_delivered_settings_and_keeps_the_reporting_currency(lo_default_path, tmp_path):
    # #598: the restore rewrites the P_ sheets and the settings of Control, a deleted setting row
    # included, keeps the reporting currency of the run, and the run then reports AS DELIVERED
    restore = "M_Setup.RestoreParameters"
    result = run_rows(lo_default_path, tmp_path, "restored", {}, modify_every_setting,
                      macros=(restore, "M_Main.RunFRTB_Silent"), expected={restore: ""})
    assert settings(result) == {"REPORTING_CCY": "USD", "GIRR_SPECIFIED_CCY_DISCRETION": True,
                                "FX_SPECIFIED_PAIR_DISCRETION": True, "FX_CURVATURE_DIVISOR": False,
                                "FX_CURVATURE_DIVISOR_ALL": False, "MARKET_RISK_MULTIPLIER": 1,
                                "COM_SPOT_TENOR": "CRR", "OFFSHORE_CCY_MAP": True}
    assert ref.parameter_findings(result) == ("AS DELIVERED", [])
    assert parameter_warnings(result) == [] and log_rows(result, "ERROR") == []
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["PARAMETERS"] == "AS DELIVERED"
    assert reconcile(result) == []


def test_the_restore_says_when_the_reporting_currency_is_not_delivered(lo_default_path, tmp_path):
    # #598: a reporting currency that the delivered currency table does not list goes back to EUR,
    # and the restore returns the note that says so
    restore = "M_Setup.RestoreParameters"
    note = ("The reporting currency XTS is not in the delivered currency table of P_General, "
            "so REPORTING_CCY is EUR again.")
    result = run_rows(lo_default_path, tmp_path, "restored-xts", {},
                      lambda wb: set_table_value(wb, "Control", "SETTINGS", "REPORTING_CCY", 2, "XTS"),
                      macros=(restore, "M_Main.RunFRTB_Silent"), expected={restore: note})
    assert settings(result)["REPORTING_CCY"] == "EUR"
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["PARAMETERS"] == "AS DELIVERED" and log_rows(result, "ERROR") == []


def swap_matrix_rows(wb, sheet, tag, first, second):
    """Swap two whole rows of a matrix, first column included."""
    ws = wb[sheet]
    tag_row = next(c.row for c in ws["C"] if isinstance(c.value, str) and c.value.startswith(f"[{tag}]"))
    width = len(ref._tables(ws)[tag][0])
    a, b = tag_row + 1 + first, tag_row + 1 + second
    for column in range(FIRST_COL, FIRST_COL + width):
        ws.cell(a, column).value, ws.cell(b, column).value = ws.cell(b, column).value, ws.cell(a, column).value


def test_a_matrix_row_at_another_position_differs_from_the_delivered_matrix(lo_default_path, tmp_path):
    # #534: the columns of CSR_GAMMA_RATING follow the order of its rows, so two whole rows swapped
    # change the correlations even though each row keeps its values: both rows warn, with positions
    result = run_rows(lo_default_path, tmp_path, "swapped", {},
                      lambda wb: swap_matrix_rows(wb, "P_CSR", "CSR_GAMMA_RATING", 1, 2))
    status, expected = ref.parameter_findings(result)
    assert status == "MODIFIED" and len(expected) == 2
    assert all("position is" in message and code == "PARAM-MODIFIED" for _, message, _, code, _ in expected), expected
    assert parameter_warnings(result) == expected
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["PARAMETERS"] == "MODIFIED"


def test_a_workbook_without_its_delivered_parameters_is_not_compared(lo_default_path, tmp_path):
    # #534: a workbook that lost the hidden sheet runs, with one warning, and Out_Summary says NOT COMPARED
    result = run_rows(lo_default_path, tmp_path, "no-delivered", {}, lambda wb: wb.remove(wb["Delivered"]))
    status, expected = ref.parameter_findings(result)
    assert expected == [("Delivered", "The workbook keeps no delivered parameters (sheet Delivered); the parameters "
                         "were not compared", "", "PARAM-DELIVERED-MISSING", "Delivered")]
    assert [(s, m, r or "", c, f) for s, m, r, c, f in parameter_warnings(result)] == expected
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["PARAMETERS"] == status == "NOT COMPARED"
    assert reconcile(result) == []


def test_the_reference_reports_rows_added_missing_and_matrix_cells():
    # The comparison of #534 on the cases the engine tests leave out: a row that is not delivered, a
    # delivered row that is missing, a matrix cell, a flag written as text and a number written as text
    wb = openpyxl.load_workbook(lo_runner.TEMPLATE)
    assert ref.parameter_findings(wb) == ("AS DELIVERED", [])
    # The same values written another way are the delivered values
    set_table_value(wb, "Control", "SETTINGS", "FX_SPECIFIED_PAIR_DISCRETION", 2, "yes")
    set_table_value(wb, "Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, " 1.0 ")
    set_table_value(wb, "P_CSR", "CSR_BUCKETS", "1", 5, " name ")
    assert ref.parameter_findings(wb) == ("AS DELIVERED", [])
    header, rows = ref._tables(wb["P_EQ"])["EQ_GAMMA"]
    set_table_value(wb, "P_EQ", "EQ_GAMMA", rows[0][0], 3, 0.5)
    bucket = ref._tables(wb["P_DRC"])["DRC_BUCKETS"][1][0][0]
    set_table_value(wb, "P_DRC", "DRC_BUCKETS", bucket, 1, "OTHER_BUCKET")
    status, found = ref.parameter_findings(wb)
    assert status == "MODIFIED"
    assert [f[1] for f in found] == [
        f"[EQ_GAMMA] row {rows[0][0]}: column {header[2]} is 0.5 (delivered {ref._value_shown(rows[0][2])})",
        "[DRC_BUCKETS] row OTHER_BUCKET is not in the delivered table",
        f"[DRC_BUCKETS] row {bucket} of the delivered table is missing",
    ]
    assert [f[3] for f in found] == ["PARAM-MODIFIED", "PARAM-ADDED", "PARAM-REMOVED"]
    # Two rows of a matrix swapped whole: each keeps its values and moves
    wb = openpyxl.load_workbook(lo_runner.TEMPLATE)
    names = [row[0] for row in ref._tables(wb["P_CSR"])["CSR_GAMMA_RATING"][1]]
    swap_matrix_rows(wb, "P_CSR", "CSR_GAMMA_RATING", 1, 2)
    caption = ref._tables(wb["Delivered"])["CSR_GAMMA_RATING"][0][0]
    status, found = ref.parameter_findings(wb)
    assert status == "MODIFIED"
    assert [(f[1].split(":")[0], f[1].split(": ")[1].split(";")[0], f[4]) for f in found] == [
        (f"[CSR_GAMMA_RATING] row {names[1]}", "position is 1 (delivered 2)", caption),
        (f"[CSR_GAMMA_RATING] row {names[0]}", "position is 2 (delivered 1)", caption),
    ]
    # A table without its delivered copy is named, and not compared
    wb = openpyxl.load_workbook(lo_runner.TEMPLATE)
    tag = next(c for c in wb["Delivered"]["C"] if c.value == "[RRAO_RW]")
    tag.value = None
    assert ref.parameter_findings(wb) == ("NOT COMPARED", [
        ("P_RRAO", "[RRAO_RW] has no delivered copy on Delivered; not compared", "RRAO_RW", "PARAM-TABLE-NOT-DELIVERED",
         "Delivered")])



def test_aggregation_multipliers_carry_other_values(lo_default_path, tmp_path):
    # Both multipliers are parameters: 1 for the SBM after the transitional period, and the
    # multiplier that the institution calibrates for the total
    def edit(wb):
        set_table_value(wb, "P_General", "AGGREGATION", "SBM_MULTIPLIER", 2, 1)
        set_table_value(wb, "Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, 0.8)

    result = run_rows(lo_default_path, tmp_path, "aggregation-other", GIRR_FX_ROWS, edit)
    assert reconcile(result) == []
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["SBM"] > 0 and summary["SBM_AFTER_MULTIPLIER"] == pytest.approx(summary["SBM"])
    total = summary["SBM"] + summary["DRC"] + summary["RRAO"]
    assert summary["TOTAL_BEFORE_MULTIPLIER"] == pytest.approx(total)
    assert summary["TOTAL"] == pytest.approx(0.8 * total)


def test_fx_curvature_divisor_all(lo_default_path, tmp_path):
    # The approved alternative of CRR Article 325q(6) divides every FX row, flagged or not (#144)
    wb = openpyxl.load_workbook(lo_default_path)
    for row in wb["Control"].iter_rows(min_row=1, min_col=FIRST_COL):
        if row[0].value == "FX_CURVATURE_DIVISOR_ALL":
            row[1].value = True
    source = tmp_path / "fx-all-in.xlsx"
    wb.save(source)
    out = tmp_path / "fx-all-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []
    fx = fx_curvature_buckets(result)
    assert fx["GBP"][0] == pytest.approx(15_000 / 1.5) and fx["USD"][1] == pytest.approx(-35_000 / 1.5)



GIRR_VEGA_ROWS: list[list[Any]] = [
    # MAR21.8 FAQ4: inflation and cross-currency basis vega along the option maturity only (#209)
    ["V1", "GIRR", "EUR", "HICP", "INFLATION", 1, None, 300_000],
    ["V2", "GIRR", "EUR", "FR_CPI", "INFLATION", 5, None, -100_000],
    ["V3", "GIRR", "EUR", "USD", "XCCY", 1, None, 200_000],        # the basis of EUR over USD
    ["V4", "GIRR", "USD", "CPI", "INFLATION", 3, None, 150_000],
    ["V5", "GIRR", "EUR", "HICP", "INFLATION", 1, 5, 1_000],       # an underlying maturity: rejected
    ["V6", "GIRR", "EUR", "", "BASIS", 1, 5, 1_000],              # unknown sub-type: rejected
    ["V7", "GIRR", "EUR", "EURUSD", "XCCY", 1, None, 1_000],       # not an admitted basis: rejected
]


def test_girr_vega_inflation_and_xccy_reconcile(lo_default_run, lo_default_path, tmp_path):
    wb = openpyxl.load_workbook(lo_default_path)
    ws = wb["In_Vega"]
    r = FIRST_DATA_ROW
    while ws.cell(r, FIRST_COL).value not in (None, ""):
        r += 1
    for values in GIRR_VEGA_ROWS:
        for c, v in enumerate(values, start=FIRST_COL):
            ws.cell(r, c).value = v
        r += 1
    source = tmp_path / "girr-vega-in.xlsx"
    wb.save(source)
    out = tmp_path / "girr-vega-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []
    errors = sorted(r[2] for r in log_rows(result, "ERROR"))
    assert errors == ["GIRR INFLATION vega takes no underlying maturity; row skipped",
                      "GIRR cross-currency basis takes the currency its basis is over as qualifier (EUR, USD); "
                      "row skipped",
                      "GIRR sub-type must be YIELD, INFLATION or XCCY; row skipped"], errors
    # the valid rows are read as new risk factors: GIRR vega changes in every scenario
    def girr_vega(book):
        return {r[2]: r[3] for r in sheet_rows(book, "Out_RiskClass") if r[:2] == ("GIRR", "VEGA")}
    before, after = girr_vega(lo_default_run), girr_vega(result)
    assert set(after) == {"LOW", "MEDIUM", "HIGH"}
    assert all(after[s] != pytest.approx(before[s]) for s in after)

def test_undefined_vega_and_curvature_sub_types_are_rejected(lo_default_run, lo_default_path, tmp_path):
    wb = openpyxl.load_workbook(lo_default_path)
    for sheet, rows in cases.UNDEFINED_SUB_TYPE_ROWS.items():
        ws = wb[sheet]
        r = FIRST_DATA_ROW
        while ws.cell(r, FIRST_COL).value not in (None, ""):
            r += 1
        for values in rows:
            for c, v in enumerate(values, start=FIRST_COL):
                ws.cell(r, c).value = v
            r += 1
    source = tmp_path / "sub-types-in.xlsx"
    wb.save(source)
    out = tmp_path / "sub-types-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    assert reconcile(result) == []
    errors = sorted(r[2] for r in log_rows(result, "ERROR"))
    assert errors == cases.UNDEFINED_SUB_TYPE_ERRORS, errors
    # every row is skipped: the results are those of the sample, with nine errors
    def summary(book):
        return {r[0]: r[1] for r in sheet_rows(book, "Out_Summary")}
    after, before = summary(result), summary(lo_default_run)
    assert after.pop("ERRORS") == 9 and before.pop("ERRORS") == 0
    # The nine rows are left out, so the results are incomplete (#640)
    assert (after.pop("RESULT_STATUS"), after.pop("REJECTED_ROWS")) == ("INCOMPLETE", 9)
    assert (before.pop("RESULT_STATUS"), before.pop("REJECTED_ROWS")) == ("COMPLETE", 0)
    # The time of each run is its own (#611)
    assert after.pop("LAST_RUN") >= before.pop("LAST_RUN")
    # The first run computed sqrt(2) and this one reads it from the saved book, which holds 15
    # digits: with the divisor on by default, the totals can differ in the last digit
    assert after.keys() == before.keys()
    for item, value in before.items():
        assert after[item] == (value if isinstance(value, str) else pytest.approx(value, rel=1e-12)), item


# --------------------------------------------------------------------------
# Empty inputs
# --------------------------------------------------------------------------
OUTSIDE_SAMPLE_ROWS: dict[str, list[list[Any]]] = {
    "In_Delta": [["T1", "EQ", 11, "OTHER_A", "SPOT", None, 100_000], ["T2", "EQ", 11, "OTHER_B", "SPOT", None, -60_000],
                 ["T3", "EQ", 12, "SX5E", "REPO", None, 1_000_000], ["T4", "EQ", 12, "SPX", "REPO", None, -500_000]],
    "In_Vega": [["T5", "EQ", 11, "OTHER_A", None, 1, None, 100_000], ["T6", "EQ", 11, "OTHER_B", None, 1, None, -60_000],
                ["T7", "EQ", 8, "BANK_A", None, 1, None, 100_000]],
    "In_Curvature": [["T8", "EQ", 11, "OTHER_A", None, 10_000, -5_000, None], ["T9", "EQ", 11, "OTHER_B", None, 4_000, 7_000, None],
                     ["T10", "EQ", 8, "BANK_A", None, 30_000, -10_000, None],
                     ["T11", "FX", "USD", "USD", None, -40_000, -35_000, None],
                     ["T12", "FX", "GBP", "GBP", None, -15_000, -12_000, None],
                     ["T13", "CSR_NS", 18, "MISC_CO", None, 5_000, 2_000, None],
                     ["T14", "CSR_NS", 18, "MISC_CO2", None, 3_000, -1_000, None]],
}
OUTSIDE_SAMPLE_DRC: list[list[Any]] = [
    ["T15", "BANK_C", "CORP", "CQS3", "COVERED", 100_000, 100_000, 1, None],
    ["T16", "BANK_D", "CORP", "CQS3", "NON_SENIOR", 100_000, 100_000, None, None],     # blank maturity: one year
    ["T17", "CORP_E", "CORP", "CQS3", "SENIOR", 100_000, 100_000, 1, 0.4],             # LGD of the row
    ["T18", "CORP_F", "CORP", "CQS3", "SENIOR", 100_000, 10_000, 1, None],             # 75,000 - 90,000: floored at 0
    ["T19", "CORP_G", "CORP", "CQS3", "SENIOR", -100_000, -10_000, 1, None],           # -75,000 + 90,000: capped at 0
]
OUTSIDE_SAMPLE_RRAO: list[list[Any]] = [["T20", "EXOTIC", -5_000_000], ["T21", "OTHER", 1_000_000]]


def test_branches_outside_the_sample_reconcile(lo_default_path, tmp_path):
    # The sample has one name in equity bucket 11, no vega or curvature row in an other-sector
    # bucket, no repo rate in an index bucket, no curvature bucket pair with both Sb negative, no
    # LGD of its own and no JTD at the floor: this run covers those branches of the VBA (#473)
    def edit(wb):
        put_rows(wb, "In_DRC", OUTSIDE_SAMPLE_DRC)
        put_rows(wb, "In_RRAO", OUTSIDE_SAMPLE_RRAO)

    result = run_rows(lo_default_path, tmp_path, "outside-sample", OUTSIDE_SAMPLE_ROWS, edit)
    assert reconcile(result) == []
    assert [r[1] for r in log_rows(result, "ERROR")] == ["In_RRAO row 6"]
    # CRR Article 325aq(5): Kb of bucket 11 is the sum of |WS|, for delta and for vega
    assert bucket_rows(result, "EQ", "DELTA")["11"] == pytest.approx((0.70 * 160_000, 0.70 * 40_000))
    assert bucket_rows(result, "EQ", "VEGA")["11"] == pytest.approx((160_000, 40_000))
    assert capital(result, "EQ", "VEGA") == pytest.approx(math.sqrt(77_780**2 + 160_000**2))
    # Decision O4: two repo rates of an index bucket correlate at 80%
    a, b = 1_500.0, -750.0
    assert bucket_rows(result, "EQ", "DELTA")["12"][0] == pytest.approx(math.sqrt(a * a + b * b + 2 * 0.80 * a * b))
    # CRR Article 325g(5) and (6): the sum of max(CVR, 0) in an other-sector bucket; psi = 0 for two negative Sb
    assert capital(result, "EQ", "CURVATURE") == pytest.approx(math.sqrt(30_000**2 + 14_000**2))
    assert capital(result, "CSR_NS", "CURVATURE") == pytest.approx(8_000)
    assert capital(result, "FX", "CURVATURE") == pytest.approx(0, abs=1e-6)
    # CRR Article 325w: LGD by seniority or of the row, and the JTD floored or capped at zero
    drc = {r[0]: r for r in sheet_rows(result, "Out_DRC")}
    longs = [drc[name][4] for name in ("BANK_C", "BANK_D", "CORP_E", "CORP_F")]
    assert longs == pytest.approx([25_000, 100_000, 40_000, 0])
    assert drc["CORP_G"][4:6] == pytest.approx((0, 0))
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["DRC_NONSEC"] == pytest.approx(0.06 * 165_000)
    assert summary["RRAO"] == pytest.approx(1_000)


def test_more_bucket_rows_than_the_first_block_are_all_written(lo_default_path, tmp_path):
    # CORE_SBM keeps the bucket rows of a run in memory and the output layer writes them in one pass
    # (#475). The module makes room for 256 rows at first and doubles the room when it is full: 100
    # FX buckets give 300 delta rows and 300 curvature rows, which cross that limit twice. The
    # buckets are currencies of CURRENCIES other than the reporting currency (#532)
    codes = sorted(reg.CURRENCIES - {"EUR"})[:100]
    rows = {
        "In_Delta": [[f"M{i}", "FX", code, code, None, None, (-1) ** i * 1000 * (i + 1)]
                     for i, code in enumerate(codes)],
        "In_Curvature": [[f"K{i}", "FX", code, code, None, 500 * (i + 1), 200 * (i + 1), None]
                         for i, code in enumerate(codes)],
    }
    result = run_rows(lo_default_path, tmp_path, "sbm-many", rows)
    assert reconcile(result) == []
    assert log_rows(result, "ERROR") == []
    written = sheet_rows(result, "Out_Buckets")
    assert len(written) == 600
    # The rows come in the order of the calculation: component, then scenario, then bucket
    assert [r[:3] for r in written[::100]] == [("FX", component, scenario) for component in ("DELTA", "CURVATURE")
                                              for scenario in ("LOW", "MEDIUM", "HIGH")]
    assert all(isinstance(r[4], (int, float)) and isinstance(r[6], int) for r in written)
    assert {(r[0], r[1], r[2]): r[4] for r in sheet_rows(result, "Out_RiskClass") if r[0] == "FX"} == {
        ("FX", component, scenario): (0 if component == "VEGA" else 100)
        for component in ("DELTA", "VEGA", "CURVATURE") for scenario in ("LOW", "MEDIUM", "HIGH")}


def test_empty_inputs_give_zero_capital(lo_default_path, tmp_path):
    wb = openpyxl.load_workbook(lo_default_path)
    for sheet in ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO"):
        ws = wb[sheet]
        ws.delete_rows(FIRST_DATA_ROW, ws.max_row)
    source = tmp_path / "empty-in.xlsx"
    wb.save(source)
    out = tmp_path / "empty-out.xlsx"
    assert lo_runner.run(out, ["M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["TOTAL"] == 0 and summary["ERRORS"] == 0
    assert all(r[3] == 0 for r in sheet_rows(result, "Out_RiskClass"))
    assert sheet_rows(result, "Out_Buckets") == []
    # All three scenarios are zero: Results notes the tie and reports LOW (#138)
    assert tie_notes(result) == ["Scenario tie (LOW, MEDIUM, HIGH): same SBM total, LOW reported; "
                                 "ties resolve in the order low, medium, high"]


# --------------------------------------------------------------------------
# Clear inputs (#516)
INPUT_SHEETS = ("In_Delta", "In_Vega", "In_Curvature", "In_DRC", "In_DRC_SEC", "In_RRAO")
UNTOUCHED_SHEETS = ("Control", "P_General", "P_GIRR", "P_CSR", "P_CSR_SEC", "P_EQ", "P_COM", "P_FX", "P_DRC", "P_RRAO")


def cell_values(wb, name, min_row=1):
    """The values of a sheet from column C, without the empty cells at the end of a row and the empty rows at the end."""
    rows = []
    for row in wb[name].iter_rows(min_row=min_row, min_col=FIRST_COL, values_only=True):
        values = list(row)
        while values and values[-1] in (None, ""):
            values.pop()
        rows.append(values)
    while rows and not rows[-1]:
        rows.pop()
    return rows


def test_clear_inputs_leaves_no_row_and_a_run_gives_zero(lo_default_path, lo_default_run, tmp_path):
    # A row below the 200 pre-formatted rows, which a pasted portfolio reaches, goes too
    wb = openpyxl.load_workbook(lo_default_path)
    for c, v in enumerate(["X1", "FX", "USD", None, None, None, 1000], start=FIRST_COL):
        wb["In_Delta"].cell(300, c).value = v
    source = tmp_path / "clear-in.xlsx"
    wb.save(source)
    out = tmp_path / "clear-out.xlsx"
    assert lo_runner.run(out, ["M_Main.ClearInputs", "M_Main.RunFRTB_Silent"], input_book=source) == []
    result = openpyxl.load_workbook(out, data_only=True)
    for name in INPUT_SHEETS:
        # The frame and the header row stay, and no cell below them holds a value
        assert cell_values(result, name)[:FIRST_DATA_ROW - 1] == cell_values(lo_default_run, name)[:FIRST_DATA_ROW - 1], name
        assert cell_values(result, name, FIRST_DATA_ROW) == [], name
    # The settings and the parameters are not touched
    for name in UNTOUCHED_SHEETS:
        assert cell_values(result, name) == cell_values(lo_default_run, name), name
    summary = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert summary["TOTAL"] == 0 and summary["SBM"] == 0 and summary["DRC_NONSEC"] == 0 and summary["RRAO"] == 0
    assert log_rows(result, "ERROR") == [] and log_rows(result, "WARN") == []
    assert reconcile(result) == []


def test_clear_inputs_empties_the_outputs_and_load_sample_data_brings_the_sample_back(lo_default_path, lo_default_run, tmp_path):
    # The default workbook holds the results of the sample: without a run, Clear inputs leaves none of them
    cleared = tmp_path / "cleared.xlsx"
    assert lo_runner.run(cleared, ["M_Main.ClearInputs"], input_book=lo_default_path) == []
    empty = openpyxl.load_workbook(cleared, data_only=True)
    assert sheet_rows(lo_default_run, "Out_RiskClass") != []
    for name in ("Out_Summary", "Out_RiskClass", "Out_Buckets", "Out_DRC"):
        assert [r for r in sheet_rows(empty, name) if isinstance(r[1], (int, float))] == [], name
    assert any(v == "No results yet: press Run FRTB-ASA." for row in cell_values(empty, "Results") for v in row)
    # The sample and its result come back, and the regression test passes on them
    back = tmp_path / "back.xlsx"
    macros = ["M_Setup.LoadSampleData", "M_Main.RunFRTB_Silent", "TEST_Regression.Test_RunRegression_Silent"]
    assert lo_runner.run(back, macros, input_book=cleared) == []
    result = openpyxl.load_workbook(back, data_only=True)
    for name in INPUT_SHEETS:
        assert cell_values(result, name) == cell_values(lo_default_run, name), name
    assert reconcile(result) == []
    expected = {r[0]: r[1] for r in sheet_rows(lo_default_run, "Out_Summary")}
    actual = {r[0]: r[1] for r in sheet_rows(result, "Out_Summary")}
    assert set(actual) == set(expected)
    # The time of each run is its own (#611)
    assert all(actual[k] == v if isinstance(v, str) else close(actual[k], v) for k, v in expected.items() if k != "LAST_RUN")
    statuses = {r[4] for r in sheet_rows(result, "Test_Expected") if r[4] in ("PASS", "FAIL")}
    assert statuses == {"PASS"}


# --------------------------------------------------------------------------
# The state of the outputs (#596)
# --------------------------------------------------------------------------
def shown_states(wb):
    """The state written on each sheet that shows it, without its prefix."""
    return {sheet: str(wb[sheet][cell].value).removeprefix("Outputs: ")
            for sheet, cell in ref.OUTPUTS_STATE_CELLS.items()}


def test_a_run_marks_its_outputs_current(lo_default_run):
    sheet, cell = ref.RUN_FINGERPRINT_CELL
    assert lo_default_run[sheet][cell].value == "FP" + ref.run_fingerprint(lo_default_run)
    assert lo_default_run[sheet][cell].number_format == ";;;"
    assert shown_states(lo_default_run) == {"Results": "CURRENT", "Out_Summary": "CURRENT"}
    assert ref.outputs_state(lo_default_run) == "CURRENT"


def test_the_stored_fingerprint_is_read_by_its_value_then_by_its_formula():
    # LibreOffice returns no Value for the hidden text once the workbook is saved again, and
    # Excel may return no Formula for a hidden formula on a protected sheet: the run then
    # looked out of date at once in Excel (#600)
    source = (Path(__file__).resolve().parents[1] / "src" / "modules" / "CORE_Output.bas").read_text("cp1252")
    body = source[source.index("Public Function StoredRunFingerprint"):]
    body = body[:body.index("End Function")]
    value, formula = body.index("CStr(MarkCell.Value)"), body.index("CStr(MarkCell.Formula)")
    assert value < formula
    assert "If Left$(Stored, Len(RUN_MARK_PREFIX)) <> RUN_MARK_PREFIX Then Stored = Trim$(CStr(MarkCell.Formula))" in body


def test_writing_the_state_of_the_outputs_calculates_the_cover():
    # With manual calculation, Excel leaves the formulas of Cover as they were after a
    # run or a change of the state: every command that changes the outputs writes the
    # state, so that writer calculates Cover (#600)
    modules = Path(__file__).resolve().parents[1] / "src" / "modules"
    source = (modules / "CORE_Output.bas").read_text("cp1252")
    body = source[source.index("Public Sub WriteOutputsState"):]
    body = body[:body.index("End Sub")]
    assert body.index("Next SheetIndex") < body.index("GetSheet(SH_COVER).Calculate")
    # Results too, whose warning of incomplete results reads Out_Summary (#640)
    assert body.index("Next SheetIndex") < body.index("GetSheet(SH_RESULTS).Calculate")
    # The user flow of the Excel check reads Cover with manual calculation, and no
    # calculation of the application hides a cover left behind
    flow = (Path(__file__).resolve().parents[1] / "tests" / "modules" / "TEST_Acceptance.bas").read_text("cp1252")
    assert "Application.Calculation = XL_MANUAL_CALCULATION" in flow
    assert "Application.Calculate\r\n" not in flow and "Application.Calculate\n" not in flow


def test_setting_the_macros_name_calculates_the_cover():
    # With manual calculation, Excel does not calculate the notice of Cover when the name
    # it reads changes at open or around a save (#600)
    source = (Path(__file__).resolve().parents[1] / "src" / "modules" / "M_Main.bas").read_text("cp1252")
    body = source[source.index("Private Sub SetMacrosEnabledName"):]
    body = body[:body.index("End Sub")]
    assert body.index("Names(NAME_MACROS_ENABLED).RefersTo") < body.index("GetSheet(SH_COVER).Calculate")


def change_first_delta(wb):
    wb["In_Delta"].cell(FIRST_DATA_ROW, FIRST_COL + 6).value = 5000001


def undo_a_change(wb):
    set_table_value(wb, "P_GIRR", "GIRR_RW", 0.25, 2, 0.02)
    set_table_value(wb, "P_GIRR", "GIRR_RW", 0.25, 2, 0.017)


STATE_EDITS = {
    "input row": (change_first_delta, "OUT OF DATE"),
    "setting": (lambda wb: set_table_value(wb, "Control", "SETTINGS", "MARKET_RISK_MULTIPLIER", 2, 1.5),
                "OUT OF DATE"),
    "parameter": (lambda wb: set_table_value(wb, "P_GIRR", "GIRR_RW", 0.25, 2, 0.02), "OUT OF DATE"),
    "undone change": (undo_a_change, "CURRENT"),
    "description": (lambda wb: set_table_value(wb, "Control", "SETTINGS", "REPORTING_CCY", 3, "Edited text"),
                    "CURRENT"),
    "reference": (lambda wb: set_table_value(wb, "Control", "SETTINGS", "REPORTING_CCY", 4, "Edited text"),
                  "CURRENT"),
}


@pytest.mark.parametrize("change", list(STATE_EDITS))
def test_a_change_after_the_run_makes_the_outputs_out_of_date(lo_default_path, tmp_path, change):
    edit, state = STATE_EDITS[change]
    wb = openpyxl.load_workbook(lo_default_path)
    edit(wb)
    assert ref.outputs_state(wb) == state
    source = tmp_path / "state-in.xlsx"
    wb.save(source)
    out = tmp_path / "state-out.xlsx"
    refresh = "M_Main.RefreshOutputsState"
    assert lo_runner.run(out, [refresh], input_book=source, expected_results={refresh: state}) == []
    assert shown_states(openpyxl.load_workbook(out)) == {"Results": state, "Out_Summary": state}


@pytest.mark.parametrize("macros, edit", [
    (("M_Main.ClearOutputs",), None),
    (("M_Main.RunFRTB_Silent",), lambda wb: set_table_value(wb, "Control", "SETTINGS", "REPORTING_CCY", 2, None)),
], ids=["clear", "failed run"])
def test_cleared_outputs_have_no_state(lo_default_path, tmp_path, macros, edit):
    wb = openpyxl.load_workbook(lo_default_path)
    if edit is not None:
        edit(wb)
    source = tmp_path / "none-in.xlsx"
    wb.save(source)
    out = tmp_path / "none-out.xlsx"
    lo_runner.run(out, list(macros), input_book=source)
    result = openpyxl.load_workbook(out)
    sheet, cell = ref.RUN_FINGERPRINT_CELL
    assert result[sheet][cell].value is None
    assert shown_states(result) == {"Results": "NONE", "Out_Summary": "NONE"}
    assert ref.outputs_state(result) == "NONE"


def test_a_tiny_number_keeps_the_fingerprint_of_the_run(lo_default_path, tmp_path):
    # 10^(14 - exponent) alone overflows below about 1E-294; the run must still end (#596)
    rows = {"In_Delta": [["D001", "GIRR", "EUR", "ESTR", "YIELD", 1, 1e-300, "Tiny"]]}
    wb = run_rows(lo_default_path, tmp_path, "tiny", rows)
    sheet, cell = ref.RUN_FINGERPRINT_CELL
    assert wb[sheet][cell].value == "FP" + ref.run_fingerprint(wb)
    assert shown_states(wb) == {"Results": "CURRENT", "Out_Summary": "CURRENT"}
