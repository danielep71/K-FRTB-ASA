"""The benchmark adapter of #446 (tools/benchmark_rust_gpl.py).

The adapter translates the neutral case into the single risk table of an
independent Rust engine with Python bindings, and reads its measures back.
The translation is tested here without the engine, on the exported sample;
running the engine needs its own environment (docs/benchmark.md).
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import math
import shutil
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tools"))

import benchmark_rust_gpl as adapter  # noqa: E402
import export_benchmark_case as export  # noqa: E402


def read_csv(path: Path) -> list[dict[str, str]]:
    with path.open(newline="", encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


@pytest.fixture(scope="module")
def case(tmp_path_factory):
    out = tmp_path_factory.mktemp("case")
    export.export(out)
    return out


@pytest.fixture(scope="module")
def risk(case, tmp_path_factory):
    out = tmp_path_factory.mktemp("adapter")
    adapter.write_inputs(case, out)
    rows = read_csv(out / "inputs" / "risk.csv")
    return {row["TradeId"]: row for row in rows}, rows


def test_every_case_row_is_translated_once(case, risk):
    by_id, rows = risk
    expected = [row["id"] for name in ("delta.csv", "vega.csv", "curvature.csv")
                for row in adapter.mapped(read_csv(case / name))]
    expected += [row["id"] for name in ("drc.csv", "rrao.csv") for row in read_csv(case / name)]
    assert [row["TradeId"] for row in rows] == expected
    assert list(rows[0]) == adapter.RISK_COLUMNS
    assert all(row["BucketCRR2"] == row["BucketBCBS"] for row in rows)


def test_securitization_rows_are_carried_with_their_tranche(case, risk, tmp_path):
    # #488: the engine has both securitization classes; a non-ACTP qualifier is the tranche
    by_id, _ = risk
    info = adapter.write_inputs(case, tmp_path)
    assert info["not_carried"] == [] and info["regime"] == "bcbs"
    sec = [row for name in ("delta.csv", "vega.csv", "curvature.csv") for row in read_csv(case / name)
           if row["risk_class"] in ("CSR_SEC_NCTP", "CSR_SEC_CTP")]
    assert {row["risk_class"] for row in sec} == {"CSR_SEC_NCTP", "CSR_SEC_CTP"}
    for row in sec:
        out = by_id[row["id"]]
        assert out["RiskClass"] == adapter.RISK_CLASS[row["risk_class"]]
        assert out["RiskFactor"] == row["qualifier"]
        assert out["Tranche"] == (row["qualifier"] if row["risk_class"] == "CSR_SEC_NCTP" else "")
    assert ("CSR_SEC_NCTP", "DELTA", "25") in adapter.present_buckets(case)


def test_sensitivities_go_to_the_tenor_column_or_spot(risk):
    by_id, _ = risk
    assert by_id["D002"]["Sensitivity_5Y"] == "-12000000.0"  # GIRR yield, 5 years
    assert by_id["D002"]["RiskFactorType"] == "Yield"
    assert by_id["D006"]["SensitivitySpot"] == "400000.0"  # GIRR inflation has no tenor
    assert by_id["D006"]["RiskFactorType"] == "Inflation"
    assert by_id["D031"]["Sensitivity_025Y"] == "1000000.0"  # spot gold, entered at the shortest vertex
    assert by_id["D031"]["CommodityLocation"] == "LONDON"
    assert by_id["D032"]["Sensitivity_025Y"] == "200000.0"
    assert (by_id["D024"]["RiskClass"], by_id["D024"]["RiskFactorType"]) == ("Equity", "EqRepo")
    assert (by_id["D013"]["RiskClass"], by_id["D013"]["RiskFactorType"]) == ("CSR_nonSec", "CDS")


def test_delta_rows_without_a_tenor_go_to_spot_whatever_the_tenor(case, tmp_path):
    # The run ignores the tenor of equity, FX, GIRR inflation and
    # cross-currency basis delta; the exporter keeps the number. A commodity
    # row with a tenor of 0 is a spot sensitivity.
    shutil.copytree(case, tmp_path, dirs_exist_ok=True)
    with (tmp_path / "delta.csv").open("a", newline="", encoding="utf-8") as handle:
        csv.writer(handle).writerows([
            ["D901", "EQ", "8", "BANK_A", "SPOT", "7.0", "100000.0"],
            ["D902", "FX", "USD", "", "", "1.0", "200000.0"],
            ["D903", "GIRR", "EUR", "HICP", "INFLATION", "7.0", "300000.0"],
            ["D904", "GIRR", "USD", "USD-EUR", "XCCY", "5.0", "400000.0"],
            ["D905", "COM", "7", "SILVER", "LONDON", "0.0", "500000.0"]])
    settings = adapter.read_params(tmp_path)["settings"]
    rows = {row["TradeId"]: row for row in adapter.risk_rows(tmp_path, settings)}
    for trade, value in (("D901", "100000.0"), ("D902", "200000.0"), ("D903", "300000.0"),
                         ("D904", "400000.0"), ("D905", "500000.0")):
        assert rows[trade]["SensitivitySpot"] == value
        assert all(column not in rows[trade] for column in adapter.TENOR_COLUMNS.values())


def test_tenors_match_the_vertices_within_the_run_tolerance(case, tmp_path):
    # The run matches a tenor to a vertex within 1e-6; the exporter keeps the
    # number as the workbook holds it.
    shutil.copytree(case, tmp_path, dirs_exist_ok=True)
    with (tmp_path / "delta.csv").open("a", newline="", encoding="utf-8") as handle:
        csv.writer(handle).writerows([
            ["D911", "GIRR", "EUR", "ESTR", "YIELD", "4.999999999999999", "100000.0"],
            ["D912", "COM", "2", "BRENT", "LONDON", "1e-9", "200000.0"]])
    with (tmp_path / "vega.csv").open("a", newline="", encoding="utf-8") as handle:
        csv.writer(handle).writerow(
            ["V911", "GIRR", "EUR", "", "", "0.9999999", "5.0000001", "300000.0"])
    settings = adapter.read_params(tmp_path)["settings"]
    rows = {row["TradeId"]: row for row in adapter.risk_rows(tmp_path, settings)}
    assert rows["D911"]["Sensitivity_5Y"] == "100000.0"
    assert rows["D912"]["SensitivitySpot"] == "200000.0"
    assert rows["V911"]["Sensitivity_1Y"] == "300000.0"
    assert rows["V911"]["GirrVegaUnderlyingMaturity"] == "5Y"
    with pytest.raises(KeyError):
        adapter._column("4.5")


def test_fx_buckets_are_pairs_with_the_reporting_currency(risk):
    by_id, _ = risk
    assert by_id["D033"]["BucketBCBS"] == "USDEUR"
    assert by_id["D033"]["SensitivitySpot"] == "3000000.0"
    assert by_id["V009"]["BucketBCBS"] == "USDEUR"
    assert adapter.case_bucket("FX", "USDEUR", "EUR") == "USD"
    assert adapter.case_bucket("GIRR", "EUR", "EUR") == "EUR"


def test_vega_rows_carry_option_and_underlying_maturity(risk):
    by_id, _ = risk
    assert by_id["V001"]["RiskCategory"] == "Vega"
    assert by_id["V001"]["Sensitivity_1Y"] == "400000.0"
    assert by_id["V001"]["GirrVegaUnderlyingMaturity"] == "5Y"
    assert by_id["V005"]["Sensitivity_05Y"] == "300000.0"


def test_curvature_rows_reproduce_the_case_cvr(case, risk):
    by_id, _ = risk
    for row in adapter.mapped(read_csv(case / "curvature.csv")):
        out = by_id[row["id"]]
        assert out["RiskCategory"] == "Delta"
        assert all(float(out[column]) == 0.0 for column in adapter.SENS_COLUMNS)
        # The engine's CVR is -(PnL - weighted delta); the delta is zero.
        assert -float(out["PnL_Up"]) == float(row["cvr_up"])
        assert -float(out["PnL_Down"]) == float(row["cvr_down"])
    assert by_id["C001"]["RiskFactor"] == "EUR"  # GIRR curvature: the currency
    assert by_id["C004"]["RiskFactorType"] == "EqSpot"  # needed for its risk weight
    assert by_id["C008"]["FxCurvDivEligibility"] == "false"  # references the reporting currency
    assert by_id["C009"]["FxCurvDivEligibility"] == "true"


@pytest.mark.parametrize("notional, market_value, lgd, jtd", [
    (10_000_000.0, 9_800_000.0, 0.75, 7_300_000.0),
    (-5_000_000.0, -5_100_000.0, 0.75, -3_850_000.0),
    (1_000_000.0, 100_000.0, 0.75, 0.0),  # a long is floored at zero
    (-1_000_000.0, -100_000.0, 0.75, 0.0),  # a short is capped at zero
])
def test_gross_jtd(notional, market_value, lgd, jtd):
    assert adapter.gross_jtd(notional, market_value, lgd) == pytest.approx(jtd)


def test_drc_rows_carry_jtd_seniority_and_act360_maturity(case, risk):
    by_id, _ = risk
    assert by_id["J001"]["GrossJTD"] == repr(7_300_000.0)
    assert by_id["J004"]["RiskFactorType"] == "Equity"
    assert by_id["J004"]["GrossJTD"] == repr(2_000_000.0)  # LGD 100%
    assert by_id["J010"]["RiskFactorType"] == "Covered"
    for row in read_csv(case / "drc.csv"):
        maturity = dt.datetime.strptime(by_id[row["id"]]["MaturityDate"], adapter.DATE_FORMAT)
        days = (maturity.date() - adapter.COB).days
        assert days / adapter.DAYS_PER_YEAR == pytest.approx(float(row["maturity"]))


@pytest.mark.parametrize("years", [0.501, 0.1234, 1.0 / 1000, 2.0 / 3.0])
def test_jtd_makes_up_the_rounding_of_the_maturity_date(years):
    # The engine scales the JTD by the Act/360 year fraction of a date.
    days = adapter.maturity_days(years)
    assert days >= 1
    engine_years = days / adapter.DAYS_PER_YEAR
    assert adapter.scaled_jtd(10_000_000.0, years) * engine_years == pytest.approx(
        10_000_000.0 * years, rel=1e-12)


def test_jtd_is_unchanged_when_the_maturity_is_whole_days():
    assert adapter.scaled_jtd(7_300_000.0, 5.0) == 7_300_000.0
    assert adapter.scaled_jtd(7_300_000.0, 0.25) == 7_300_000.0
    assert adapter.scaled_jtd(7_300_000.0, 0.0) == 7_300_000.0


def test_diagnostic_floors_and_caps_the_maturity(case):
    params = adapter.read_params(case)
    rows = {row["TradeId"]: row for row in adapter.drc_rows(case, params, clamp_maturity=True)}
    assert rows["J002"]["MaturityDate"] == adapter.maturity_date(1.0)  # 10 years
    assert rows["J007"]["MaturityDate"] == adapter.maturity_date(0.25)  # 0.1 years
    assert rows["J005"]["MaturityDate"] == adapter.maturity_date(0.5)


def test_blank_underlying_maturity_and_drc_maturity_are_translated(case, tmp_path):
    # GIRR inflation and cross-currency basis vega have no underlying
    # maturity, and a blank DRC maturity means one year: the exporter keeps
    # both blanks.
    shutil.copytree(case, tmp_path, dirs_exist_ok=True)
    with (tmp_path / "vega.csv").open("a", newline="", encoding="utf-8") as handle:
        csv.writer(handle).writerows([
            ["V901", "GIRR", "EUR", "", "INFLATION", "1.0", "", "100000.0"],
            ["V902", "GIRR", "EUR", "", "XCCY", "3.0", "", "50000.0"]])
    with (tmp_path / "drc.csv").open("a", newline="", encoding="utf-8") as handle:
        csv.writer(handle).writerow(
            ["J901", "ITALY", "SOV", "BBB", "SENIOR", "1000000.0", "1000000.0", "", ""])
    settings = adapter.read_params(tmp_path)["settings"]
    rows = {row["TradeId"]: row for row in adapter.risk_rows(tmp_path, settings)}
    assert rows["V901"]["RiskFactorType"] == "Inflation"
    assert rows["V902"]["RiskFactorType"] == "XCCY"
    assert "GirrVegaUnderlyingMaturity" not in rows["V901"]
    assert "GirrVegaUnderlyingMaturity" not in rows["V902"]
    assert rows["V902"]["Sensitivity_3Y"] == "50000.0"
    params = adapter.read_params(tmp_path)
    drc = {row["TradeId"]: row for row in adapter.drc_rows(tmp_path, params)}
    assert drc["J901"]["MaturityDate"] == adapter.maturity_date(1.0)


def test_rrao_rows_flag_their_category(risk):
    by_id, _ = risk
    assert (by_id["R001"]["EXOTIC_RRAO"], by_id["R001"]["OTHER_RRAO"]) == ("true", "false")
    assert by_id["R002"]["Notional"] == "20000000.0"


@pytest.fixture(scope="module")
def coverage(tmp_path_factory):
    out = tmp_path_factory.mktemp("coverage")
    export.export(out, variant="crr3-coverage")
    return out


def test_crr_leaves_out_the_rrao_categories_with_a_multiplier_of_zero(coverage):
    # Delegated Regulation (EU) 2026/1221, Article 495p; the engine has no such multiplier
    params = adapter.read_params(coverage)
    bcbs, left_out = adapter.rrao_rows(coverage, params)
    assert left_out == [] and {row["TradeId"] for row in bcbs} >= {"B20", "B21", "B22"}
    flags = {row["TradeId"]: (row["EXOTIC_RRAO"], row["OTHER_RRAO"]) for row in bcbs}
    assert flags["B20"] == ("false", "true") and flags["B21"] == ("true", "false")
    crr, left_out = adapter.rrao_rows(coverage, params, "crr")
    assert [row["TradeId"] for row in crr] == ["R001", "R002", "R003"]
    assert left_out == [f"{row_id}: RRAO category {category} has a multiplier of 0"
                        for row_id, category in (("B20", "BERMUDAN"), ("B21", "REALIZED_VOL"),
                                                 ("B22", "EXOTIC_HEDGE"))]


def test_rrao_categories_count_as_1_without_a_multiplier_table(coverage):
    # a case exported before the CRR3 move has only rrao_rw
    params = {table: values for table, values in adapter.read_params(coverage).items()
              if table != "rrao_multiplier"}
    for regime in ("bcbs", "crr"):
        rows, left_out = adapter.rrao_rows(coverage, params, regime)
        assert left_out == [] and {row["TradeId"] for row in rows} >= {"B20", "B21", "B22"}

def test_crr_runs_on_the_crr2_buckets(coverage, tmp_path):
    info = adapter.write_inputs(coverage, tmp_path, regime="crr")
    assert info["calc_params"]["jurisdiction"] == "CRR2" and info["regime"] == "crr"
    rows = {row["TradeId"]: row for row in read_csv(tmp_path / "inputs" / "risk.csv")}
    assert (rows["B08"]["BucketBCBS"], rows["B08"]["BucketCRR2"]) == ("10A", "10")
    assert (rows["B09"]["BucketBCBS"], rows["B09"]["BucketCRR2"]) == ("10B", "10")
    assert (rows["B14"]["BucketBCBS"], rows["B14"]["BucketCRR2"]) == ("3A", "3")
    assert (rows["B16"]["BucketBCBS"], rows["B16"]["BucketCRR2"]) == ("3B", "3")
    assert rows["B10"]["BucketCRR2"] == "9" and rows["B06"]["BucketCRR2"] == "DKKEUR"


def test_credit_quality_steps_go_in_as_the_rating_of_the_same_weight(coverage, risk):
    # CRR Article 325y(1); ZERO_RW keeps its name, which the engine weighs at 0
    by_id, _ = risk
    drc = {row["id"]: row["credit_quality"] for row in read_csv(coverage / "drc.csv")}
    rows = {row["TradeId"]: row for row in adapter.drc_rows(coverage, adapter.read_params(coverage))}
    expected = {"CQS1": "AAA", "CQS2": "A", "CQS3": "BBB", "CQS4": "BB", "CQS5": "B", "CQS6": "CCC",
                "UNRATED": "Unrated", "DEFAULTED": "Defaulted", "ZERO_RW": "ZERO_RW"}
    assert set(drc.values()) >= {"CQS1", "CQS2", "CQS5", "DEFAULTED", "UNRATED", "ZERO_RW"}
    for row_id, quality in drc.items():
        assert rows[row_id]["CreditQuality"] == expected[quality]
    assert by_id["J001"]["CreditQuality"] == "ZERO_RW"


def test_engine_settings_follow_the_case():
    settings = {"reporting_ccy": "EUR", "girr_specified_on": "TRUE", "fx_specified_on": "FALSE",
                "fx_curv_divisor_on": "TRUE", "fx_curv_divisor_all_on": "FALSE"}
    build, calc = adapter.engine_settings(settings)
    assert build["girr_sqrt2_div"] == "true" and build["fx_sqrt2_div"] == "false"
    assert build["DayCountConvention"] == "2"
    assert calc == {"reporting_ccy": "EUR", "jurisdiction": "BCBS", "apply_fx_curv_div": "true"}
    _, calc = adapter.engine_settings(settings, "crr")
    assert calc["jurisdiction"] == "CRR2"


# MAR21.51-57 as the case of #446 held them: (quality, group, type) of buckets 1-18.
MAR_CSR = {
    **{str(b): ("IG", str(b), "NAME") for b in range(1, 9)},
    **{str(b): ("HY", str(b - 8), "NAME") for b in range(9, 16)},
    "16": ("NA", "16", "OTHER"), "17": ("IG", "17", "INDEX"), "18": ("HY", "18", "INDEX"),
}
MAR_SECTOR_GROUPS = ["1", "2", "3", "4", "5", "6", "7", "8", "16", "17", "18"]
MAR_SECTOR: list[list[float]] = [
    [1, 0.75, 0.1, 0.2, 0.25, 0.2, 0.15, 0.1, 0, 0.45, 0.45],
    [0.75, 1, 0.05, 0.15, 0.2, 0.15, 0.1, 0.1, 0, 0.45, 0.45],
    [0.1, 0.05, 1, 0.05, 0.15, 0.2, 0.05, 0.2, 0, 0.45, 0.45],
    [0.2, 0.15, 0.05, 1, 0.2, 0.25, 0.05, 0.05, 0, 0.45, 0.45],
    [0.25, 0.2, 0.15, 0.2, 1, 0.25, 0.05, 0.15, 0, 0.45, 0.45],
    [0.2, 0.15, 0.2, 0.25, 0.25, 1, 0.05, 0.2, 0, 0.45, 0.45],
    [0.15, 0.1, 0.05, 0.05, 0.05, 0.05, 1, 0.05, 0, 0.45, 0.45],
    [0.1, 0.1, 0.2, 0.05, 0.15, 0.2, 0.05, 1, 0, 0.45, 0.45],
    [0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0],
    [0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0, 1, 0.75],
    [0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0, 0.75, 1],
]


@pytest.fixture(scope="module")
def mar_params(case):
    """The case's parameters with the MAR CSR tables, for the --diagnostic gamma."""
    params = adapter.read_params(case)
    params["csr_buckets"] = {f"{b}.{field}": value for b, row in MAR_CSR.items()
                             for field, value in zip(("quality", "group", "type"), row)}
    params["csr_sector"] = {f"{g}|{h}": str(MAR_SECTOR[i][j]) for i, g in enumerate(MAR_SECTOR_GROUPS)
                            for j, h in enumerate(MAR_SECTOR_GROUPS)}
    params["csr"] = {**params["csr"], "GAMMA_RATING": "0.5"}
    return params


def test_case_csr_gamma_is_mar21_57(mar_params):
    medium = adapter.case_csr_gamma(mar_params, "MEDIUM")
    assert all(medium[i][j] == medium[j][i] for i in range(18) for j in range(18))
    assert all(medium[i][i] == 0.0 for i in range(18))
    assert medium[1][2] == pytest.approx(0.05)  # buckets 2 and 3 (Table 5)
    assert medium[0][1] == pytest.approx(0.75)  # buckets 1 and 2
    assert medium[0][8] == pytest.approx(0.5)  # same sector, IG and HY: rating 50%
    assert all(medium[15][j] == 0.0 for j in range(18))  # bucket 16
    assert medium[16][17] == pytest.approx(0.75)  # indices
    high = adapter.case_csr_gamma(mar_params, "HIGH")
    low = adapter.case_csr_gamma(mar_params, "LOW")
    assert high[1][2] == pytest.approx(0.0625)
    assert low[0][1] == pytest.approx(0.5625)  # max(2 x 0.75 - 1, 0.75 x 0.75)


def test_case_csr_gamma_refuses_the_crr_buckets(case):
    # Since #472 the sample's CSR follows CRR Article 325ah (20 buckets, 10A and 10B).
    with pytest.raises(ValueError, match="not the 18 of MAR21.51"):
        adapter.case_csr_gamma(adapter.read_params(case), "MEDIUM")


def test_case_csr_gamma_crr_follows_article_325aj(case, mar_params):
    params = adapter.read_params(case)
    medium = adapter.case_csr_gamma_crr(params, "MEDIUM")
    assert len(medium) == 20 and all(medium[i][i] == 0.0 for i in range(20))
    rating, sector = params["csr_rating"], params["csr_sector"]
    # bucket 1 (ANY) and bucket 19 (IDX_IG): 50% under decision O3, times the sector of Table 5
    assert medium[0][18] == pytest.approx(float(rating["ANY|IDX_IG"]) * float(sector["1|19"]))
    assert float(rating["ANY|IDX_IG"]) == 0.5
    # the engine's bucket 10 is the case's 10A: same group as bucket 9, both steps 1 to 3
    assert medium[8][9] == pytest.approx(float(sector["9|9"]))
    assert all(medium[17][j] == 0.0 for j in range(20))  # bucket 18, the other sector
    with pytest.raises(ValueError, match="not the 20 of Article 325ah"):
        adapter.case_csr_gamma_crr(mar_params, "MEDIUM")


def test_crr_diagnostic_passes_my_csr_and_securitization_correlations(case):
    params = adapter.read_params(case)
    calc = adapter.diagnostic_calc_params(params, "crr")
    for name, size in (("csr_nonsec", 20), ("csr_ctp", 18), ("csr_sec_nonctp", 25)):
        for label in ("low", "medium", "high"):
            matrix = json.loads(calc[f"{name}_delta_gamma_{label}"])
            assert matrix["dim"] == [size, size]
    nctp = json.loads(calc["csr_sec_nonctp_delta_gamma_medium"])
    assert set(nctp["data"]) == {0.0}  # Article 325ao(1)
    assert calc["csr_ctp_diff_basis_rho_base"] == params["csr_ctp"]["RHO_BASIS"] == "0.99"
    ctp = json.loads(calc["csr_ctp_delta_gamma_medium"])["data"]
    # buckets 1 and 11 of Table 6: different credit quality categories, 50% times the sector
    sector = params["csr_sector"]
    groups = params["csr_ctp_buckets"]
    assert ctp[0 * 18 + 10] == pytest.approx(0.5 * float(sector[f"{groups['1.group']}|{groups['11.group']}"]))


def test_diagnostic_parameters_are_ndarray_json(mar_params):
    calc = adapter.diagnostic_calc_params(mar_params)
    assert sorted(calc) == ["csr_nonsec_delta_gamma_high", "csr_nonsec_delta_gamma_low",
                            "csr_nonsec_delta_gamma_medium"]
    medium = json.loads(calc["csr_nonsec_delta_gamma_medium"])
    assert medium["dim"] == [18, 18] and len(medium["data"]) == 324
    assert math.isclose(medium["data"][1 * 18 + 2], 0.05)


def test_only_buckets_with_inputs_are_read_back(case):
    present = adapter.present_buckets(case)
    assert ("CSR_NS", "DELTA", "18") in present
    assert ("CSR_NS", "VEGA", "18") not in present
    assert ("FX", "CURVATURE", "USD") in present


def test_measure_names_cover_every_component_and_scenario():
    names = [name for _, _, name in adapter.risk_class_requests("CSR_NS")]
    assert "CSR nonSec DeltaCharge Medium" in names and len(names) == 9
    buckets = adapter.bucket_requests("FX")
    assert ("DELTA", "LOW", "K_b", "FX DeltaKb") in buckets
    assert ("CURVATURE", "HIGH", "K_b", "FX Curvature Kb") in buckets
    assert ("VEGA", "HIGH", "K_b", "EQ VegaKb High") in adapter.bucket_requests("EQ")
