"""The benchmark adapter of #445 and the comparer of docs/benchmark.md.

The adapter (tools/benchmark_python_mit.py) translates the neutral case into
another implementation's inputs and reads its results back; the comparer
(tools/compare_benchmark.py) applies the tolerance of docs/benchmark.md. Both
are tested here without the other implementation: the translation on the
exported sample, the read-back on records shaped like its output tables.
"""

from __future__ import annotations

import csv
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tools"))

import benchmark_python_mit as adapter  # noqa: E402
import compare_benchmark as comparer  # noqa: E402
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
def translated(case, tmp_path_factory):
    out = tmp_path_factory.mktemp("adapter")
    info = adapter.write_inputs(case, out)
    return out / "inputs", info


# --------------------------------------------------------------------------
# Translation of the case
# --------------------------------------------------------------------------
def test_every_case_row_is_translated_once(case, translated):
    inputs, _ = translated
    sensitivities = read_csv(inputs / "sensitivities.csv")
    expected = {"Delta": "delta.csv", "Vega": "vega.csv", "Curvature": "curvature.csv"}
    for measure, name in expected.items():
        ids = [row["trade_id"] for row in sensitivities if row["measure"] == measure]
        assert ids == [row["id"] for row in adapter.mapped(read_csv(case / name))], measure
    assert [row["position_id"] for row in read_csv(inputs / "drc_positions.csv")] == \
        [row["id"] for row in read_csv(case / "drc.csv")]
    assert [row["position_id"] for row in read_csv(inputs / "rrao_positions.csv")] == \
        [row["id"] for row in read_csv(case / "rrao.csv")]


def test_rows_of_an_unmapped_risk_class_are_listed_as_not_carried(case, translated):
    # The adapter maps the risk classes of the benchmark (#445); the securitizations came later (#538, #539)
    _, info = translated
    unmapped = [(row["id"], row["risk_class"]) for name in ("delta.csv", "vega.csv", "curvature.csv")
                for row in read_csv(case / name) if row["risk_class"] in ("CSR_SEC_NCTP", "CSR_SEC_CTP")]
    assert unmapped
    assert [item for item in info["not_carried"] if "(not mapped)" in item] == \
        [f"{name}: risk class {risk_class} (not mapped)" for name, risk_class in unmapped]


def test_codes_are_mapped_to_the_implementation(case, translated):
    inputs, _ = translated
    sensitivities = read_csv(inputs / "sensitivities.csv")
    assert {row["risk_class"] for row in sensitivities} <= set(adapter.RISK_CLASS.values())
    assert "COM" not in {row["risk_class"] for row in sensitivities}
    delta = {row["id"]: row for row in read_csv(case / "delta.csv")}
    for row in sensitivities:
        if row["measure"] == "Delta":
            source = delta[row["trade_id"]]
            assert row["subtype"] == adapter.SUB_TYPE.get(source["sub_type"], source["sub_type"])
            assert float(row["amount"]) == float(source["sensitivity"])
    for row in read_csv(inputs / "drc_positions.csv"):
        assert row["bucket"] in adapter.DRC_BUCKET.values()
        assert row["seniority"] in adapter.SENIORITY.values()
        assert row["rating"] in adapter.RATING.values()
    assert {row["rrao_type"] for row in read_csv(inputs / "rrao_positions.csv")} <= {"Exotic", "Other"}


def test_fx_vega_bucket_is_a_pair_and_curvature_flag_is_inverted(case, translated):
    inputs, _ = translated
    sensitivities = read_csv(inputs / "sensitivities.csv")
    fx_vega = [row for row in sensitivities if row["measure"] == "Vega" and row["risk_class"] == "FX"]
    assert fx_vega, "the sample has FX vega"
    assert all(row["bucket"].endswith("/EUR") for row in fx_vega)
    curvature = {row["id"]: row for row in read_csv(case / "curvature.csv")}
    for row in sensitivities:
        if row["measure"] == "Curvature":
            references = curvature[row["trade_id"]]["references_reporting_ccy"] == "TRUE"
            assert row["fx_cross_option"] == str(not references)


def test_regime_follows_the_case_settings():
    settings = {"reporting_ccy": "USD", "girr_specified_on": "TRUE", "fx_specified_on": "false",
                "fx_curv_divisor_on": "TRUE", "fx_curv_divisor_all_on": "FALSE"}
    options, unsupported = adapter.regime_options(settings)
    assert options == {"reporting_ccy": "USD", "girr_sqrt2": True, "fx_sqrt2": False,
                       "fx_curvature_scalar": True, "covered_aa_reduced_rw": False}
    assert unsupported == []
    _, unsupported = adapter.regime_options({**settings, "fx_curv_divisor_all_on": "TRUE"})
    assert len(unsupported) == 1 and unsupported[0].startswith("fx_curv_divisor_all_on")


def test_crr_regime_reports_without_the_two_multipliers():
    # #488: the EU regime of the implementation, with the multipliers of Delegated Regulation
    # (EU) 2026/1221 set to 1, so its totals compare with mine before them
    settings = {"reporting_ccy": "EUR", "girr_specified_on": "TRUE", "fx_specified_on": "TRUE",
                "fx_curv_divisor_on": "FALSE", "fx_curv_divisor_all_on": "FALSE",
                "drc_equity_any_maturity": "TRUE"}
    options, unsupported = adapter.regime_options(settings, "crr")
    assert options["eu_sbm_multiplier"] == 1.0 and options["eu_bank_multiplier"] == 1.0
    assert options["eu_rrao_exemptions"] and options["eu_zero_rw_sovereigns"]
    assert options["eu_drc_cash_hedge_maturity"] is True
    assert unsupported == []
    bcbs, _ = adapter.regime_options(settings)
    assert not any(key.startswith("eu_") for key in bcbs)


@pytest.fixture(scope="module")
def coverage(tmp_path_factory):
    out = tmp_path_factory.mktemp("coverage")
    export.export(out, variant="crr3-coverage")
    return out


def test_crr_regime_leaves_the_crr_csr_buckets_out(coverage, tmp_path):
    info = adapter.write_inputs(coverage, tmp_path, "crr")
    csr = [row["id"] for name in ("delta.csv", "vega.csv", "curvature.csv")
           for row in read_csv(coverage / name) if row["risk_class"] == "CSR_NS"]
    assert csr and [item for item in info["not_carried"] if "CSR_NS" in item] == \
        [f"{row_id}: risk class CSR_NS (not mapped)" for row_id in csr]
    sent = {row["trade_id"] for row in read_csv(tmp_path / "inputs" / "sensitivities.csv")}
    assert not sent & set(csr)
    assert info["regime_name"] == "crr"


def test_commodity_buckets_3a_and_3b_are_bucket_3_with_the_eu_ets_flag(coverage, tmp_path):
    adapter.write_inputs(coverage, tmp_path, "crr")
    case_bucket = {row["id"]: row["bucket"] for name in ("delta.csv", "vega.csv", "curvature.csv")
                   for row in read_csv(coverage / name)}
    com = [row for row in read_csv(tmp_path / "inputs" / "sensitivities.csv") if row["risk_class"] == "COMM"]
    assert {case_bucket[row["trade_id"]] for row in com} >= {"3", "3A", "3B"}
    for row in com:
        source = case_bucket[row["trade_id"]]
        assert row["bucket"] == ("3" if source in ("3A", "3B") else source)
        assert row["eu_ets"] == str(source == "3A")


def test_rrao_categories_go_by_weight_and_multiplier(coverage):
    # Article 495p: BERMUDAN, REALIZED_VOL and the hedges carry a multiplier of 0
    rows = {row["position_id"]: row for row in adapter.rrao_rows(coverage)}
    assert (rows["R001"]["rrao_type"], rows["R001"]["eu_exempt"]) == ("Exotic", False)
    assert (rows["R002"]["rrao_type"], rows["R002"]["eu_exempt"]) == ("Other", False)
    assert (rows["B20"]["rrao_type"], rows["B20"]["eu_exempt"]) == ("Other", True)
    assert (rows["B21"]["rrao_type"], rows["B21"]["eu_exempt"]) == ("Exotic", True)
    assert (rows["B22"]["rrao_type"], rows["B22"]["eu_exempt"]) == ("Exotic", True)


def test_rrao_categories_count_as_1_without_a_multiplier_table(coverage, tmp_path):
    # a case exported before the CRR3 move has only rrao_rw
    rows = [row for row in read_csv(coverage / "params.csv") if row["table"] != "rrao_multiplier"]
    adapter.write_csv(tmp_path / "params.csv", export.PARAMS_COLUMNS, rows)
    (tmp_path / "rrao.csv").write_bytes((coverage / "rrao.csv").read_bytes())
    assert not any(row["eu_exempt"] for row in adapter.rrao_rows(tmp_path))

def test_lgd_override_is_listed_as_not_carried(tmp_path):
    columns = ["id", "obligor", "bucket", "credit_quality", "seniority", "notional", "market_value",
               "maturity", "lgd"]
    adapter.write_csv(tmp_path / "drc.csv", columns, [
        {"id": "J1", "obligor": "A", "bucket": "CORP", "credit_quality": "UNRATED", "seniority": "COVERED",
         "notional": "100", "market_value": "100", "maturity": "1", "lgd": "0.4"},
        {"id": "J2", "obligor": "B", "bucket": "LGM", "credit_quality": "DEFAULTED", "seniority": "NON_SENIOR",
         "notional": "-50", "market_value": "-50", "maturity": "2", "lgd": ""},
    ])
    rows, not_carried = adapter.drc_rows(tmp_path)
    assert [(r["bucket"], r["rating"], r["seniority"]) for r in rows] == [
        ("Corporates", "Unrated", "Covered"), ("Local governments", "Defaulted", "NonSenior")]
    assert not_carried == ["J1: LGD override 0.4 (no LGD input)"]


def test_credit_quality_steps_are_sent_as_the_rating_band_of_the_same_weight(tmp_path):
    # CRR Article 325y(1): step 1 weighs 0.5% as AAA, step 2 3% as A, ..., step 6 50% as CCC;
    # ZERO_RW, the 0% of Article 325y(2), goes with the zero-weight flag
    columns = ["id", "obligor", "bucket", "credit_quality", "seniority", "notional", "market_value",
               "maturity", "lgd"]
    qualities = ["CQS1", "CQS2", "CQS3", "CQS4", "CQS5", "CQS6", "ZERO_RW", "AA"]
    adapter.write_csv(tmp_path / "drc.csv", columns, [
        {"id": f"J{i}", "obligor": f"O{i}", "bucket": "CORP", "credit_quality": quality, "seniority": "SENIOR",
         "notional": "100", "market_value": "100", "maturity": "1", "lgd": ""}
        for i, quality in enumerate(qualities)])
    rows, not_carried = adapter.drc_rows(tmp_path)
    assert [r["rating"] for r in rows] == ["AAA", "A", "BBB", "BB", "B", "CCC", "AAA", "AA"]
    assert [r["zero_rw"] for r in rows] == [False] * 6 + [True, False]
    assert not_carried == []


# --------------------------------------------------------------------------
# Results back into the levels of the case
# --------------------------------------------------------------------------
def test_sbm_results_map_back_to_the_case_levels():
    by_class = [{"risk_class": "COMM", "measure": "Delta", "scenario": "Low", "capital": 12.5}]
    buckets = [
        {"risk_class": "FX", "measure": "Vega", "scenario": "High", "bucket": "USD/EUR",
         "K_b": 3.0, "S_b": -2.0, "n_factors": 2, "direction": None},
        {"risk_class": "EQ", "measure": "Curvature", "scenario": "Medium", "bucket": 11,
         "K_b": 4.0, "S_b": 4.0, "n_factors": 1, "direction": "up"},
    ]
    rows = adapter.sbm_results(by_class, buckets)
    assert rows[0] == {"level": "risk_class", "measure": "capital", "value": "12.5", "risk_class": "COM",
                       "component": "DELTA", "scenario": "LOW"}
    fx = [row for row in rows if row.get("risk_class") == "FX"]
    assert {row["bucket"] for row in fx} == {"USD"}
    assert {row["measure"]: row["value"] for row in fx} == {"K_b": "3.0", "S_b": "-2.0", "risk_factors": "2.0"}
    assert {row["note"] for row in rows if row.get("risk_class") == "EQ"} == {"UP"}
    assert {row["bucket"] for row in rows if row.get("risk_class") == "EQ"} == {"11"}


def test_drc_short_jtd_is_positive_and_binding_scenario_is_the_largest():
    net = [{"bucket": "Corporates", "obligor": "A", "net_long": 10.0, "net_short": -4.0, "rw": 0.06}]
    buckets = [{"bucket": "Sovereigns", "net_long": 10.0, "net_short": -4.0, "HBR": 0.7,
                "RW_long": 0.6, "RW_short": 0.1, "DRC_b": 0.53}]
    rows = {(r["level"], r.get("bucket"), r["measure"]): r["value"] for r in adapter.drc_results(net, buckets)}
    assert rows[("drc_obligor", "CORP", "net_short_jtd")] == "4.0"
    assert rows[("drc_bucket", "SOV", "net_short_jtd")] == "4.0"
    assert rows[("drc_bucket", "SOV", "charge")] == "0.53"
    summary = adapter.summary_results({"Low": 3.0, "Medium": 5.0, "High": 4.0}, 5.0, 1.0, 0.5, 6.5)
    values = {row["measure"]: row["value"] for row in summary}
    assert values["SBM_SCENARIO"] == "MEDIUM"
    assert values["SBM_MEDIUM"] == "5.0" and values["TOTAL_WITHOUT_MULTIPLIERS"] == "6.5"
    assert "TOTAL" not in values


# --------------------------------------------------------------------------
# The comparer
# --------------------------------------------------------------------------
@pytest.mark.parametrize("mine, theirs, match", [
    ("100", "100.009", True),                 # the absolute floor
    ("100", "100.011", False),
    ("1000000000", "1000000999", True),       # one part in a million of mine
    ("1000000000", "1000001001", False),
    ("-1000000000", "-1000000999", True),
    ("LOW", "LOW", True),
    ("LOW", "MEDIUM", False),
    ("LOW", "1", False),
])
def test_tolerance_of_the_method(mine, theirs, match):
    assert comparer.values_match(mine, theirs) is match


def test_case_compared_with_itself_matches_at_every_level(case, tmp_path, capsys):
    assert comparer.main([str(case), str(case / "results.csv"), "--out", str(tmp_path / "diff.csv")]) == 0
    printed = capsys.readouterr().out
    assert "Differences beyond the tolerance: 0" in printed
    for level in comparer.LEVELS:
        assert f"| {level} |" in printed
    assert read_csv(tmp_path / "diff.csv") == []


def test_differences_and_one_sided_rows_are_reported(case, tmp_path, capsys):
    rows = read_csv(case / "results.csv")
    changed = next(i for i, row in enumerate(rows) if row["level"] == "summary" and row["measure"] == "TOTAL")
    rows[changed]["value"] = repr(float(rows[changed]["value"]) - 100.0)
    dropped = next(row for row in rows if row["level"] == "bucket")
    rows.remove(dropped)
    rows.append({**rows[0], "measure": "extra"})
    theirs = tmp_path / "theirs.csv"
    adapter.write_csv(theirs, list(rows[0]), rows)
    assert comparer.main([str(case), str(theirs), "--out", str(tmp_path / "diff.csv")]) == 1
    printed = capsys.readouterr().out
    assert "Only in my results: 1" in printed and "Only in theirs: 1" in printed
    assert "Differences beyond the tolerance: 1" in printed
    (diff,) = read_csv(tmp_path / "diff.csv")
    assert diff["measure"] == "TOTAL" and float(diff["gap"]) == pytest.approx(-100.0)


def test_duplicate_rows_are_refused(tmp_path):
    columns = [*comparer.KEY_COLUMNS, "value", "note"]
    row = dict.fromkeys(columns, "") | {"level": "summary", "measure": "TOTAL", "value": "1"}
    adapter.write_csv(tmp_path / "results.csv", columns, [row, row])
    with pytest.raises(ValueError, match="duplicate"):
        comparer.read_results(tmp_path / "results.csv")
