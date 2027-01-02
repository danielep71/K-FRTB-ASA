# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""The conversion of a long-format sensitivity file into the input CSV files (#639).

The example of docs/csv/long_format converts into the rows its mapping says, every source row is written or left
out with its reason, a class rule moves a row to another risk class (#704), a mapping the tool cannot use stops it,
and the sample portfolio, exploded into one row per instrument and converted back, gives the result of the sample
in the workbook.
"""

from __future__ import annotations

import csv
import json
import math
import shutil
import sys
from pathlib import Path
from typing import Any

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import convert_sensitivities as cs  # noqa: E402
import lo_runner  # noqa: E402

LONG = ROOT / "docs" / "csv" / "long_format"
SOURCE = LONG / "K-FRTB-ASA_long_format_example.csv"
MAPPING = LONG / "K-FRTB-ASA_long_format_mapping.json"
EXAMPLES = ROOT / "docs" / "csv" / "examples"
SAMPLE = "TEST_Staging.Test_CommitSample_Report"


def rows(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8", newline="") as handle:
        return list(csv.DictReader(handle, delimiter=";"))


def keyed(path: Path, *fields: str) -> dict[tuple[str, ...], dict[str, str]]:
    return {tuple(r[f] for f in fields): r for r in rows(path)}


@pytest.fixture(scope="module")
def example(tmp_path_factory: pytest.TempPathFactory) -> tuple[cs.Result, Path]:
    out = tmp_path_factory.mktemp("long") / "out"
    return cs.convert(SOURCE, MAPPING, out), out


def test_the_example_converts_into_the_rows_of_its_mapping(example: tuple[cs.Result, Path]) -> None:
    """Rows of the same risk factor are added up; the mapping places inflation, basis and carbon rows."""
    result, out = example
    assert result.accepted
    delta = keyed(out / "Delta.csv", "RiskClass", "Bucket", "Qualifier", "SubType", "Tenor")
    # Two instruments on the same vertex of a curve make one risk factor
    assert delta[("GIRR", "EUR", "EURIBOR6M", "YIELD", "5")]["Sensitivity"] == "1000"
    assert delta[("GIRR", "EUR", "EURIBOR6M", "YIELD", "5")]["Comment"] == "source rows: 2"
    # Inflation and basis rows leave their own buckets for the currency of the curve
    assert delta[("GIRR", "EUR", "EUR HICPXT", "INFLATION", "")]["Sensitivity"] == "300"
    assert delta[("GIRR", "GBP", "USD", "XCCY", "")]["Sensitivity"] == "-150"
    assert delta[("GIRR", "USD", "EUR", "XCCY", "")]["Sensitivity"] == "80"
    # Two curves of the same issuer are one CSR risk factor; bond and CDS stay apart
    assert delta[("CSR_NS", "4", "ISSUER_A", "BOND", "3")]["Sensitivity"] == "-800"
    assert delta[("CSR_NS", "4", "ISSUER_A", "CDS", "5")]["Sensitivity"] == "250"
    assert ("CSR_SEC_NCTP", "1", "TRANCHE_A1", "BOND", "5") in delta
    assert ("EQ", "8", "STOCK_A", "SPOT", "") in delta and ("EQ", "8", "STOCK_A", "REPO", "") in delta
    # Carbon allowances under the EU ETS go to bucket 3A, electricity stays in 3
    assert ("COM", "3A", "EUA_DEC27", "FINANCIAL", "1") in delta
    assert ("COM", "3", "POWER_DE", "FINANCIAL", "0.5") in delta
    assert ("FX", "USD", "", "", "") in delta
    # Gold booked as FX XAU is moved by the class rule to commodity bucket 7, at the tenor the rule gives (#704)
    assert delta[("COM", "7", "GOLD", "", "0")]["Sensitivity"] == "60"
    # A bucket outside CURRENCIES goes to a file of its own; the GIRR XAU curve matches no class rule
    assert list(keyed(out / "Delta_unlisted.csv", "RiskClass", "Bucket")) == [("GIRR", "XAU")]
    vega = keyed(out / "Vega.csv", "RiskClass", "Bucket", "Qualifier", "OptionMaturity", "UnderlyingMaturity")
    assert set(vega) == {("GIRR", "EUR", "", "1", "5"), ("EQ", "8", "STOCK_A", "0.5", ""), ("FX", "USD", "", "1", ""),
                         ("COM", "7", "GOLD", "1", "")}
    curvature = keyed(out / "Curvature.csv", "RiskClass", "Bucket", "Qualifier", "RefReportingCcy")
    # The up and down rows of a risk factor are paired, and GIRR adds up the curves of a currency
    girr = curvature[("GIRR", "EUR", "", "")]
    assert (girr["CVR_Up"], girr["CVR_Down"], girr["Comment"]) == ("-7", "3", "source rows: 2 up, 1 down")
    # An FX option on a pair with the reporting currency is flagged, the others are not
    assert curvature[("FX", "USD", "", "TRUE")]["CVR_Up"] == "-8"
    assert curvature[("FX", "USD", "", "FALSE")]["CVR_Up"] == "2"
    # A moved FX curvature row has no currency pair to flag
    gold = curvature[("COM", "7", "GOLD", "")]
    assert (gold["CVR_Up"], gold["CVR_Down"]) == ("-3", "2")
    assert not any(r["RiskClass"] == "FX" and r["Bucket"] == "XAU"
                   for name in ("Delta", "Vega", "Curvature") for r in rows(out / f"{name}.csv"))


def test_every_source_row_is_written_or_left_out_with_its_reason(example: tuple[cs.Result, Path]) -> None:
    result, out = example
    used = 0
    for path in out.glob("*.csv"):
        if path.name == "left_out.csv":
            continue
        for row in rows(path):
            used += sum(int(n) for n in row["Comment"].replace(",", "").split() if n.isdigit())
    assert used == result.rows_used
    assert result.rows_used + len(result.left_out) == result.rows_read
    left = {int(r["Line"]): r["Reason"] for r in rows(out / "left_out.csv")}
    assert left == {
        18: "FX bucket is the reporting currency EUR",
        31: "value in 'USD', not in the reporting currency EUR",
        32: "risk class 'CVA' is not in the mapping",
        33: "value 'n/a' is not a number",
    }
    record = json.loads((out / "conversion_record.json").read_text(encoding="utf-8"))
    assert record["rows_read"] == 36 and record["rows_left_out"] == 4 and record["accepted"] is True
    assert record["moved_by_rule"] == {"FX XAU -> COM 7": 4} and result.moved == record["moved_by_rule"]


def mapping_with(tmp_path: Path, change: dict[str, Any]) -> Path:
    mapping = json.loads(MAPPING.read_text(encoding="utf-8"))
    mapping.update(change)
    path = tmp_path / "mapping.json"
    path.write_text(json.dumps(mapping), encoding="utf-8")
    return path


def test_the_scale_of_a_risk_class_multiplies_its_delta_values_only(tmp_path: Path) -> None:
    plain = cs.convert(SOURCE, MAPPING, tmp_path / "plain")
    assert plain.accepted
    mapping = mapping_with(tmp_path, {"scale": {"GIRR": 10000}})
    cs.convert(SOURCE, mapping, tmp_path / "out")
    delta = keyed(tmp_path / "out" / "Delta.csv", "RiskClass", "Bucket", "Qualifier", "SubType", "Tenor")
    assert delta[("GIRR", "EUR", "EURIBOR6M", "YIELD", "5")]["Sensitivity"] == "10000000"
    assert delta[("EQ", "8", "STOCK_A", "SPOT", "")]["Sensitivity"] == "900"
    for name in ("Vega.csv", "Curvature.csv"):
        assert (tmp_path / "out" / name).read_text(encoding="utf-8") == \
            (tmp_path / "plain" / name).read_text(encoding="utf-8")


def test_a_value_outside_a_map_leaves_the_row_out(tmp_path: Path) -> None:
    mapping = json.loads(MAPPING.read_text(encoding="utf-8"))
    del mapping["fields"]["GIRR"]["sub_type"]["map"]["Basis"]
    path = tmp_path / "mapping.json"
    path.write_text(json.dumps(mapping), encoding="utf-8")
    result = cs.convert(SOURCE, path, tmp_path / "out")
    assert [(line, reason) for line, reason in result.left_out if line in (6, 7)] == [
        (6, "no sub-type in the mapping for 'Basis'"), (7, "no sub-type in the mapping for 'Basis'")]


def test_a_value_that_is_not_finite_or_a_vertex_the_row_reads_leaves_the_row_out(tmp_path: Path) -> None:
    """NaN and infinite values never reach a total; a placeholder in a vertex the risk factor does not read is
    harmless, one in a vertex it reads leaves the row out."""
    header = SOURCE.read_text(encoding="utf-8").splitlines()[0]
    lines = [header,
             "F1;USD;N/A;N/A;FX;USD;;;;;;Delta;100;EUR",
             "F2;USD;;;FX;USD;;;;;;Delta;NaN;EUR",
             "F3;USD;;;FX;USD;;;;;;Delta;1e309;EUR",
             "F4;USD;;;FX;USD;;;;;;Curvature Up;-inf;EUR",
             "S1;EURIBOR6M;5;N/A;GIRR;EUR;Interest Rate;;;;;Delta;7;EUR",
             "S2;EURIBOR6M;N/A;;GIRR;EUR;Interest Rate;;;;;Delta;7;EUR",
             "S3;EURIBOR6M;inf;;GIRR;EUR;Interest Rate;;;;;Delta;7;EUR",
             "O1;STOCK_A;0.5;N/A;EQ;8;;;;;;Vega;3;EUR"]
    source = tmp_path / "source.csv"
    source.write_text("\n".join(lines) + "\n", encoding="utf-8")
    result = cs.convert(source, MAPPING, tmp_path / "out")
    assert result.accepted
    assert result.left_out == [
        (3, "value 'NaN' is not a finite number"),
        (4, "value '1e309' is not a finite number"),
        (5, "value '-inf' is not a finite number"),
        (7, "vertex_1 'N/A' is not a number"),
        (8, "vertex_1 'inf' is not a finite number"),
    ]
    delta = keyed(tmp_path / "out" / "Delta.csv", "RiskClass", "Bucket", "Qualifier", "Tenor", "Sensitivity")
    assert set(delta) == {("FX", "USD", "", "", "100"), ("GIRR", "EUR", "EURIBOR6M", "5", "7")}
    assert [r["Sensitivity"] for r in rows(tmp_path / "out" / "Vega.csv")] == ["3"]


def test_a_class_rule_needs_the_vertex_of_the_new_class_and_matches_its_qualifier(tmp_path: Path) -> None:
    """Without tenor_to a moved FX delta has no tenor for COM and is left out with its reason, while the vega and
    curvature rows still move; a rule whose qualifier does not match leaves the row where risk_classes puts it."""
    rule = {"risk_class": "FX", "bucket": "XAU", "risk_class_to": "COM", "bucket_to": "7", "qualifier_to": "GOLD"}
    result = cs.convert(SOURCE, mapping_with(tmp_path, {"class_rules": [rule]}), tmp_path / "out")
    assert (34, "moved to COM 7 by a class rule, without the tenor it reads") in result.left_out
    assert result.moved == {"FX XAU -> COM 7": 3}
    # The qualifier of an FX row is blank: a rule that asks for a prefix does not match it
    unmatched = dict(rule, qualifier_starts_with="GOLD", tenor_to=0)
    result = cs.convert(SOURCE, mapping_with(tmp_path, {"class_rules": [unmatched]}), tmp_path / "unmatched")
    assert result.moved == {}
    assert ("FX", "XAU") in keyed(tmp_path / "unmatched" / "Delta_unlisted.csv", "RiskClass", "Bucket")


@pytest.mark.parametrize(("change", "message"), [
    ({"columns": {"value": "Value"}}, "missing ['risk_class', 'sensitivity_type']"),
    ({"risk_classes": {"GIRR": "IR"}}, "'GIRR' maps to 'IR'"),
    ({"sensitivity_types": {"Delta": "GAMMA"}}, "'Delta' maps to 'GAMMA'"),
    ({"reporting_currency": ""}, "reporting_currency is required"),
    ({"scale": {"CVA": 1}}, "'CVA' is not a risk class"),
    ({"fx_reference": {"column": "pair"}}, "reads the column 'pair'"),
    ({"class_rules": [{"risk_class": "FX", "bucket": "XAU", "risk_class_to": "COM"}]}, "rule 1 has no bucket_to"),
    ({"class_rules": [{"risk_class": "FX", "bucket": "XAU", "risk_class_to": "GOLD", "bucket_to": "7"}]},
     "risk_class_to 'GOLD' is not one of"),
    ({"class_rules": [{"risk_class": "COM", "bucket": "3", "risk_class_to": "COM", "bucket_to": "3A"}]},
     "keeps the risk class COM: use bucket_rules"),
    ({"class_rules": [{"risk_class": "FX", "bucket": "XAU", "risk_class_to": "COM", "bucket_to": "7",
                       "tenor_to": "spot"}]}, "tenor_to 'spot' is not a number"),
])
def test_a_mapping_the_tool_cannot_use_stops_it(tmp_path: Path, change: dict[str, Any], message: str) -> None:
    with pytest.raises(cs.MappingError, match=message.replace("[", r"\[").replace("]", r"\]")):
        cs.load_mapping(mapping_with(tmp_path, change))


def test_a_source_with_a_mapped_column_twice_stops_the_tool(tmp_path: Path) -> None:
    header, *lines = SOURCE.read_text(encoding="utf-8").splitlines()
    value = json.loads(MAPPING.read_text(encoding="utf-8"))["columns"]["value"]
    source = tmp_path / "doubled.csv"
    source.write_text("\n".join([header + ";" + value] + [line + ";7" for line in lines]) + "\n", encoding="utf-8")
    with pytest.raises(cs.MappingError, match=rf"more than one column \['{value}'\]"):
        cs.convert(source, MAPPING, tmp_path / "out")
    assert cs.main([str(source), str(MAPPING), str(tmp_path / "cmd")]) == 2


@pytest.mark.parametrize(("tail", "message"), [
    ('FX;Delta;USD;100;"unclosed\nFX;Delta;GBP;200;\n', "not valid CSV"),
    ('FX;Delta;USD;100;"open\nFX;Delta;GBP;200;"x\nFX;Delta;JPY;5;\n', "not valid CSV"),
    ("FX;Delta;USD;100;;extra\n", "6 fields on line 2, more than its 5 columns"),
])
def test_a_malformed_csv_source_stops_the_tool(tmp_path: Path, tail: str, message: str) -> None:
    source = tmp_path / "bad.csv"
    source.write_text("Class;Type;Bucket;Value;Comment\n" + tail, encoding="utf-8")
    mapping = tmp_path / "mapping.json"
    mapping.write_text(json.dumps({
        "reporting_currency": "EUR",
        "columns": {"risk_class": "Class", "sensitivity_type": "Type", "bucket": "Bucket", "value": "Value"},
        "risk_classes": {"FX": "FX"}, "sensitivity_types": {"Delta": "DELTA"}}), encoding="utf-8")
    with pytest.raises(cs.MappingError, match=message):
        cs.convert(source, mapping, tmp_path / "out")


def test_a_left_out_row_names_its_physical_line_after_a_multiline_field(tmp_path: Path) -> None:
    source = tmp_path / "multiline.csv"
    source.write_text('Class;Type;Bucket;Value;Comment\nFX;Delta;USD;100;"two\nlines"\nFX;Delta;GBP;x;\n',
                      encoding="utf-8")
    mapping = tmp_path / "mapping.json"
    mapping.write_text(json.dumps({
        "reporting_currency": "EUR",
        "columns": {"risk_class": "Class", "sensitivity_type": "Type", "bucket": "Bucket", "value": "Value"},
        "risk_classes": {"FX": "FX"}, "sensitivity_types": {"Delta": "DELTA"}}), encoding="utf-8")
    result = cs.convert(source, mapping, tmp_path / "out")
    assert result.left_out == [(4, "value 'x' is not a number")]


def test_the_command_refuses_a_folder_that_is_not_empty(tmp_path: Path) -> None:
    (tmp_path / "old.csv").write_text("x", encoding="utf-8")
    assert cs.main([str(SOURCE), str(MAPPING), str(tmp_path)]) == 2
    assert cs.main([str(SOURCE), str(MAPPING), str(tmp_path / "new")]) == 0


def test_the_currencies_are_those_of_the_template() -> None:
    # CURRENCIES, and the codes CURRENCY_MAP reads as a currency (#640): CNH is read as CNY,
    # while XAU belongs to commodity bucket 7 and its GIRR and FX rows stay unlisted
    codes = cs.read_currencies(cs.TEMPLATE_BOOK)
    assert {"EUR", "USD", "GBP", "JPY", "CNY", "CNH"} <= codes
    assert not {"XAU", "XAG", "XPT", "XPD", "SOURCE CODE"} & codes


def test_a_currency_in_lower_case_is_read_as_the_run_reads_it(tmp_path: Path) -> None:
    # CURRENCIES accepts " usd " as USD, so the converter keeps the USD rows in the main files
    book = openpyxl.load_workbook(cs.TEMPLATE_BOOK)
    table = ""
    for row in book["P_General"].iter_rows(min_col=3, max_col=3):
        value = str(row[0].value or "")
        if value.startswith("["):
            table = value
        elif table.startswith("[CURRENCIES]") and value == "USD":
            row[0].value = " usd "
            break
    else:
        pytest.fail("USD not found in CURRENCIES")
    path = tmp_path / "book.xlsx"
    book.save(path)
    assert "USD" in cs.read_currencies(path)


def test_a_metal_added_to_the_currencies_stays_unlisted(tmp_path: Path) -> None:
    # CURRENCY_MAP prevails over CURRENCIES, as in the run (#640): a metal listed as a currency
    # is still skipped in GIRR and FX, so its rows stay in the unlisted files
    book = openpyxl.load_workbook(cs.TEMPLATE_BOOK)
    sheet = book["P_General"]
    table = ""
    for row in sheet.iter_rows(min_col=3, max_col=3):
        value = str(row[0].value or "")
        if value.startswith("["):
            table = value
        elif table.startswith("[CURRENCIES]") and value == "USD":
            row[0].value = "XAU"
            break
    else:
        pytest.fail("USD not found in CURRENCIES")
    path = tmp_path / "book.xlsx"
    book.save(path)
    codes = cs.read_currencies(path)
    assert "XAU" not in codes and {"EUR", "CNH"} <= codes


# The sample in long format: one column per field of the workbook, so the identity mapping gives it back
IDENTITY = {
    "reporting_currency": "EUR",
    "columns": {"instrument": "Instrument", "risk_class": "RiskClass", "bucket": "Bucket",
                "qualifier": "Qualifier", "sub_type": "SubType", "vertex_1": "Vertex1", "vertex_2": "Vertex2",
                "sensitivity_type": "Type", "value": "Value", "pair": "Pair"},
    "sensitivity_types": {"Delta": "DELTA", "Vega": "VEGA", "Up": "CURVATURE_UP", "Down": "CURVATURE_DOWN"},
    "risk_classes": {c: c for c in cs.CLASSES},
    "fields": {c: {"sub_type": {"column": "sub_type"}, "qualifier": {"column": "qualifier"}} for c in cs.CLASSES},
    "fx_reference": {"column": "pair", "separator": "/"},
}


def sample_in_long_format(path: Path) -> None:
    """Each row of the examples split into two instruments; each curvature row into an up and a down row."""
    out = [["Instrument", "RiskClass", "Bucket", "Qualifier", "SubType", "Vertex1", "Vertex2", "Type", "Value",
             "Pair"]]
    for r in rows(EXAMPLES / "K-FRTB-ASA_Delta_example.csv"):
        value = float(r["Sensitivity"])
        for n, part in ((1, value * 0.25), (2, value * 0.75)):
            out.append([f"{r['ID']}-{n}", r["RiskClass"], r["Bucket"], r["Qualifier"], r["SubType"], r["Tenor"],
                        "", "Delta", repr(part), ""])
    for r in rows(EXAMPLES / "K-FRTB-ASA_Vega_example.csv"):
        out.append([r["ID"], r["RiskClass"], r["Bucket"], r["Qualifier"], r["SubType"], r["OptionMaturity"],
                    r["UnderlyingMaturity"], "Vega", r["Sensitivity"], ""])
    for r in rows(EXAMPLES / "K-FRTB-ASA_Curvature_example.csv"):
        pair = f"{r['Bucket']}/EUR" if r["RefReportingCcy"] == "TRUE" else f"{r['Bucket']}/XXX"
        for side, column in (("Up", "CVR_Up"), ("Down", "CVR_Down")):
            out.append([r["ID"], r["RiskClass"], r["Bucket"], r["Qualifier"], r["SubType"], "", "", side,
                        r[column], pair])
    with path.open("w", encoding="utf-8", newline="") as handle:
        csv.writer(handle, delimiter=";").writerows(out)


def same_value(actual: object, expected: object) -> bool:
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        return math.isclose(float(actual), float(expected), rel_tol=1e-9, abs_tol=1e-6)
    return actual == expected


def test_the_sample_in_long_format_converted_gives_the_result_of_the_sample(
        lo_default_run: openpyxl.Workbook, lo_default_path: Path, tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch) -> None:
    """The sample portfolio, exploded into instruments and converted back, imported, validated and committed,
    gives the summary and the regression result of the sample typed by hand."""
    source, mapping, out = tmp_path / "long.csv", tmp_path / "identity.json", tmp_path / "out"
    sample_in_long_format(source)
    mapping.write_text(json.dumps(IDENTITY), encoding="utf-8")
    result = cs.convert(source, mapping, out)
    assert result.accepted and result.left_out == []
    assert not any(out.glob("*_unlisted.csv"))
    files = tmp_path / "files"
    files.mkdir()
    for kind in ("Delta", "Vega", "Curvature"):
        shutil.copy(out / f"{kind}.csv", files / f"K-FRTB-ASA_{kind}_example.csv")
    for kind in ("DRC", "DRC_SEC", "RRAO"):
        shutil.copy(EXAMPLES / f"K-FRTB-ASA_{kind}_example.csv", files)
    counts = {kind: len(rows(files / f"K-FRTB-ASA_{kind}_example.csv"))
              for kind in ("Delta", "Vega", "Curvature", "DRC", "DRC_SEC", "RRAO")}
    monkeypatch.setenv("TMPDIR", str(files))
    monkeypatch.delenv("TEMP", raising=False)
    book = tmp_path / "converted.xlsx"
    committed = "; ".join(f"{kind.lower()}={n}" for kind, n in counts.items())
    errors = lo_runner.run(book, ["M_Main.ClearInputs", SAMPLE, "M_Main.RunFRTB_Silent",
                                  "TEST_Regression.Test_RunRegression_Silent"],
                           input_book=lo_default_path,
                           expected_results={SAMPLE: f"PASS: RESULT=COMMITTED; {committed}"})
    assert errors == []
    converted = openpyxl.load_workbook(book, data_only=True)

    def summary(workbook: openpyxl.Workbook) -> dict[object, object]:
        cells = workbook["Out_Summary"].iter_rows(min_row=6, min_col=3, values_only=True)
        return {r[0]: r[1] for r in cells if r and r[0] not in (None, "")}

    expected, actual = summary(lo_default_run), summary(converted)
    assert set(actual) == set(expected)
    # The time of the run differs from one run to the next
    assert all(same_value(actual[k], v) for k, v in expected.items() if k != "LAST_RUN")
    statuses = {r[4] for r in converted["Test_Expected"].iter_rows(min_row=6, min_col=3, values_only=True)
                if r and r[4] in ("PASS", "FAIL")}
    assert statuses == {"PASS"}
