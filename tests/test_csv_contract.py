"""The CSV format of the six input files and its reference reader (#524)."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import csv_contract  # noqa: E402

CASES = json.loads((ROOT / "tests" / "csv" / "cases.json").read_text(encoding="utf-8"))["cases"]


def case_bytes(case: dict[str, Any]) -> bytes:
    return bytes.fromhex(case["hex"]) if "hex" in case else case["text"].encode("utf-8")


def variants(case: dict[str, Any]) -> list[tuple[str, bytes]]:
    data = case_bytes(case)
    found = [("as written", data)]
    if case.get("variants", True):
        found.append(("with a byte order mark", b"\xef\xbb\xbf" + data))
        found.append(("with CRLF line ends", data.replace(b"\n", b"\r\n")))
    return found


@pytest.mark.parametrize("case", CASES, ids=[case["name"] for case in CASES])
def test_every_case_gives_its_findings_and_records(case: dict[str, Any]) -> None:
    for label, data in variants(case):
        result = csv_contract.read_bytes(data, case["kind"], max_bytes=case.get("max_bytes"),
                                         max_records=case.get("max_records"))
        assert [finding.text() for finding in result.findings] == case["expected"], label
        structural = any(csv_contract.ERRORS[code.split("|")[0]]["structural"] for code in case["expected"])
        assert result.readable is not structural, label
        assert result.accepted is (case["expected"] == []), label
        if "records" in case:
            assert len(result.records) == case["records"] == len(result.lines), label
        if "first_record" in case:
            assert result.records[0] == case["first_record"], label


def test_the_cases_cover_every_finding_code_and_every_kind() -> None:
    codes = {text.split("|")[0] for case in CASES for text in case["expected"]}
    assert codes == set(csv_contract.ERRORS)
    assert {case["kind"] for case in CASES} == {kind for kind, _ in csv_contract.FILES}


def test_the_contract_is_current_and_follows_the_input_sheets() -> None:
    assert csv_contract.main([]) == 0
    contract = csv_contract.load_contract()
    inputs = {item["sheet"]: item for item in json.loads(csv_contract.CONTRACTS.read_text(encoding="utf-8"))["inputs"]}
    assert [item["kind"] for item in contract["files"]] == ["Delta", "Vega", "Curvature", "DRC", "DRC_SEC", "RRAO"]
    for item in contract["files"]:
        columns = inputs[item["sheet"]]["columns"]
        # The columns of a file are the columns of its sheet, in the same order and with the same keys
        assert [column["name"] for column in item["columns"]] == [column["field"] for column in columns]
        assert [column["sheet_header"] for column in item["columns"]] == [column["caption"] for column in columns]
        for column in item["columns"]:
            assert column["type"] in {"text", "code", "number"}
            assert ("allowed" in column) is (column["type"] == "code")
    format_ = contract["format"]
    assert format_["delimiter"] == ";" and format_["decimal_separator"] == "."


def test_the_codes_of_a_fixed_list_are_checked_and_the_others_left_to_the_validation() -> None:
    contract = csv_contract.load_contract()
    delta = csv_contract.file_spec(contract, "Delta")
    by_name = {column["name"]: column for column in delta["columns"]}
    assert by_name["RiskClass"]["allowed"] == ["GIRR", "CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM", "FX"]
    # The sub-type of a commodity is a delivery location: free text, checked by risk class later
    assert by_name["SubType"]["type"] == "text" and by_name["SubType"]["validated_later"] == ["values: by risk class"]
    # A value required only on some rows is optional in the file
    assert by_name["Tenor"]["required"] is False and by_name["Sensitivity"]["required"] is True
    drc = {column["name"]: column for column in csv_contract.file_spec(contract, "DRC")["columns"]}
    assert drc["Bucket"]["type"] == "text" and drc["Bucket"]["validated_later"] == ["values: P_DRC.DRC_BUCKETS"]
    curvature = {column["name"]: column for column in csv_contract.file_spec(contract, "Curvature")["columns"]}
    assert curvature["RefReportingCcy"]["allowed"] == ["TRUE", "FALSE"]


def test_a_finding_carries_its_message() -> None:
    text = "ID;RiskClass;Bucket;Qualifier;SubType;Tenor;Sensitivity;Comment\nG1;girr;EUR;C;YIELD;1,5;1;\n"
    result = csv_contract.read_bytes(text.encode(), "Delta")
    messages = {finding.column: finding.message for finding in result.findings}
    assert messages["RiskClass"] == "'girr' is not one of GIRR, CSR_NS, CSR_SEC_NCTP, CSR_SEC_CTP, EQ, COM, FX"
    assert messages["Tenor"].startswith("'1,5' is not a number of the format")
    syntax = csv_contract.read_bytes(b'ID\n"open\n', "RRAO")
    assert syntax.findings[0].message == "A quoted field is not closed"


def test_the_length_of_a_text_is_counted_as_vba_counts_it() -> None:
    # A character outside the basic plane is two UTF-16 code units, as Len counts it in VBA
    assert csv_contract.utf16_length("x" * 499 + "\U0001F600") == 501
    text = "ID;Category;GrossNotional;Comment\nR1;OTHER;1;" + "x" * 499 + "\U0001F600\n"
    result = csv_contract.read_bytes(text.encode(), "RRAO")
    assert [finding.text() for finding in result.findings] == ["CSV-TOO-LONG|2|1|Comment"]


def test_records_above_the_limit_are_counted_but_not_kept() -> None:
    text = "ID;Category;GrossNotional;Comment\n" + "\n" * 1000
    records, count = csv_contract._parse(text, 11)
    assert (len(records), count) == (11, 1001)
    result = csv_contract.read_bytes(text.encode(), "RRAO", max_records=10)
    assert [finding.message for finding in result.findings] == ["The file has 1000 records; the limit is 10"]


def test_an_unknown_kind_is_refused() -> None:
    with pytest.raises(KeyError):
        csv_contract.read_bytes(b"ID\n", "Trades")


def test_a_file_above_the_limit_is_refused_before_it_is_read(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = tmp_path / "big.csv"
    path.write_bytes(b"ID;Category;GrossNotional;Comment\n" + b"R1;OTHER;1;\n" * 10)
    monkeypatch.setitem(csv_contract.FORMAT, "max_bytes", 20)
    monkeypatch.setattr(Path, "read_bytes", lambda self: pytest.fail("the file was read"))
    result = csv_contract.read_file(path, "RRAO")
    assert [finding.text() for finding in result.findings] == ["CSV-TOO-LARGE|0|0|"]
    assert not result.readable


def test_the_command_line_prints_the_findings_of_a_file(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    path = tmp_path / "rrao.csv"
    path.write_text("ID;Category;GrossNotional;Comment\nR1;OTHER;abc;\n", encoding="utf-8")
    assert csv_contract.main(["--read", "RRAO", str(path)]) == 1
    out = capsys.readouterr().out
    assert "CSV-NUMBER|2|1|GrossNotional" in out and "accepted=False readable=True records=1" in out
