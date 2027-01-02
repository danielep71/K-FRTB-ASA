# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Convert a long-format sensitivity file into the input CSV files (#639).

Risk systems often export sensitivities as one row per instrument and risk
factor: the risk class, the bucket, the risk factor, one or two vertices, the
sensitivity type (delta, vega, curvature up or down) and the value. The
workbook reads one row per risk factor, in its own codes, and a CSV file takes
at most 100,000 records. This tool maps each source row with a mapping file,
adds up the rows of the same risk factor and writes the Delta, Vega and
Curvature files of the CSV contract (docs/csv/CSV_CONTRACT.md). A class rule
of the mapping can move a row to another risk class, such as gold booked in
the FX module as XAU to commodity bucket 7 (#704).

Every source row is either aggregated into an output row or listed in
left_out.csv with its line and the reason. The tool reads and writes files
only: it never opens or changes a workbook, and it checks the form of the
files it writes with the reference reader of csv_contract.py. The rules that
need the parameters (a vertex, a sub-type of a risk class) stay with
Validate inputs in the workbook.

    python tools/convert_sensitivities.py SOURCE MAPPING OUTDIR [--book BOOK]

SOURCE is a .csv or .xlsx file, MAPPING a JSON file such as
docs/csv/long_format_mapping.json, OUTDIR a folder that is created or must be
empty. --book names the workbook or template whose CURRENCIES and
CURRENCY_MAP tables on P_General list the codes a GIRR or FX bucket may name;
the template of the repository by default.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import csv_contract

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE_BOOK = ROOT / "src" / "workbook" / "FRTB_Template.xlsx"

CLASSES = ("GIRR", "CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "EQ", "COM", "FX")
SENSITIVITY_TYPES = ("DELTA", "VEGA", "CURVATURE_UP", "CURVATURE_DOWN")
# The columns every mapping names; the others (vertex_1, vertex_2, currency and any name the fields use) are
# optional
REQUIRED_COLUMNS = ("risk_class", "sensitivity_type", "value")
# Risk classes whose delta reads a tenor; GIRR only for YIELD
TENOR_CLASSES = ("CSR_NS", "CSR_SEC_NCTP", "CSR_SEC_CTP", "COM")
CURRENCY_CLASSES = ("GIRR", "FX")
HEADERS = {
    "Delta": ["ID", "RiskClass", "Bucket", "Qualifier", "SubType", "Tenor", "Sensitivity", "Comment"],
    "Vega": ["ID", "RiskClass", "Bucket", "Qualifier", "SubType", "OptionMaturity", "UnderlyingMaturity",
             "Sensitivity", "Comment"],
    "Curvature": ["ID", "RiskClass", "Bucket", "Qualifier", "SubType", "CVR_Up", "CVR_Down",
                  "RefReportingCcy", "Comment"],
}


class MappingError(ValueError):
    """The mapping file is not one the tool can use."""


class RowLeftOut(Exception):
    """A source row the mapping cannot convert; the message is the reason."""


@dataclass
class Result:
    """What a conversion read, wrote and left out."""

    rows_read: int = 0
    rows_used: int = 0
    left_out: list[tuple[int, str]] = field(default_factory=list)
    moved: dict[str, int] = field(default_factory=dict)
    files: dict[str, int] = field(default_factory=dict)
    findings: dict[str, list[str]] = field(default_factory=dict)

    @property
    def accepted(self) -> bool:
        return not any(self.findings.values())


def text(value: object) -> str:
    """A cell as text: a whole number without its decimals, None as blank."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def number_text(value: float) -> str:
    """A number of at most 15 significant digits, as the CSV contract takes it."""
    out = format(value, ".15g")
    return "0" if out == "-0" else out


def vertex(value: object) -> str:
    """A vertex in years as text, blank when the source has none."""
    raw = text(value)
    return number_text(float(raw)) if raw else ""


def load_mapping(path: Path) -> dict[str, Any]:
    """Read and check the mapping file."""
    mapping: dict[str, Any] = json.loads(path.read_text(encoding="utf-8"))
    columns = mapping.get("columns", {})
    missing = [c for c in REQUIRED_COLUMNS if c not in columns]
    if missing:
        raise MappingError(f"columns: missing {missing}")
    for spec in _specs(mapping):
        if "column" in spec and spec["column"] not in columns:
            raise MappingError(f"a field reads the column '{spec['column']}', which is not in columns")
    for name, code in mapping.get("risk_classes", {}).items():
        if code not in CLASSES:
            raise MappingError(f"risk_classes: '{name}' maps to '{code}', not one of {CLASSES}")
    for name, code in mapping.get("sensitivity_types", {}).items():
        if code not in SENSITIVITY_TYPES:
            raise MappingError(f"sensitivity_types: '{name}' maps to '{code}', not one of {SENSITIVITY_TYPES}")
    if not mapping.get("reporting_currency"):
        raise MappingError("reporting_currency is required")
    for code in mapping.get("scale", {}):
        if code not in CLASSES:
            raise MappingError(f"scale: '{code}' is not a risk class")
    for number, rule in enumerate(mapping.get("class_rules", []), start=1):
        _check_class_rule(number, rule)
    return mapping


def _check_class_rule(number: int, rule: dict[str, Any]) -> None:
    """Refuse a class rule the tool cannot apply: two risk classes, two buckets, a tenor that is a number."""
    where = f"class_rules: rule {number}"
    for key in ("risk_class", "bucket", "risk_class_to", "bucket_to"):
        if not str(rule.get(key, "")).strip():
            raise MappingError(f"{where} has no {key}")
    for key in ("risk_class", "risk_class_to"):
        if rule[key] not in CLASSES:
            raise MappingError(f"{where}: {key} '{rule[key]}' is not one of {CLASSES}")
    if rule["risk_class"] == rule["risk_class_to"]:
        raise MappingError(f"{where} keeps the risk class {rule['risk_class']}: use bucket_rules")
    if "tenor_to" in rule:
        try:
            tenor = float(rule["tenor_to"])
        except (TypeError, ValueError):
            raise MappingError(f"{where}: tenor_to '{rule['tenor_to']}' is not a number") from None
        if not math.isfinite(tenor) or tenor < 0:
            raise MappingError(f"{where}: tenor_to '{rule['tenor_to']}' is not a tenor")


def rule_label(rule: dict[str, Any]) -> str:
    """A class rule as the record names it, such as 'FX XAU -> COM 7'."""
    start = f"{rule['risk_class']} {rule['bucket']}"
    if rule.get("qualifier_starts_with"):
        start += f" {rule['qualifier_starts_with']}*"
    return f"{start} -> {rule['risk_class_to']} {rule['bucket_to']}"


def _specs(mapping: dict[str, Any]) -> list[dict[str, Any]]:
    """Every field spec of a mapping."""
    specs = [spec for fields in mapping.get("fields", {}).values() for spec in fields.values()]
    for name in ("girr_inflation", "girr_xccy"):
        if "bucket" in mapping.get(name, {}):
            specs.append(mapping[name]["bucket"])
    if "fx_reference" in mapping:
        specs.append(mapping["fx_reference"])
    return specs


def read_source(path: Path, mapping: dict[str, Any]) -> list[tuple[int, dict[str, object]]]:
    """The records of the source as (line, row by source header); line 1 is the header."""
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl  # noqa: PLC0415 - only for workbook sources

        book = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = book[mapping["sheet"]] if mapping.get("sheet") else book.worksheets[0]
            rows = sheet.iter_rows(values_only=True)
            header = [text(c) for c in next(rows)]
            out: list[tuple[int, dict[str, object]]] = [(n, dict(zip(header, row, strict=False))) for n, row in enumerate(rows, start=2)]
        finally:
            book.close()
    else:
        with path.open(encoding="utf-8-sig", newline="") as fh:
            # strict: an unclosed or stray quote stops the tool instead of swallowing the records after it
            reader = csv.reader(fh, delimiter=mapping.get("delimiter", ";"), strict=True)
            try:
                header = next(reader)
                out = []
                start = reader.line_num + 1  # the physical line a record starts on: a quoted field may span lines
                for row in reader:
                    n, start = start, reader.line_num + 1
                    if len(row) > len(header):
                        raise MappingError(f"the source has {len(row)} fields on line {n}, more than its "
                                           f"{len(header)} columns")
                    out.append((n, dict(zip(header, row, strict=False))))
            except csv.Error as exc:
                raise MappingError(f"the source is not valid CSV near line {reader.line_num}: {exc}") from None
    absent = [h for h in mapping["columns"].values() if h not in header]
    if absent:
        raise MappingError(f"the source has no column {absent}")
    # a row keeps only the last of two columns with the same header: refuse a header the mapping reads twice
    doubled = sorted({h for h in mapping["columns"].values() if header.count(h) > 1})
    if doubled:
        raise MappingError(f"the source has more than one column {doubled}")
    return out


def read_currencies(book_path: Path) -> set[str]:
    """The codes a GIRR or FX bucket may name in a workbook or template: the CURRENCIES table on
    P_General, and the codes its CURRENCY_MAP reads as a currency, such as CNH (#640). A code
    the map gives to a commodity bucket, such as XAU, is not one, even when CURRENCIES lists it:
    the map prevails, and the run skips its GIRR and FX rows."""
    import openpyxl  # noqa: PLC0415

    book = openpyxl.load_workbook(book_path, read_only=True, data_only=True)
    try:
        codes: set[str] = set()
        commodities: set[str] = set()
        table = ""
        for row in book["P_General"].iter_rows(min_col=3, max_col=5, values_only=True):
            cell = text(row[0])
            if cell.startswith("[CURRENCIES]") or cell.startswith("[CURRENCY_MAP]"):
                table = cell[1:cell.index("]")]
                continue
            if not table or cell.startswith("["):
                table = ""
                continue
            # The run reads a code in any letter case, as it reads every text cell
            if table == "CURRENCIES" and len(cell) == 3 and cell.isalpha():
                codes.add(cell.upper())
            elif table == "CURRENCY_MAP" and cell and cell.upper() != "SOURCE CODE":
                if text(row[1]):
                    codes.add(cell.upper())
                elif text(row[2]):
                    commodities.add(cell.upper())
        return codes - commodities
    finally:
        book.close()


class Converter:
    """Maps source rows and adds them up per risk factor."""

    def __init__(self, mapping: dict[str, Any], currencies: set[str]) -> None:
        self.mapping = mapping
        self.currencies = currencies
        self.reporting = mapping["reporting_currency"]
        self.delta: dict[tuple[str, ...], list[float]] = defaultdict(lambda: [0.0, 0])
        self.vega: dict[tuple[str, ...], list[float]] = defaultdict(lambda: [0.0, 0])
        self.curvature: dict[tuple[str, ...], list[float]] = defaultdict(lambda: [0.0, 0.0, 0, 0])
        self.moved: Counter[str] = Counter()

    def column(self, row: dict[str, object], name: str) -> str:
        header = self.mapping["columns"].get(name)
        return text(row.get(header)) if header else ""

    def spec_value(self, row: dict[str, object], spec: dict[str, Any] | None, what: str) -> str:
        """The value a field spec gives: a constant, or a column, a word or the first letters of it, then the
        default when it is blank, else through the map, which leaves the row out when the value is not in it."""
        if not spec:
            return ""
        if "constant" in spec:
            return str(spec["constant"])
        value = self.column(row, spec["column"])
        if "word" in spec:
            words = value.split()
            value = words[spec["word"] - 1] if len(words) >= spec["word"] else ""
        if "first" in spec:
            value = value[: spec["first"]]
        if not value and "default" in spec:
            return str(spec["default"])
        if "map" in spec:
            if value not in spec["map"]:
                raise RowLeftOut(f"no {what} in the mapping for '{value}'")
            value = spec["map"][value]
        return value.upper() if spec.get("upper") else value

    def classify(self, row: dict[str, object]) -> tuple[str, str, float, str, str, str, dict[str, Any] | None]:
        """The sensitivity type, risk class, value, bucket, sub-type and qualifier of a source row, and the class
        rule that moved it to another risk class, if one did."""
        mapping = self.mapping
        kind = mapping["sensitivity_types"].get(self.column(row, "sensitivity_type"))
        if kind is None:
            raise RowLeftOut(f"sensitivity type '{self.column(row, 'sensitivity_type')}' is not in the mapping")
        cls = mapping["risk_classes"].get(self.column(row, "risk_class"))
        if cls is None:
            raise RowLeftOut(f"risk class '{self.column(row, 'risk_class')}' is not in the mapping")
        currency = self.column(row, "currency")
        if "currency" in mapping["columns"] and currency != self.reporting:
            raise RowLeftOut(f"value in '{currency}', not in the reporting currency {self.reporting}")
        raw = self.column(row, "value")
        try:
            # the scale converts delta units only (CRR Article 325r); vega and CVR keep their values
            factor = float(mapping.get("scale", {}).get(cls, 1)) if kind == "DELTA" else 1.0
            value = float(raw) * factor
        except ValueError:
            raise RowLeftOut(f"value '{raw}' is not a number") from None
        if not math.isfinite(value):
            raise RowLeftOut(f"value '{raw}' is not a finite number")
        spec = mapping.get("fields", {}).get(cls, {})
        bucket = self.spec_value(row, spec.get("bucket", {"column": "bucket"}), "bucket")
        sub_type = self.spec_value(row, spec.get("sub_type"), "sub-type")
        qualifier = self.spec_value(row, spec.get("qualifier"), "qualifier")
        if cls == "GIRR" and sub_type in ("INFLATION", "XCCY"):
            special = mapping.get("girr_" + sub_type.lower(), {})
            if "bucket" in special:
                bucket = self.spec_value(row, special["bucket"], "bucket")
            if sub_type == "XCCY" and "basis_over" in special:
                over = special["basis_over"]
                qualifier = over.get("by_bucket", {}).get(bucket, over.get("default", ""))
        moved = None
        for rule in mapping.get("class_rules", []):  # the first rule that matches wins, before the bucket rules
            if (rule["risk_class"] == cls and str(rule["bucket"]) == bucket
                    and qualifier.upper().startswith(str(rule.get("qualifier_starts_with", "")).upper())):
                moved = rule
                cls, bucket = rule["risk_class_to"], str(rule["bucket_to"])
                # the sub-type of the source class means nothing in the new one; the qualifier is kept unless given
                sub_type = str(rule.get("sub_type_to", ""))
                qualifier = str(rule.get("qualifier_to", qualifier))
                break
        for rule in mapping.get("bucket_rules", []):  # the first rule that matches wins
            if (rule["risk_class"] == cls and rule["bucket"] == bucket
                    and qualifier.upper().startswith(rule["qualifier_starts_with"].upper())):
                bucket = rule["bucket_to"]
                break
        if not bucket:
            raise RowLeftOut("no bucket")
        if cls == "FX" and bucket == self.reporting:
            raise RowLeftOut(f"FX bucket is the reporting currency {self.reporting}")
        return kind, cls, value, bucket, sub_type, qualifier, moved

    def add(self, row: dict[str, object]) -> str | None:
        """Add one source row to its risk factor; return the reason when it is left out."""
        try:
            kind, cls, value, bucket, sub_type, qualifier, moved = self.classify(row)
            yield_curve = cls == "GIRR" and sub_type in ("", "YIELD")
            # Only the vertices the risk factor reads are parsed, so a placeholder in an unused one is harmless
            reads_first = kind == "VEGA" or (kind == "DELTA" and (cls in TENOR_CLASSES or yield_curve))
            reads_second = kind == "VEGA" and yield_curve
            if moved and kind == "DELTA" and reads_first and "tenor_to" in moved:
                first = vertex(moved["tenor_to"])  # the tenor the class rule gives, such as 0 for spot
            else:
                first = self.vertex(row, "vertex_1") if reads_first else ""
            second = self.vertex(row, "vertex_2") if reads_second else ""
            if moved and ((reads_first and not first) or (reads_second and not second)):
                needs = "tenor" if kind == "DELTA" else "maturity"
                raise RowLeftOut(f"moved to {cls} {bucket} by a class rule, without the {needs} it reads")
        except RowLeftOut as exc:
            return str(exc)
        unlisted = "1" if cls in CURRENCY_CLASSES and bucket not in self.currencies else ""
        key: tuple[str, ...]
        if kind == "DELTA":
            key = (unlisted, cls, bucket, "" if cls == "FX" else qualifier, sub_type, first)
            self.delta[key][0] += value
            self.delta[key][1] += 1
        elif kind == "VEGA":
            unread = cls == "FX" or yield_curve
            key = (unlisted, cls, bucket, "" if unread else qualifier, sub_type, first, second)
            self.vega[key][0] += value
            self.vega[key][1] += 1
        else:
            key = (unlisted, cls, bucket, "" if cls in CURRENCY_CLASSES else qualifier, sub_type,
                   self.reference_flag(row, cls))
            side = 0 if kind == "CURVATURE_UP" else 1
            self.curvature[key][side] += value
            self.curvature[key][2 + side] += 1
        if moved:
            self.moved[rule_label(moved)] += 1
        return None

    def vertex(self, row: dict[str, object], name: str) -> str:
        """A vertex the risk factor reads, as text; the row is left out when it is not a finite number."""
        raw = self.column(row, name)
        try:
            out = vertex(raw)
        except ValueError:
            raise RowLeftOut(f"{name} '{raw}' is not a number") from None
        if out and not math.isfinite(float(out)):
            raise RowLeftOut(f"{name} '{raw}' is not a finite number")
        return out

    def reference_flag(self, row: dict[str, object], cls: str) -> str:
        """RefReportingCcy of an FX curvature row: TRUE when the currency pair has the reporting currency."""
        reference = self.mapping.get("fx_reference")
        if cls != "FX" or not reference:
            return ""
        legs = self.column(row, reference["column"]).split(reference.get("separator", "/"))
        return "TRUE" if self.reporting in [leg.strip() for leg in legs] else "FALSE"

    def tables(self) -> dict[str, list[list[str]]]:
        """The rows of each output file; the files of unlisted currencies end in _unlisted."""
        out: dict[str, list[list[str]]] = {}
        for name, data, prefix in (("Delta", self.delta, "D"), ("Vega", self.vega, "V"),
                                   ("Curvature", self.curvature, "C")):
            for unlisted in ("", "1"):
                rows: list[list[str]] = []
                for key, totals in sorted(data.items()):
                    if key[0] != unlisted:
                        continue
                    number = f"{prefix}{len(rows) + 1:06d}"
                    if name == "Curvature":
                        up, down, ups, downs = totals
                        note = f"source rows: {int(ups)} up, {int(downs)} down"
                        cls, bucket, qualifier, sub_type, flag = key[1:]
                        rows.append([number, cls, bucket, qualifier, sub_type, number_text(up),
                                     number_text(down), flag, note])
                    else:
                        rows.append([number, *key[1:], number_text(totals[0]),
                                     f"source rows: {int(totals[1])}"])
                out[name + ("_unlisted" if unlisted else "")] = rows
        return out


def convert(source: Path, mapping_path: Path, outdir: Path, book: Path = TEMPLATE_BOOK) -> Result:
    """Convert a source file and write the output files and the record to outdir."""
    mapping = load_mapping(mapping_path)
    records = read_source(source, mapping)
    converter = Converter(mapping, read_currencies(book))
    result = Result(rows_read=len(records))
    for line, row in records:
        if not any(text(v) for v in row.values()):
            result.left_out.append((line, "blank record"))
            continue
        reason = converter.add(row)
        if reason:
            result.left_out.append((line, reason))
        else:
            result.rows_used += 1
    result.moved = dict(converter.moved.most_common())
    outdir.mkdir(parents=True, exist_ok=True)
    contract = csv_contract.load_contract()
    for name, rows in converter.tables().items():
        kind = name.split("_")[0]
        path = outdir / f"{name}.csv"
        if not rows and name.endswith("_unlisted"):
            continue
        with path.open("w", encoding="utf-8", newline="") as fh:
            writer = csv.writer(fh, delimiter=";", lineterminator="\r\n")
            writer.writerow(HEADERS[kind])
            writer.writerows(rows)
        result.files[path.name] = len(rows)
        read = csv_contract.read_file(path, kind, contract)
        result.findings[path.name] = [f.text() for f in read.findings]
    with (outdir / "left_out.csv").open("w", encoding="utf-8", newline="") as fh:
        writer = csv.writer(fh, delimiter=";", lineterminator="\r\n")
        writer.writerow(["Line", "Reason"])
        writer.writerows(result.left_out)
    record = {
        "source": source.name,
        "mapping": mapping_path.name,
        "rows_read": result.rows_read,
        "rows_used": result.rows_used,
        "rows_left_out": len(result.left_out),
        "left_out_by_reason": dict(Counter(reason for _, reason in result.left_out).most_common()),
        "moved_by_rule": result.moved,
        "files": result.files,
        "accepted": result.accepted,
        "findings": {k: v for k, v in result.findings.items() if v},
    }
    (outdir / "conversion_record.json").write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("source", type=Path, help="the long-format file, .csv or .xlsx")
    parser.add_argument("mapping", type=Path, help="the mapping file, JSON")
    parser.add_argument("outdir", type=Path, help="the folder of the output files, new or empty")
    parser.add_argument("--book", type=Path, default=TEMPLATE_BOOK,
                        help="the workbook or template whose CURRENCIES and CURRENCY_MAP tables to read")
    args = parser.parse_args(argv)
    if args.outdir.exists() and any(args.outdir.iterdir()):
        print(f"{args.outdir} is not empty", file=sys.stderr)
        return 2
    try:
        result = convert(args.source, args.mapping, args.outdir, args.book)
    except MappingError as exc:
        print(f"Mapping: {exc}", file=sys.stderr)
        return 2
    print(f"rows read {result.rows_read}, used {result.rows_used}, left out {len(result.left_out)}")
    for label, count in result.moved.items():
        print(f"moved by the class rule {label}: {count} rows")
    for name, count in result.files.items():
        print(f"{name}: {count} records")
    for name, findings in result.findings.items():
        for finding in findings:
            print(f"{name}: {finding}")
    print(f"accepted={result.accepted}")
    return 0 if result.accepted else 1


if __name__ == "__main__":
    sys.exit(main())
