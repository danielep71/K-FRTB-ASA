# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Run the SBM validation portfolios of the EBA benchmarking ITS through the workbook (#657).

Annex 10 of the EBA implementing technical standards on supervisory
benchmarking (sheet "ANNEX X - SBM Validation Portfolios") defines instruments
as sensitivities and curvature risk positions, with their risk factor and
bucket, and portfolios as sets of instruments. Banks report the SBM own funds
requirement of each portfolio, assuming the amounts are in their reporting
currency, and the EBA publishes the distribution of the results per portfolio,
risk class and component in its report on the market risk benchmarking
exercise (EBA/REP/2026/14 for the 2025 exercise, high correlation scenario).

This tool reads local copies of the annex and of the report: none of their
data is committed. It translates every portfolio into the input sheets, runs
it through the reference (and, with --vba, through the VBA engine in
LibreOffice, which must agree with the reference), and compares the result
with the published distribution. A distribution is not an expected value, so
the comparison is a status, never a pass:

    AT_MEDIAN      equal to the median at the published rounding
    IN_IQR         between the 25th and the 75th percentile
    IN_RANGE       between the minimum and the maximum
    OUTSIDE        outside the published range: to investigate
    INCOMPLETE     a row of the portfolio was left out or rejected
    NOT_PUBLISHED  the report gives no distribution for it

    python tools/eba_validation_portfolios.py ANNEX.xlsx REPORT.pdf OUT_DIR [--vba]
        [--fx-rw-pair CCY=WEIGHT ...]

REPORT may be the PDF (read with pdftotext -layout) or that text. OUT_DIR
receives results.csv (with the published statistics equal to each result, since
a result off the median may still be the value of some banks), left_out.csv and
run.json. --fx-rw-pair adds a risk
weight for a currency against the reporting currency, as the FX_RW_PAIRS table
would, to show the effect of a parameter of the exercise date on the
reference; it never changes the VBA run.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import shutil
import subprocess
import sys
from collections import defaultdict
from collections.abc import Iterable, Iterator, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "tests"))

import frtb_reference as ref  # noqa: E402

TEMPLATE = REPO_ROOT / "src" / "workbook" / "FRTB_Template.xlsx"
FIRST_COL = 3  # input tables start in column C
FIRST_DATA_ROW = 6  # header in row 5
INPUT_SHEETS = {"delta": "In_Delta", "vega": "In_Vega", "curvature": "In_Curvature",
                "drc": "In_DRC", "drc_sec": "In_DRC_SEC", "rrao": "In_RRAO"}

# The files read so far, by SHA-256: another version is read, but run.json says it is unknown
KNOWN_FILES = {
    "c6c267e5e29bb4e95e1f3ae67a85e5500d744a4a1d114676bf7283ab0588f495":
        "Annex 10 of the benchmarking ITS for the 2025 exercise",
    "1a5097bdbeb2f3c9556b357fa054b76ce7889219ce057cc781fef34d997b37e4":
        "Annex 10 of the benchmarking ITS for the 2026 exercise",
}

# The risk classes and components of the annex and of the report, in the codes of the workbook
CLASSES = {"GIRR": "GIRR", "CSR_NON_SEC": "CSR_NS", "EQ": "EQ", "CM": "COM", "FX": "FX"}
COMPONENTS = ("DELTA", "VEGA", "CURVATURE")
REPORT_COMPONENTS = {"Delta risk": "DELTA", "Vega risk": "VEGA", "Curvature risk": "CURVATURE"}
# Covered bonds: bucket 10 of the annex with its credit quality, the sub-buckets of the workbook
BUCKET_10 = {"CQS 1": "10A", "CQS 2": "10B", "CQS 3": "10B"}
ROUNDING = 0.5  # the report gives whole amounts


@dataclass(frozen=True)
class Instrument:
    """One row of the instruments sheet: an instrument has one row, or two for curvature."""

    name: str
    risk_factor: str
    bucket: str
    identifier: str
    identifier2: str
    credit_quality: str
    sensitivity: float


@dataclass(frozen=True)
class Portfolio:
    name: str
    risk_class: str
    component: str  # DELTA, VEGA, CURVATURE or ALL
    instruments: tuple[str, ...]


@dataclass
class Annex:
    instruments: dict[str, list[Instrument]]
    portfolios: list[Portfolio]


@dataclass(frozen=True)
class Published:
    """A row of the report: the distribution of the banks' results."""

    minimum: float
    p5: float
    p10: float
    p25: float
    median: float
    p75: float
    p90: float
    p95: float
    maximum: float
    observations: int

    def matches(self, value: float) -> str:
        """The statistics equal to value at the published rounding, such as "min p25"."""
        named = (("min", self.minimum), ("p5", self.p5), ("p10", self.p10), ("p25", self.p25),
                 ("median", self.median), ("p75", self.p75), ("p90", self.p90), ("p95", self.p95),
                 ("max", self.maximum))
        return " ".join(name for name, stat in named if abs(value - stat) <= ROUNDING)


@dataclass
class Translation:
    inputs: dict[str, list[list[Any]]] = field(default_factory=lambda: {sheet: [] for sheet in INPUT_SHEETS})
    left_out: list[tuple[str, str, str]] = field(default_factory=list)  # (instrument, risk factor, reason)


# ---------------------------------------------------------------------------
# Reading the annex and the report
# ---------------------------------------------------------------------------
def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _rows(ws: Any) -> Iterator[list[Any]]:
    """The rows of a sheet without the empty cells around them (the annex starts in column B)."""
    for raw in ws.iter_rows(values_only=True):
        row = list(raw)
        while row and row[0] is None:
            row.pop(0)
        while row and row[-1] is None:
            row.pop()
        if row:
            yield row


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def read_annex(path: Path) -> Annex:
    wb = openpyxl.load_workbook(path, data_only=True)
    instruments: dict[str, list[Instrument]] = defaultdict(list)
    for row in _rows(wb["Instruments"]):
        if not _text(row[0]).startswith("S_"):
            continue
        row = (row + [None] * 7)[:7]
        instruments[_text(row[0])].append(Instrument(
            _text(row[0]), _text(row[1]), _text(row[2]), _text(row[3]), _text(row[4]), _text(row[5]),
            float(row[6])))
    portfolios = []
    for row in _rows(wb["Portfolios"]):
        if _text(row[0]) in ("", "Portfolio") or len(row) < 4:
            continue
        # The 2025 annex lists a curvature instrument once per row: each instrument counts once
        names = tuple(dict.fromkeys(_text(row[3]).split()))
        portfolios.append(Portfolio(_text(row[0]), _text(row[1]), _text(row[2]), names))
    return Annex(dict(instruments), portfolios)


def report_text(path: Path) -> str:
    """The text of the report: the file itself, or pdftotext -layout of a PDF."""
    if path.suffix.lower() != ".pdf":
        return path.read_text(encoding="utf-8")
    pdftotext = shutil.which("pdftotext")
    if not pdftotext:
        raise RuntimeError("pdftotext not found: pass the text of the report instead")
    done = subprocess.run([pdftotext, "-layout", str(path), "-"], check=True, capture_output=True)
    return done.stdout.decode("utf-8")


_ROW = re.compile(r"^C 120\.02\s+\S\s+([A-Z]\d{3}(?:\(\S+\))?)\s+.*?\s{2,}(Delta risk|Vega risk|Curvature risk)\s+"
                  r"High correlation scenario\s+(.*)$")


def _amount(token: str) -> float:
    return float(token.replace(",", ""))


def read_report(text: str) -> dict[tuple[str, str], Published]:
    """The distributions of the SBM validation tables, by (portfolio, component).

    A row reads: min, max, average, standard deviation, MAD, the coefficient of variation
    (blank when the average is 0), the number of observations and the 5th to 95th
    percentiles. The tables of the 2024 exercise, printed below some 2025 tables, number
    their portfolios without the letter, so they do not match.
    """
    out: dict[tuple[str, str], Published] = {}
    for line in text.splitlines():
        m = _ROW.match(line)
        if not m:
            continue
        portfolio, component, rest = m.group(1), REPORT_COMPONENTS[m.group(2)], m.group(3).split()
        if len(rest) < 12:
            continue
        i = 5 + (1 if rest[5].endswith("%") else 0)
        count = int(rest[i])
        p5, p10, p25, p50, p75, p90, p95 = (_amount(t) for t in rest[i + 1:i + 8])
        out.setdefault((portfolio, component), Published(
            _amount(rest[0]), p5, p10, p25, p50, p75, p90, p95, _amount(rest[1]), count))
    return out


# ---------------------------------------------------------------------------
# Translation into the input sheets
# ---------------------------------------------------------------------------
def _tenor(token: str) -> float:
    return float(token)


def _csr_bucket(instrument: Instrument) -> str:
    if instrument.bucket == "10":
        return BUCKET_10.get(instrument.credit_quality, "10")
    return instrument.bucket


def _girr(i: Instrument, parts: list[str]) -> tuple[str, list[Any]] | str:
    kind = parts[1]
    if kind == "D":
        if parts[2] == "INF":
            return "delta", ["GIRR", i.bucket, i.identifier or "INFLATION", "INFLATION", 0, i.sensitivity]
        if parts[2] == "CRO":
            return "delta", ["GIRR", i.bucket, parts[3], "XCCY", 0, i.sensitivity]
        return "delta", ["GIRR", i.bucket, i.identifier or "CURVE", "YIELD", _tenor(parts[2]), i.sensitivity]
    if kind == "V":
        option = _tenor(parts[2])
        if parts[3] == "INF":
            return "vega", ["GIRR", i.bucket, "INFLATION", "INFLATION", option, None, i.sensitivity]
        if parts[3] == "CRO":
            return "vega", ["GIRR", i.bucket, parts[4], "XCCY", option, None, i.sensitivity]
        return "vega", ["GIRR", i.bucket, None, None, option, _tenor(parts[3]), i.sensitivity]
    return f"unknown GIRR risk factor {i.risk_factor}"


def _curvature(i: Instrument) -> tuple[str, list[Any]] | str:
    rc, _, direction = i.risk_factor.rpartition("_")
    side = "UP" if direction == "CU" else "DOWN"
    rows = {
        "GIRR": ["GIRR", i.bucket, None, None],
        "CSR_NON_SEC": ["CSR_NS", _csr_bucket(i), i.identifier, None],
        "EQ": ["EQ", i.bucket, i.identifier, None],
        "CM": ["COM", i.bucket, i.identifier, None],
        "FX": ["FX", i.bucket, i.bucket, None],
    }
    if rc not in rows:
        return f"unknown curvature risk factor {i.risk_factor}"
    return "curvature", [*rows[rc], side]


def _csr(i: Instrument, parts: list[str]) -> tuple[str, list[Any]] | str:
    if parts[3] == "V":
        return "vega", ["CSR_NS", _csr_bucket(i), i.identifier, None, _tenor(parts[4]), None, i.sensitivity]
    sub = {"CDS": "CDS", "DEBT": "BOND"}.get(parts[5] if len(parts) > 5 else "")
    if sub is None:
        return f"unknown CSR basis in {i.risk_factor}"
    return "delta", ["CSR_NS", _csr_bucket(i), i.identifier, sub, _tenor(parts[4]), i.sensitivity]


def _eq(i: Instrument, parts: list[str]) -> tuple[str, list[Any]] | str:
    if parts[1] == "D":
        return "delta", ["EQ", i.bucket, i.identifier, parts[2], None, i.sensitivity]
    return "vega", ["EQ", i.bucket, i.identifier, None, _tenor(parts[2]), None, i.sensitivity]


def _cm(i: Instrument, parts: list[str]) -> tuple[str, list[Any]] | str:
    if parts[1] == "D":
        return "delta", ["COM", i.bucket, i.identifier, i.identifier2 or None, _tenor(parts[2]), i.sensitivity]
    return "vega", ["COM", i.bucket, i.identifier, None, _tenor(parts[2]), None, i.sensitivity]


def _fx(i: Instrument, parts: list[str], reporting_ccy: str) -> tuple[str, list[Any]] | str:
    if parts[1] == "D":
        return "delta", ["FX", i.bucket, i.bucket, None, None, i.sensitivity]
    # The workbook takes an FX vega risk factor per currency against the reporting currency
    pair = i.bucket.split("_")
    if len(pair) != 2 or reporting_ccy not in pair:
        return f"FX vega of the pair {i.bucket}, which does not include the reporting currency"
    other = pair[1] if pair[0] == reporting_ccy else pair[0]
    return "vega", ["FX", other, other, None, _tenor(parts[2]), None, i.sensitivity]


def translate_row(i: Instrument, reporting_ccy: str = "EUR") -> tuple[str, list[Any]] | str:
    """The sheet and row (without the ID) of an instrument row, or the reason it is left out.

    A curvature row gives ("curvature", [class, bucket, qualifier, sub-type, "UP" or "DOWN"]);
    translate() adds the two rows of an instrument into one curvature row.
    """
    rf = i.risk_factor
    parts = rf.split("_")
    if parts[-1] in ("CU", "CD"):
        return _curvature(i)
    if parts[0] == "GIRR" and len(parts) > 2:
        return _girr(i, parts)
    if rf.startswith(("CSR_NON_SEC_D_", "CSR_NON_SEC_V_")):
        return _csr(i, parts)
    if parts[0] == "EQ" and len(parts) > 2 and parts[1] in ("D", "V"):
        return _eq(i, parts)
    if parts[0] == "CM" and len(parts) > 2 and parts[1] in ("D", "V"):
        return _cm(i, parts)
    if rf == "FX_D" or (rf.startswith("FX_V_") and len(parts) > 2):
        return _fx(i, parts, reporting_ccy)
    return f"unknown risk factor {rf}"


def translate(annex: Annex, portfolio: Portfolio, reporting_ccy: str = "EUR") -> Translation:
    """The input rows of a portfolio and the instrument rows left out, with the reason."""
    out = Translation()
    curvature: dict[tuple[Any, ...], list[Any]] = {}
    for name in portfolio.instruments:
        rows = annex.instruments.get(name)
        if not rows:
            out.left_out.append((name, "", "instrument not in the annex"))
            continue
        for k, instrument in enumerate(rows, start=1):
            result = translate_row(instrument, reporting_ccy)
            if isinstance(result, str):
                out.left_out.append((name, instrument.risk_factor, result))
                continue
            sheet, row = result
            if sheet == "curvature":
                key = (name, *row[:4])
                cvr = curvature.setdefault(key, [f"{name}{len(curvature) + 1}", *row[:4], 0.0, 0.0, None])
                cvr[5 if row[4] == "UP" else 6] += instrument.sensitivity
            else:
                out.inputs[sheet].append([f"{name}{k}", *row])
    out.inputs["curvature"] = list(curvature.values())
    return out


# ---------------------------------------------------------------------------
# Comparison
# ---------------------------------------------------------------------------
def classify(value: float | None, published: Published | None, incomplete: bool) -> str:
    if published is None:
        return "NOT_PUBLISHED"
    if incomplete or value is None:
        return "INCOMPLETE"
    if abs(value - published.median) <= ROUNDING:
        return "AT_MEDIAN"
    if published.p25 - ROUNDING <= value <= published.p75 + ROUNDING:
        return "IN_IQR"
    if published.minimum - ROUNDING <= value <= published.maximum + ROUNDING:
        return "IN_RANGE"
    return "OUTSIDE"


def agrees(engine: object, reference: float | None) -> bool:
    """Whether the engine's capital is the reference's, to the tolerance of the reconciliation."""
    if not isinstance(engine, float) or reference is None:
        return False
    return abs(engine - reference) <= 1e-6 * max(1.0, abs(reference))


def components(portfolio: Portfolio) -> tuple[str, ...]:
    return COMPONENTS if portfolio.component == "ALL" else (portfolio.component,)


def write_inputs(wb: Any, inputs: dict[str, list[list[Any]]]) -> None:
    """Empty every input sheet of wb and write the rows."""
    for key, sheet in INPUT_SHEETS.items():
        ws = wb[sheet]
        if ws.max_row >= FIRST_DATA_ROW:
            ws.delete_rows(FIRST_DATA_ROW, ws.max_row - FIRST_DATA_ROW + 1)
        for r, values in enumerate(inputs.get(key, []), start=FIRST_DATA_ROW):
            for c, value in enumerate(values, start=FIRST_COL):
                ws.cell(r, c).value = value


def _vba_capital(paths: Sequence[Path], work: Path) -> list[dict[tuple[str, str, str], float] | str]:
    """Run the engine in LibreOffice on each input workbook: the capital by (class, component,
    scenario), or the errors of the run."""
    import lo_runner  # noqa: PLC0415 - only with --vba

    jobs = [(work / f"{path.stem}-out.xlsx", ["M_Main.RunFRTB_Silent"], path) for path in paths]
    errors = lo_runner.run_many(jobs)
    out: list[dict[tuple[str, str, str], float] | str] = []
    for (output, _macros, _source), err in zip(jobs, errors):
        if err:
            out.append("; ".join(err))
            continue
        ws = openpyxl.load_workbook(output, data_only=True)["Out_RiskClass"]
        rows: list[tuple[Any, ...]] = list(ws.iter_rows(min_row=FIRST_DATA_ROW, min_col=FIRST_COL,
                                                        max_col=FIRST_COL + 3, values_only=True))
        out.append({(str(r[0]), str(r[1]), str(r[2])): float(r[3]) for r in rows if r[0]})
    return out


def run(annex: Annex, published: dict[tuple[str, str], Published], out_dir: Path, vba: bool = False,
        fx_rw_pairs: Iterable[tuple[str, float]] = (), template: Path = TEMPLATE) -> list[dict[str, Any]]:
    """Run every portfolio and write results.csv and left_out.csv into out_dir."""
    book = openpyxl.load_workbook(template, data_only=True)
    params = ref.params_from_workbook(book)
    for ccy, weight in fx_rw_pairs:
        params.fx_rw_pairs[ref.ccy_pair(ccy, params.reporting_ccy)] = ("RW", weight)
    translations = [translate(annex, portfolio, params.reporting_ccy) for portfolio in annex.portfolios]
    out_dir.mkdir(parents=True, exist_ok=True)
    engine: list[dict[tuple[str, str, str], float] | str] = []
    if vba:
        work = out_dir / "vba"
        work.mkdir(exist_ok=True)
        base = work / "base.xlsx"
        import lo_runner  # noqa: PLC0415 - only with --vba

        errors = lo_runner.run(base, ["M_Setup.BuildWorkbook"])
        if errors:
            raise RuntimeError(f"the workbook did not build: {errors}")
        paths = []
        for k, translation in enumerate(translations, start=1):
            wb = openpyxl.load_workbook(base)
            write_inputs(wb, translation.inputs)
            path = work / f"portfolio-{k:03d}.xlsx"  # a name such as N104(CRR2/DA) is no file name
            wb.save(path)
            paths.append(path)
        engine = _vba_capital(paths, work)
    results = []
    left_rows = []
    for k, (portfolio, translation) in enumerate(zip(annex.portfolios, translations)):
        res = ref.run(params, translation.inputs)
        rejected = int(res["completeness"]["REJECTED_ROWS"])
        rc = CLASSES.get(portfolio.risk_class)
        for name, risk_factor, reason in translation.left_out:
            left_rows.append([portfolio.name, name, risk_factor, reason])
        for component in components(portfolio):
            value = float(res["capital"][(rc, component, "HIGH")]) if rc else None
            pub = published.get((portfolio.name, component))
            row: dict[str, Any] = {
                "portfolio": portfolio.name, "risk_class": portfolio.risk_class, "component": component,
                "reference": value, "left_out": len(translation.left_out), "rejected": rejected,
                "status": classify(value, pub, bool(translation.left_out or rejected)),
            }
            if vba and rc:
                cell = engine[k]
                row["vba"] = cell if isinstance(cell, str) else cell.get((rc, component, "HIGH"))
                row["vba_agrees"] = agrees(row["vba"], value)
            if pub is not None:
                row.update({"min": pub.minimum, "p25": pub.p25, "median": pub.median, "p75": pub.p75,
                            "max": pub.maximum, "observations": pub.observations,
                            "matches": pub.matches(value) if value is not None else ""})
            results.append(row)
    columns = ["portfolio", "risk_class", "component", "reference"] + (["vba", "vba_agrees"] if vba else []) + [
        "status", "matches", "left_out", "rejected", "min", "p25", "median", "p75", "max", "observations"]
    with (out_dir / "results.csv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(results)
    with (out_dir / "left_out.csv").open("w", newline="", encoding="utf-8") as handle:
        writer_rows = csv.writer(handle)
        writer_rows.writerow(["portfolio", "instrument", "risk_factor", "reason"])
        writer_rows.writerows(left_rows)
    return results


def summary(results: Sequence[dict[str, Any]]) -> dict[str, dict[str, int]]:
    """The count of each status by risk class."""
    out: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for row in results:
        out[row["risk_class"]][row["status"]] += 1
    return {rc: dict(counts) for rc, counts in out.items()}


def _pair(text: str) -> tuple[str, float]:
    ccy, _, weight = text.partition("=")
    if not ccy or not weight:
        raise argparse.ArgumentTypeError("expected CCY=WEIGHT, such as BGN=0.05")
    return ccy.strip().upper(), float(weight)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument("annex", type=Path, help="Annex 10 of the benchmarking ITS (.xlsx)")
    parser.add_argument("report", type=Path, help="the EBA report: the PDF or its pdftotext -layout text")
    parser.add_argument("out_dir", type=Path, help="the folder for results.csv, left_out.csv and run.json")
    parser.add_argument("--vba", action="store_true", help="also run the VBA engine in LibreOffice")
    parser.add_argument("--fx-rw-pair", type=_pair, action="append", default=[], metavar="CCY=WEIGHT",
                        help="a risk weight of a currency against the reporting currency, for the reference only")
    args = parser.parse_args(argv)
    annex = read_annex(args.annex)
    published = read_report(report_text(args.report))
    results = run(annex, published, args.out_dir, args.vba, args.fx_rw_pair)
    info = {
        "annex": {"file": args.annex.name, "sha256": sha256(args.annex),
                  "known_as": KNOWN_FILES.get(sha256(args.annex), "unknown version")},
        "report": {"file": args.report.name, "sha256": sha256(args.report)},
        "portfolios": len(annex.portfolios), "published_rows": len(published),
        "fx_rw_pairs": dict(args.fx_rw_pair), "vba": args.vba, "summary": summary(results),
    }
    if args.vba:
        info["vba_disagreements"] = [f"{r['portfolio']}/{r['component']}" for r in results
                                     if "vba" in r and not r["vba_agrees"]]
    (args.out_dir / "run.json").write_text(json.dumps(info, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(info["summary"], indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
