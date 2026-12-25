# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the default risk charge for non-securitizations (EU CRR3).

The module reads a benchmark case (``drc.csv``, the ``settings`` rows of
``params.csv`` and the rejected DRC row IDs of ``manifest.json``) and
computes, per obligor, the net long and net short jump-to-default (JTD)
amounts and the default risk weight, per bucket the weighted sums, the hedge
benefit ratio and the bucket charge, and the total charge for
non-securitizations.

Every rule below is taken from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) as inserted by Regulation (EU) 2019/876:
  Article 325v(1) (long and short exposures, gross and net JTD, LGD, default
  risk weight), Article 325w (gross JTD amounts and LGD by seniority),
  Article 325x(1) to (4) (offsetting, maturity scaling, cash equity
  maturity) and Article 325y(1) to (5) (Table 2 of default risk weights, the
  0 % weight, the three buckets, the hedge benefit ratio WtS, the bucket
  charge and the simple sum);
* Delegated Regulation (EU) 2022/2257: Article 1(1) (P&L = V_A - V_notional
  for Article 325w(1), (2) and (5)), Article 1(2) and (3) (Adjustment =
  -V_F, zero for a cash instrument, so no adjustment term is computed here)
  and Article 3(2) (the notional of an equity instrument that is not a cash
  equity is zero, so a cash equity carries a notional for Article 325w(5));
* Regulation (EU) 2024/1623 (CRR3) leaves Articles 325w and 325x(1) to (4)
  and 325y(1) to (5) unchanged. It adds Article 325v(3) (look-through of
  credit and equity derivatives, not reachable with these inputs), Article
  325x(5) (a derivative hedged with its cash underlying that can be closed out
  at the first expiry has a zero net JTD; the input has no field for it, so it
  is not modeled) and Article 325y(6) (the credit quality category is the one
  the exposure would have under the standardised approach for credit risk);
* Delegated Regulation (EU) 2026/1221, Article 495q: until 31 December 2029,
  by way of derogation from Article 325x(4), a cash equity that hedges a
  derivative may take the maturity of that derivative (point (a)); the
  setting ``drc_equity_any_maturity`` switches it on. Point (b) (three months
  for equity derivatives) concerns derivatives, which the input does not
  describe.

Interpretation choices, where the text leaves room:

* Gross JTD (Article 325w(1), (2) and (5) with 2022/2257 Article 1(1)):
  JTD = LGD * N + (MV - N), floored at zero for a long and capped at zero for
  a short, where N is the ``notional`` and MV the ``market_value`` column,
  both signed (negative for a short, as Article 325w(2) requires of
  V_notional). A row is long when its notional is positive, or zero with a
  market value of zero or more. For an equity (Article 325w(5)) the column
  ``notional`` is read as V: the P&L term of 2022/2257 subtracts V_notional,
  and reading V and V_notional as the same amount keeps the formula of
  paragraph 5 the one of paragraph 1, so that a cash equity whose notional
  equals its market value has JTD = LGD * MV.
* LGD (Article 325w(3) and (6)): COVERED 25 %, SENIOR 75 %, NON_SENIOR
  100 %, EQUITY 100 %. A number in the ``lgd`` column replaces the LGD of
  the seniority in the same formula. The text has no such override for debt
  or equity; it is read as an LGD the institution estimates for an exposure
  of Article 325w(7), whose pay-off is not tied to the LGD of the seniority.
  The seniority of the row still decides the offsetting of Article 325x(1).
* Offsetting (Article 325x(1)): only within one obligor, and a short offsets
  a long of the same or a higher seniority. The seniority order is COVERED >
  SENIOR > NON_SENIOR > EQUITY: a covered bond (Article 129) is a senior
  claim with a priority claim on the cover pool. The offset is the largest the
  condition allows: shorts are taken from the most senior level down, each
  against the longs of its level or above still unused. The sets of longs a
  short may offset are nested, so this order offsets the most.
* Maturity scaling (Article 325x(2) and (3)): every gross JTD is scaled by
  min(max(M, 0.25), 1) before the offsetting. Paragraph 2(b) scales an
  offsetting exposure "by the ratio of the exposure's maturity relative to one
  year" without repeating the three-month floor of paragraph 3; the floor is
  applied in both, because an exposure may be partly offset and partly not,
  and the scale must be known before the offset is.
* A row without a maturity counts as one year: the scaling of Article
  325x(2) and (3) applies to exposures "with a maturity of less than one
  year", and an undated instrument has none.
* Cash equity (Article 325x(4)): a maturity of three months or of one year,
  at the institution's discretion. A blank maturity is one year; a maturity
  that the floor and cap turn into neither three months nor one year is an
  input error (``ValueError``) unless ``drc_equity_any_maturity`` is TRUE, in
  which case Article 495q(a) lets the cash equity take the maturity of the
  derivative it hedges and the floor and cap of Article 325x(3) apply. A
  maturity below three months is floored to three months first and is
  accepted.
* Risk weight (Article 325y(1), (2) and (6); Article 325v(1)(f)): Table 2,
  CQS1 0.5 %, CQS2 3 %, CQS3 6 %, CQS4 15 %, CQS5 30 %, CQS6 50 %, unrated
  15 %, defaulted 100 %, and 0 % for an exposure with a 0 % weight under the
  standardised approach for credit risk (``ZERO_RW``). Article 325v(1)(f)
  defines the default risk weight as the probability of default of the
  obligor "according to the creditworthiness of that obligor", and Article
  325y(1) weights the net JTD, which is an obligor amount (Article
  325v(1)(d)): one weight per obligor. Where the rows of an obligor carry
  several credit qualities, the text gives no rule to choose; the highest
  weight is used, the first in row order on a tie, as the prudent choice
  consistent with one probability of default per obligor.
* Buckets (Article 325y(3)): CORP, SOV and LGM; an obligor belongs to one
  bucket, and an obligor with rows in two buckets is an input error.
* Bucket charge (Article 325y(4)): DRC_b = max(sum RW * net long - WtS *
  sum RW * |net short|, 0) with WtS = sum net long / (sum net long + sum
  |net short|) on the unweighted net JTD of every obligor of the bucket, the
  0 % weighted ones included. Where both sums are zero the WtS is reported
  as 0 (the charge is zero whatever it is).
* Total (Article 325y(5)): the simple sum of the bucket charges.

Obligor names are compared without case and reported as first written.
"""

from __future__ import annotations

import csv
import json
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

# Article 325w(3) and (6): LGD by seniority.
SENIORITY_LGD: Mapping[str, float] = {
    "COVERED": 0.25,  # Article 325w(3)(c): covered bonds of Article 129
    "SENIOR": 0.75,  # Article 325w(3)(b)
    "NON_SENIOR": 1.0,  # Article 325w(3)(a)
    "EQUITY": 1.0,  # Article 325w(6)
}

# Article 325x(1): a short offsets a long of the same or a higher seniority.
SENIORITY_RANK: Mapping[str, int] = {"COVERED": 3, "SENIOR": 2, "NON_SENIOR": 1, "EQUITY": 0}

# Article 325y(1), Table 2, and Article 325y(2) for the 0 % weight.
RISK_WEIGHTS: Mapping[str, float] = {
    "CQS1": 0.005,
    "CQS2": 0.03,
    "CQS3": 0.06,
    "CQS4": 0.15,
    "CQS5": 0.30,
    "CQS6": 0.50,
    "UNRATED": 0.15,
    "DEFAULTED": 1.0,
    "ZERO_RW": 0.0,
}

# Article 325y(3): corporates, sovereigns, local governments/municipalities.
BUCKETS: tuple[str, ...] = ("CORP", "SOV", "LGM")

# Article 325x(3): floor of three months; the scaling stops at one year.
MIN_MATURITY = 0.25
MAX_MATURITY = 1.0


@dataclass(frozen=True)
class DrcSettings:
    """The settings that reach the non-securitization DRC."""

    equity_any_maturity: bool = False  # Delegated Regulation (EU) 2026/1221, Article 495q(a)


@dataclass(frozen=True)
class DrcRow:
    """One row of drc.csv."""

    id: str
    obligor: str
    bucket: str
    credit_quality: str
    seniority: str
    notional: float
    market_value: float
    maturity: float | None = None
    lgd: float | None = None


@dataclass(frozen=True)
class ObligorResult:
    """Net JTD amounts and risk weight of one obligor."""

    bucket: str
    obligor: str
    credit_quality: str
    risk_weight: float
    net_long: float
    net_short: float  # a positive amount


@dataclass(frozen=True)
class BucketResult:
    """Aggregation of Article 325y(4) for one bucket."""

    bucket: str
    net_long: float
    net_short: float
    hbr: float
    weighted_long: float
    weighted_short: float
    charge: float


@dataclass(frozen=True)
class DrcResult:
    """The full non-securitization DRC of a case."""

    obligors: list[ObligorResult]
    buckets: list[BucketResult]
    total: float


# --------------------------------------------------------------------------
# Gross JTD (Article 325w, Delegated Regulation (EU) 2022/2257)
# --------------------------------------------------------------------------


def is_long(row: DrcRow) -> bool:
    """Article 325v(1)(a) and (b): the sign of the notional, else of the market value."""
    if row.notional != 0.0:
        return row.notional > 0.0
    return row.market_value >= 0.0


def lgd_of(row: DrcRow) -> float:
    """Article 325w(3) and (6), replaced by the row's own LGD where it has one (Article 325w(7))."""
    if row.lgd is not None:
        return row.lgd
    return SENIORITY_LGD[row.seniority]


def gross_jtd(row: DrcRow) -> float:
    """Signed gross JTD: positive for a long, negative for a short.

    Article 325w(1): JTD_long = max(LGD * V_notional + P&L_long; 0);
    Article 325w(2): JTD_short = min(LGD * V_notional + P&L_short; 0) with a
    negative V_notional; Article 325w(5) for equity with V in place of
    V_notional; Delegated Regulation (EU) 2022/2257, Article 1(1):
    P&L = V_A - V_notional; Article 1(2) and (3): Adjustment = -V_F, which is
    zero for a cash instrument.
    """
    amount = lgd_of(row) * row.notional + (row.market_value - row.notional)
    if is_long(row):
        return max(amount, 0.0)
    return min(amount, 0.0)


# --------------------------------------------------------------------------
# Maturity (Article 325x(2) to (4), Article 495q)
# --------------------------------------------------------------------------


def effective_maturity(row: DrcRow, settings: DrcSettings) -> float:
    """The maturity, in years, used for the scaling of Article 325x(2) and (3).

    A blank maturity is one year (no maturity below one year). For a cash
    equity, Article 325x(4) allows three months or one year only, unless the
    derogation of Article 495q(a) is switched on.
    """
    if row.maturity is None:
        return MAX_MATURITY
    maturity = min(max(row.maturity, MIN_MATURITY), MAX_MATURITY)
    if row.seniority == "EQUITY" and not settings.equity_any_maturity:
        if maturity not in (MIN_MATURITY, MAX_MATURITY):
            raise ValueError(
                f"row {row.id}: a cash equity takes a maturity of three months or one year "
                f"(CRR Article 325x(4)); got {row.maturity}"
            )
    return maturity


def scaled_jtd(row: DrcRow, settings: DrcSettings) -> float:
    """Article 325x(2)(b) and (3): the gross JTD times min(max(M, 3 months), 1 year) / 1 year."""
    return gross_jtd(row) * effective_maturity(row, settings) / MAX_MATURITY


# --------------------------------------------------------------------------
# Net JTD (Article 325x(1)) and risk weight (Article 325y(1), (2), (6))
# --------------------------------------------------------------------------


def net_jtd(amounts: Iterable[tuple[str, float]]) -> tuple[float, float]:
    """Net long and net short (a positive amount) of one obligor.

    ``amounts`` holds (seniority, scaled signed JTD) pairs. Article 325x(1):
    a short offsets only a long of the same or a higher seniority. Walking the
    seniorities from the most senior down, the longs met so far are the ones a
    short of the current level may offset.
    """
    longs: dict[int, float] = {}
    shorts: dict[int, float] = {}
    for seniority, amount in amounts:
        rank = SENIORITY_RANK[seniority]
        if amount >= 0.0:
            longs[rank] = longs.get(rank, 0.0) + amount
        else:
            shorts[rank] = shorts.get(rank, 0.0) - amount
    available = 0.0
    unmatched_short = 0.0
    for rank in sorted(set(longs) | set(shorts), reverse=True):
        available += longs.get(rank, 0.0)
        short = shorts.get(rank, 0.0)
        offset = min(available, short)
        available -= offset
        unmatched_short += short - offset
    return available, unmatched_short


def obligor_quality(qualities: Sequence[str]) -> str:
    """One credit quality per obligor: the highest risk weight, the first on a tie (Article 325v(1)(f))."""
    chosen = qualities[0]
    for quality in qualities[1:]:
        if RISK_WEIGHTS[quality] > RISK_WEIGHTS[chosen]:
            chosen = quality
    return chosen


def _validate(row: DrcRow) -> None:
    if row.bucket not in BUCKETS:
        raise ValueError(f"row {row.id}: unknown DRC bucket {row.bucket!r} (CRR Article 325y(3))")
    if row.credit_quality not in RISK_WEIGHTS:
        raise ValueError(f"row {row.id}: unknown credit quality {row.credit_quality!r}")
    if row.seniority not in SENIORITY_LGD:
        raise ValueError(f"row {row.id}: unknown seniority {row.seniority!r}")


def obligor_results(rows: Iterable[DrcRow], settings: DrcSettings) -> list[ObligorResult]:
    """Group the rows by obligor (compared without case) and net them."""
    groups: dict[str, list[DrcRow]] = {}
    for row in rows:
        _validate(row)
        groups.setdefault(row.obligor.strip().casefold(), []).append(row)
    results: list[ObligorResult] = []
    for members in groups.values():
        buckets = {row.bucket for row in members}
        if len(buckets) > 1:
            raise ValueError(f"obligor {members[0].obligor}: rows in several buckets (CRR Article 325y(3))")
        quality = obligor_quality([row.credit_quality for row in members])
        net_long, net_short = net_jtd((row.seniority, scaled_jtd(row, settings)) for row in members)
        results.append(
            ObligorResult(
                bucket=members[0].bucket,
                obligor=members[0].obligor.strip(),
                credit_quality=quality,
                risk_weight=RISK_WEIGHTS[quality],
                net_long=net_long,
                net_short=net_short,
            )
        )
    return results


# --------------------------------------------------------------------------
# Buckets and total (Article 325y(3) to (5))
# --------------------------------------------------------------------------


def hedge_benefit_ratio(net_long: float, net_short: float) -> float:
    """Article 325y(4): WtS = sum net long / (sum net long + sum |net short|), 0 when both are 0."""
    denominator = net_long + net_short
    if denominator == 0.0:
        return 0.0
    return net_long / denominator


def bucket_result(bucket: str, obligors: Sequence[ObligorResult]) -> BucketResult:
    """Article 325y(4): DRC_b = max(sum RW * net long - WtS * sum RW * |net short|; 0)."""
    net_long = sum(o.net_long for o in obligors)
    net_short = sum(o.net_short for o in obligors)
    weighted_long = sum(o.risk_weight * o.net_long for o in obligors)
    weighted_short = sum(o.risk_weight * o.net_short for o in obligors)
    hbr = hedge_benefit_ratio(net_long, net_short)
    charge = max(weighted_long - hbr * weighted_short, 0.0)
    return BucketResult(bucket, net_long, net_short, hbr, weighted_long, weighted_short, charge)


def compute(rows: Iterable[DrcRow], settings: DrcSettings) -> DrcResult:
    """The non-securitization DRC: obligors, buckets and the simple sum of Article 325y(5)."""
    obligors = obligor_results(rows, settings)
    buckets: list[BucketResult] = []
    for bucket in BUCKETS:
        members = [o for o in obligors if o.bucket == bucket]
        if members:
            buckets.append(bucket_result(bucket, members))
    ordered = [o for bucket in BUCKETS for o in obligors if o.bucket == bucket]
    return DrcResult(obligors=ordered, buckets=buckets, total=sum(b.charge for b in buckets))


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def _bool(value: str | None) -> bool:
    return (value or "").strip().upper() in ("TRUE", "1", "YES")


def _optional_float(text: str | None) -> float | None:
    stripped = (text or "").strip()
    return float(stripped) if stripped else None


def read_drc_settings(params_csv: Path) -> DrcSettings:
    """Read the settings rows of params.csv that reach the DRC."""
    values: dict[str, str] = {}
    if params_csv.exists():
        with params_csv.open(newline="", encoding="utf-8") as handle:
            for record in csv.reader(handle):
                if len(record) >= 3 and record[0] == "settings":
                    values[record[1]] = record[2]
    return DrcSettings(equity_any_maturity=_bool(values.get("drc_equity_any_maturity")))


def read_rejected(manifest_json: Path) -> set[str]:
    """The DRC row IDs the manifest lists as rejected."""
    if not manifest_json.exists():
        return set()
    manifest = json.loads(manifest_json.read_text(encoding="utf-8"))
    rejected = manifest.get("rejected", {})
    if isinstance(rejected, dict):
        return {str(item) for item in rejected.get("drc", [])}
    return set()


def read_drc(drc_csv: Path, rejected: set[str]) -> list[DrcRow]:
    """Read drc.csv, skipping the rejected rows."""
    rows: list[DrcRow] = []
    if not drc_csv.exists():
        return rows
    with drc_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.DictReader(handle):
            if record["id"] in rejected:
                continue
            rows.append(
                DrcRow(
                    id=record["id"],
                    obligor=record["obligor"],
                    bucket=record["bucket"].strip().upper(),
                    credit_quality=record["credit_quality"].strip().upper(),
                    seniority=record["seniority"].strip().upper(),
                    notional=float(record["notional"]),
                    market_value=float(record["market_value"]),
                    maturity=_optional_float(record.get("maturity")),
                    lgd=_optional_float(record.get("lgd")),
                )
            )
    return rows


HEADER = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]


def result_rows(result: DrcResult) -> list[list[str]]:
    """The output rows in the results format of the benchmark."""
    out: list[list[str]] = []
    for o in result.obligors:
        prefix = ["drc_obligor", "", "", "", o.bucket, o.obligor]
        out.append(prefix + ["net_long_jtd", repr(o.net_long), o.credit_quality])
        out.append(prefix + ["net_short_jtd", repr(o.net_short), o.credit_quality])
        out.append(prefix + ["risk_weight", repr(o.risk_weight), o.credit_quality])
    for b in result.buckets:
        prefix = ["drc_bucket", "", "", "", b.bucket, ""]
        for measure, value in (
            ("net_long_jtd", b.net_long),
            ("net_short_jtd", b.net_short),
            ("hbr", b.hbr),
            ("weighted_long", b.weighted_long),
            ("weighted_short", b.weighted_short),
            ("charge", b.charge),
        ):
            out.append(prefix + [measure, repr(value), ""])
    out.append(["summary", "", "", "", "", "", "DRC_NONSEC", repr(result.total), ""])
    return out


def run_case(case_dir: Path, out_csv: Path) -> DrcResult:
    """Compute a case folder and write its results."""
    settings = read_drc_settings(case_dir / "params.csv")
    rejected = read_rejected(case_dir / "manifest.json")
    rows = read_drc(case_dir / "drc.csv", rejected)
    result = compute(rows, settings)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(result_rows(result))
    return result


def main(argv: Sequence[str]) -> int:
    """Command line entry point."""
    if len(argv) != 2:
        print("usage: analytical_drc.py CASE_DIR OUT_CSV", file=sys.stderr)
        return 2
    run_case(Path(argv[0]), Path(argv[1]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
