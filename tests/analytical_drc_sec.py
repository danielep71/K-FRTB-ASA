# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the default risk charge for securitizations (EU CRR3).

The module reads a benchmark case (``drc_sec.csv`` and the rejected
securitization row IDs of ``manifest.json``) and computes, per netting group,
the net long and net short jump-to-default (JTD) amounts, the risk weight and
the weighted net JTD; per bucket the sums, the hedge benefit ratio and the
bucket charge; and the totals for securitizations not in the alternative
correlation trading portfolio (ACTP, portfolio code ``NCTP``) and in the ACTP
(portfolio code ``CTP``).

Every rule below is taken from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) as inserted by Regulation (EU) 2019/876:
  Article 325z (gross JTD = market value, offsetting within one pool and
  tranche, replication, Article 325x applied with the tranche maturity),
  Article 325aa (8 % of the non-trading-book risk weight, one-year maturity
  for SEC-IRBA and SEC-ERBA, cap of cash positions, 45 buckets, Article
  325y(4) aggregation, simple sum), Article 325ab (scope of the ACTP),
  Article 325ac (gross JTD, Nth-to-default, offsetting in the ACTP) and
  Article 325ad (risk weights, one bucket per index, WtS over the whole ACTP,
  the ACTP total); Article 325x(2) and (3) (maturity scaling) and Article
  325y(1), (2) and (4) (Table 2, the 0 % weight, DRC_b and WtS) where those
  articles refer to them.
* Regulation (EU) 2024/1623 (CRR3) leaves Articles 325z, 325aa and 325ac
  unchanged. It deletes Article 325ab(2) (look-through of non-securitization
  credit and equity derivatives, moved to Article 325v(3)); it replaces
  Article 325ad(1), so that non-tranched products take the credit-quality
  weights of Article 325y(1) and (2) and tranched products the weights of
  Article 325aa(1) (the 2019 text had the two the other way round); and it
  replaces the formula for DRC_b in Article 325ad(3), which loses the outer
  max{...; 0}, so an ACTP bucket charge may be negative. It also adds Article
  325x(5) (a derivative hedged with its cash underlying that can be closed out
  at the first expiry has a zero net JTD; the input has no field for it, so it
  is not modeled) and Article 325y(6) (the credit quality category is the one
  of the standardized approach for credit risk; the input gives the category).
* Delegated Regulation (EU) 2026/1221 does not amend Articles 325z to 325ad.
  Its Article 495q derogates from Article 325x(4) for cash equity and equity
  derivatives only, which a securitization is not.

Interpretation choices, where the text leaves room:

* Gross JTD (Article 325z(1); Article 325ac(2) in the ACTP): the
  ``market_value`` column, signed: positive for a long, negative for a short.
* Maturity scaling (Article 325z(5) applies Article 325x with "the
  maturities ... of the securitisation tranches"; Article 325ac(4)(a) makes
  ACTP offsetting "subject to the provisions on exposures of less than one
  year laid down in Article 325x"): every gross JTD is scaled by
  min(max(M, 0.25), 1) BEFORE the offsetting (point (d)). Article 325x(2)(b)
  scales "the JTD amount of each exposure" in an offset, which is an amount
  before the offset; paragraph 3 floors at three months where there is no
  offset. The floor is applied in both cases, because the position of a group
  may be partly offset and the scale must be known before the offset is. The
  scaling applies in the ACTP as well, also to a group with no offset, since
  Article 325ac(4)(a) refers to the provisions of Article 325x on exposures of
  less than one year, paragraph 3 among them. A blank maturity is one year.
* Article 325aa(2) (one-year maturity for SEC-IRBA and SEC-ERBA) concerns the
  computation of the non-trading-book risk weight, which is an input here and
  is not recomputed; it is not reachable.
* Netting group (Article 325z(2); Article 325ac(4)(a) and (d) in the ACTP):
  the same portfolio, pool (in the ACTP the index family and series), tranche
  and product. Outside the ACTP offsetting needs the same pool and tranche. In
  the ACTP it needs the same index family, series and tranche; an untranched
  index position (NON_TRANCHED) and a tranche of that index are different
  tranches (point (d)) and stay in different groups. Pool, tranche and the
  ACTP bucket are compared without case and reported as first written.
* Not reachable with these inputs, so not modeled: the replication of Article
  325z(3) and (4) and of Article 325ac(1)(b) and (4)(c) (the input does not
  describe the attachment and detachment points or the underlying names), the
  decomposition with a valuation model of Article 325ac(1)(a) and (c) and
  (4)(a) to (c) (it needs a valuation model) and the Nth-to-default
  attachment points of Article 325ac(3) (they only reach the risk weight,
  which is an input).
* Risk weight outside the ACTP (Article 325aa(1)): 8 % x the tranche risk
  weight. A NON_TRANCHED row outside the ACTP is an input error: Subsection 2
  has no other weight.
* Risk weight in the ACTP (Article 325ad(1) as replaced by CRR3): tranched,
  8 % x the tranche risk weight (point (b), referring to Article 325aa(1));
  non-tranched, Table 2 of Article 325y(1) and the 0 % weight of Article
  325y(2) by credit quality (point (a)).
* Point (a), a group whose rows carry different weights: Article 325aa(1)
  weights the net JTD of the group with "the risk weight that applies to the
  relevant securitisation exposure"; a group is one tranche of one pool, and
  Article 325aa(2) removes the only position-specific input of SEC-IRBA and
  SEC-ERBA (the maturity), so the text expects one weight per group. Where the
  rows still differ the text gives no rule; the highest weight is used, as the
  prudent choice. The same applies to the credit qualities of a non-tranched
  ACTP group.
* Point (b), the cap of Article 325aa(3) ("the risk-weighted JTD amounts for
  individual cash securitisation exposures shall be capped at the fair value
  of the position"): the weighted amount is the weighted NET JTD of a group
  (Article 325aa(1)), so the cap applies to a group whose net position is a
  cash securitization exposure, i.e. every row is cash (``Y``). The weighted
  net JTD is then capped at |sum of the market values| of the group, the fair
  value of the net position (Article 325z(1) uses the market value as the
  value of the position). A group that mixes cash and non-cash rows is not a
  cash exposure and is not capped.
* Point (c), the cap in the ACTP: not applied. Article 325aa(3) sits in
  Subsection 2 (securitizations not in the ACTP), and Article 325ad(1)(b)
  borrows only "the default risk weights referred to in Article 325aa(1)",
  not paragraph 3.
* A group belongs to one bucket (Article 325aa(5): "only one of the
  buckets"; Article 325ad(2) in the ACTP); a group whose rows name two buckets
  is an input error.
* Buckets outside the ACTP (Article 325aa(4)): ``CORPORATE`` for all
  corporates regardless of the region (point (a)) and one bucket per region
  for each of the 11 asset classes (point (b)), coded ``<ASSET CLASS>_<REGION>``
  with the asset classes ABCP, AUTO, RMBS, CREDIT_CARDS, CMBS, CLO,
  CDO_SQUARED, SME, STUDENT_LOANS, OTHER_RETAIL, OTHER_WHOLESALE and the
  regions ASIA, EUROPE, NORTH_AMERICA, REST_OF_WORLD: 45 buckets. Another code
  is an input error.
* Bucket charge outside the ACTP (Article 325aa(6) with Article 325y(4)):
  DRC_b = max(sum RW * net long - WtS * sum RW * |net short|, 0) on the
  weighted amounts after the cap, with WtS = sum net long / (sum net long +
  sum |net short|) on the unweighted net JTD of the groups of the bucket (0
  when both sums are 0). Total (Article 325aa(7)): the simple sum.
* ACTP (Article 325ad(2) to (4)): one bucket per index (the ``bucket``
  column); WtS_ACTP on the unweighted net JTD of every ACTP group; DRC_b =
  sum RW * net long - WtS_ACTP * sum RW * |net short|, not floored (CRR3);
  DRC_ACTP = max(sum_b (max(DRC_b, 0) + 0.5 * min(DRC_b, 0)), 0).
"""

from __future__ import annotations

import csv
import json
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path

from analytical_drc import MAX_MATURITY, MIN_MATURITY, RISK_WEIGHTS

PORTFOLIOS: tuple[str, ...] = ("NCTP", "CTP")
PRODUCTS: tuple[str, ...] = ("TRANCHED", "NON_TRANCHED")

# Article 325aa(1): 8 % of the non-trading-book risk weight.
RW_FACTOR = 0.08

# Article 325ad(4): negative bucket charges enter the ACTP total at 0.5.
ACTP_NEGATIVE_FACTOR = 0.5

# Article 325aa(4), second subparagraph: the 11 asset classes and four regions.
ASSET_CLASSES: tuple[str, ...] = (
    "ABCP",
    "AUTO",  # auto loans/leases
    "RMBS",
    "CREDIT_CARDS",
    "CMBS",
    "CLO",  # collateralized loan obligations
    "CDO_SQUARED",
    "SME",
    "STUDENT_LOANS",
    "OTHER_RETAIL",
    "OTHER_WHOLESALE",
)
REGIONS: tuple[str, ...] = ("ASIA", "EUROPE", "NORTH_AMERICA", "REST_OF_WORLD")

# Article 325aa(4)(a) one common corporate bucket and (b) 44 asset class x region buckets.
NCTP_BUCKETS: tuple[str, ...] = ("CORPORATE",) + tuple(f"{a}_{r}" for a in ASSET_CLASSES for r in REGIONS)


@dataclass(frozen=True)
class SecRow:
    """One row of drc_sec.csv."""

    id: str
    portfolio: str
    pool: str
    tranche: str
    bucket: str
    product: str
    market_value: float
    risk_weight: float | None = None
    credit_quality: str = ""
    maturity: float | None = None
    cash: bool = False


@dataclass(frozen=True)
class GroupResult:
    """One netting group: same portfolio, pool, tranche and product."""

    portfolio: str
    pool: str
    tranche: str
    product: str
    bucket: str
    risk_weight: float  # the effective weight applied
    net_long: float
    net_short: float  # a positive amount
    weighted: float  # the weighted net JTD, a positive amount, after the cap
    capped: bool

    @property
    def name(self) -> str:
        return f"{self.portfolio}|{self.pool}|{self.tranche}|{self.product}"

    @property
    def weighted_long(self) -> float:
        return self.weighted if self.net_long > 0.0 else 0.0

    @property
    def weighted_short(self) -> float:
        return self.weighted if self.net_short > 0.0 else 0.0


@dataclass(frozen=True)
class SecBucketResult:
    """Aggregation of one bucket."""

    portfolio: str
    bucket: str
    net_long: float
    net_short: float
    hbr: float
    weighted_long: float
    weighted_short: float
    charge: float


@dataclass(frozen=True)
class DrcSecResult:
    """The securitization DRC of a case."""

    groups: list[GroupResult]
    buckets: list[SecBucketResult]
    total_nctp: float
    total_ctp: float


# --------------------------------------------------------------------------
# Validation
# --------------------------------------------------------------------------


def _validate(row: SecRow) -> None:
    if row.portfolio not in PORTFOLIOS:
        raise ValueError(f"row {row.id}: unknown portfolio {row.portfolio!r}; NCTP or CTP")
    if not row.pool.strip():
        raise ValueError(f"row {row.id}: the pool is required (CRR Article 325z(2))")
    if row.product not in PRODUCTS:
        raise ValueError(f"row {row.id}: unknown product {row.product!r}")
    if row.portfolio == "NCTP" and row.product != "TRANCHED":
        # Article 325aa(1) gives only the tranche weight outside the ACTP.
        raise ValueError(f"row {row.id}: a securitization not in the ACTP is tranched (CRR Article 325aa(1))")
    if row.product == "TRANCHED":
        if not row.tranche.strip():
            raise ValueError(f"row {row.id}: the tranche of a tranched product is required")
        if row.risk_weight is None or row.risk_weight < 0.0:
            raise ValueError(f"row {row.id}: a tranched product needs a risk weight of zero or more")
    elif row.credit_quality not in RISK_WEIGHTS:
        raise ValueError(f"row {row.id}: unknown credit quality {row.credit_quality!r} (CRR Article 325y(1))")
    if row.portfolio == "NCTP" and row.bucket not in NCTP_BUCKETS:
        raise ValueError(f"row {row.id}: unknown securitization bucket {row.bucket!r} (CRR Article 325aa(4))")
    if row.portfolio == "CTP" and not row.bucket.strip():
        raise ValueError(f"row {row.id}: an ACTP bucket names its index (CRR Article 325ad(2))")


# --------------------------------------------------------------------------
# JTD (Article 325z, Article 325ac, Article 325x(2) and (3))
# --------------------------------------------------------------------------


def maturity_scale(maturity: float | None) -> float:
    """Article 325x(2)(b) and (3), via Article 325z(5) and 325ac(4)(a): min(max(M, 3 months), 1 year) / 1 year."""
    if maturity is None:
        return 1.0
    return min(max(maturity, MIN_MATURITY), MAX_MATURITY) / MAX_MATURITY


def scaled_jtd(row: SecRow) -> float:
    """Signed gross JTD (Article 325z(1), 325ac(2): the market value) times the maturity scale."""
    return row.market_value * maturity_scale(row.maturity)


def net_jtd(rows: Iterable[SecRow]) -> tuple[float, float]:
    """Net long and net short (a positive amount) of one netting group (Article 325z(2), 325ac(4))."""
    net = sum(scaled_jtd(row) for row in rows)
    return max(net, 0.0), max(-net, 0.0)


# --------------------------------------------------------------------------
# Risk weight (Article 325aa(1), Article 325ad(1)) and cap (Article 325aa(3))
# --------------------------------------------------------------------------


def row_risk_weight(row: SecRow) -> float:
    """The effective default risk weight of one row.

    Tranched (Article 325aa(1); in the ACTP Article 325ad(1)(b)): 8 % x the
    tranche weight. Non-tranched ACTP (Article 325ad(1)(a)): Table 2 of
    Article 325y(1) and the 0 % of Article 325y(2).
    """
    if row.product == "TRANCHED":
        assert row.risk_weight is not None
        return RW_FACTOR * row.risk_weight
    return RISK_WEIGHTS[row.credit_quality]


def group_risk_weight(rows: Sequence[SecRow]) -> float:
    """One weight per group: the highest of the rows (point (a), Article 325aa(1) and (2))."""
    return max(row_risk_weight(row) for row in rows)


def cash_cap(rows: Sequence[SecRow]) -> float | None:
    """Article 325aa(3): the fair value of an all-cash group outside the ACTP, else no cap.

    Points (b) and (c): a mixed cash and non-cash group is not a cash
    exposure; the ACTP borrows only Article 325aa(1), not paragraph 3.
    """
    if rows[0].portfolio != "NCTP" or not all(row.cash for row in rows):
        return None
    return abs(sum(row.market_value for row in rows))


def _key(row: SecRow) -> tuple[str, str, str, str]:
    return (row.portfolio, row.pool.strip().casefold(), row.tranche.strip().casefold(), row.product)


def _bucket_key(row: SecRow) -> str:
    return row.bucket if row.portfolio == "NCTP" else row.bucket.strip().casefold()


def group_results(rows: Iterable[SecRow]) -> list[GroupResult]:
    """Group the rows by portfolio, pool, tranche and product and net them."""
    groups: dict[tuple[str, str, str, str], list[SecRow]] = {}
    for row in rows:
        _validate(row)
        groups.setdefault(_key(row), []).append(row)
    results: list[GroupResult] = []
    for members in groups.values():
        first = members[0]
        if len({_bucket_key(row) for row in members}) > 1:
            raise ValueError(
                f"securitization {first.portfolio}|{first.pool}|{first.tranche}|{first.product}: "
                "rows in several buckets (CRR Article 325aa(5), 325ad(2))"
            )
        net_long, net_short = net_jtd(members)
        weight = group_risk_weight(members)
        weighted = weight * (net_long + net_short)  # one of the two is zero
        cap = cash_cap(members)
        capped = cap is not None and weighted > cap
        if cap is not None:
            weighted = min(weighted, cap)
        results.append(
            GroupResult(
                portfolio=first.portfolio,
                pool=first.pool.strip(),
                tranche=first.tranche.strip(),
                product=first.product,
                bucket=first.bucket.strip(),
                risk_weight=weight,
                net_long=net_long,
                net_short=net_short,
                weighted=weighted,
                capped=capped,
            )
        )
    return results


# --------------------------------------------------------------------------
# Buckets and totals (Article 325aa(4) to (7), Article 325ad(2) to (4))
# --------------------------------------------------------------------------


def hedge_benefit_ratio(net_long: float, net_short: float) -> float:
    """Article 325y(4): WtS = sum net long / (sum net long + sum |net short|), 0 when both are 0."""
    denominator = net_long + net_short
    if denominator == 0.0:
        return 0.0
    return net_long / denominator


def bucket_result(
    portfolio: str, bucket: str, groups: Sequence[GroupResult], hbr: float | None = None
) -> SecBucketResult:
    """One bucket charge.

    Outside the ACTP (Article 325aa(6), Article 325y(4)): the WtS of the
    bucket and a floor at zero. In the ACTP (Article 325ad(3) as amended by
    CRR3), ``hbr`` is WtS_ACTP of the whole ACTP and the charge is not floored.
    """
    net_long = sum(g.net_long for g in groups)
    net_short = sum(g.net_short for g in groups)
    weighted_long = sum(g.weighted_long for g in groups)
    weighted_short = sum(g.weighted_short for g in groups)
    if portfolio == "NCTP":
        ratio = hedge_benefit_ratio(net_long, net_short)
        charge = max(weighted_long - ratio * weighted_short, 0.0)
    else:
        assert hbr is not None
        ratio = hbr
        charge = weighted_long - ratio * weighted_short
    return SecBucketResult(portfolio, bucket, net_long, net_short, ratio, weighted_long, weighted_short, charge)


def actp_total(charges: Iterable[float]) -> float:
    """Article 325ad(4): DRC_ACTP = max(sum_b (max(DRC_b, 0) + 0.5 * min(DRC_b, 0)), 0)."""
    return max(float(sum(max(c, 0.0) + ACTP_NEGATIVE_FACTOR * min(c, 0.0) for c in charges)), 0.0)


def _ordered_buckets(portfolio: str, groups: Sequence[GroupResult]) -> list[str]:
    present: list[str] = []
    for g in groups:
        key = g.bucket if portfolio == "NCTP" else g.bucket.casefold()
        if key not in present:
            present.append(key)
    if portfolio == "NCTP":
        return [b for b in NCTP_BUCKETS if b in present]
    return present


def compute(rows: Iterable[SecRow]) -> DrcSecResult:
    """The securitization DRC: groups, buckets, the NCTP sum and the ACTP total."""
    groups = group_results(rows)
    ordered_groups: list[GroupResult] = []
    buckets: list[SecBucketResult] = []
    totals: dict[str, float] = {}
    for portfolio in PORTFOLIOS:
        members = [g for g in groups if g.portfolio == portfolio]
        hbr = hedge_benefit_ratio(sum(g.net_long for g in members), sum(g.net_short for g in members))
        portfolio_buckets: list[SecBucketResult] = []
        for key in _ordered_buckets(portfolio, members):
            in_bucket = [g for g in members if (g.bucket if portfolio == "NCTP" else g.bucket.casefold()) == key]
            ordered_groups.extend(in_bucket)
            portfolio_buckets.append(bucket_result(portfolio, in_bucket[0].bucket, in_bucket, hbr))
        buckets.extend(portfolio_buckets)
        charges = [b.charge for b in portfolio_buckets]
        # Article 325aa(7): simple sum; Article 325ad(4): the ACTP formula.
        totals[portfolio] = float(sum(charges)) if portfolio == "NCTP" else actp_total(charges)
    return DrcSecResult(groups=ordered_groups, buckets=buckets, total_nctp=totals["NCTP"], total_ctp=totals["CTP"])


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def _optional_float(text: str | None) -> float | None:
    stripped = (text or "").strip()
    return float(stripped) if stripped else None


def _cash(text: str | None, row_id: str) -> bool:
    value = (text or "").strip().upper()
    if value not in ("", "Y", "N"):
        raise ValueError(f"row {row_id}: the cash flag is Y, N or blank; got {text!r}")
    return value == "Y"


def read_rejected(manifest_json: Path) -> set[str]:
    """The securitization DRC row IDs the manifest lists as rejected."""
    if not manifest_json.exists():
        return set()
    manifest = json.loads(manifest_json.read_text(encoding="utf-8"))
    rejected = manifest.get("rejected", {})
    if isinstance(rejected, dict):
        return {str(item) for item in rejected.get("drc_sec", [])}
    return set()


def parse_row(record: Mapping[str, str]) -> SecRow:
    """One record of drc_sec.csv; codes in any case, a blank product is TRANCHED."""
    row_id = record.get("id", "")
    portfolio = (record.get("portfolio") or "").strip().upper()
    bucket = (record.get("bucket") or "").strip()
    return SecRow(
        id=row_id,
        portfolio=portfolio,
        pool=record.get("pool") or "",
        tranche=record.get("tranche") or "",
        # An NCTP bucket is a code of Article 325aa(4); an ACTP bucket names its index (Article 325ad(2)).
        bucket=bucket if portfolio == "CTP" else bucket.upper(),
        product=(record.get("product") or "").strip().upper() or "TRANCHED",
        market_value=float(record["market_value"]),
        risk_weight=_optional_float(record.get("risk_weight")),
        credit_quality=(record.get("credit_quality") or "").strip().upper(),
        maturity=_optional_float(record.get("maturity")),
        cash=_cash(record.get("cash"), row_id),
    )


def read_drc_sec(drc_sec_csv: Path, rejected: set[str]) -> list[SecRow]:
    """Read drc_sec.csv, skipping the rejected rows."""
    rows: list[SecRow] = []
    if not drc_sec_csv.exists():
        return rows
    with drc_sec_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.DictReader(handle):
            if record["id"] in rejected:
                continue
            rows.append(parse_row(record))
    return rows


HEADER = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]


def result_rows(result: DrcSecResult) -> list[list[str]]:
    """The output rows in the results format of the benchmark."""
    out: list[list[str]] = []
    for g in result.groups:
        prefix = ["drc_sec_group", "", "", "", g.bucket, g.name]
        side = "long" if g.net_long > 0.0 else "short" if g.net_short > 0.0 else ""
        note = f"{side};cash cap" if g.capped else side
        out.append(prefix + ["net_long_jtd", repr(g.net_long), ""])
        out.append(prefix + ["net_short_jtd", repr(g.net_short), ""])
        out.append(prefix + ["risk_weight", repr(g.risk_weight), ""])
        out.append(prefix + ["weighted", repr(g.weighted), note])
    for b in result.buckets:
        prefix = ["drc_sec_bucket", "", "", "", b.bucket, b.portfolio]
        for measure, value in (
            ("net_long_jtd", b.net_long),
            ("net_short_jtd", b.net_short),
            ("hbr", b.hbr),
            ("weighted_long", b.weighted_long),
            ("weighted_short", b.weighted_short),
            ("charge", b.charge),
        ):
            out.append(prefix + [measure, repr(value), ""])
    out.append(["summary", "", "", "", "", "", "DRC_SEC_NCTP", repr(result.total_nctp), ""])
    out.append(["summary", "", "", "", "", "", "DRC_SEC_CTP", repr(result.total_ctp), ""])
    return out


def run_case(case_dir: Path, out_csv: Path) -> DrcSecResult:
    """Compute a case folder and write its results."""
    rejected = read_rejected(case_dir / "manifest.json")
    rows = read_drc_sec(case_dir / "drc_sec.csv", rejected)
    result = compute(rows)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(result_rows(result))
    return result


def main(argv: Sequence[str]) -> int:
    """Command line entry point."""
    if len(argv) != 2:
        print("usage: analytical_drc_sec.py CASE_DIR OUT_CSV", file=sys.stderr)
        return 2
    run_case(Path(argv[0]), Path(argv[1]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
