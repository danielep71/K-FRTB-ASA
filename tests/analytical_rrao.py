# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the residual risk add-on (RRAO) (EU CRR3).

The module reads a benchmark case (``rrao.csv`` and the rejected RRAO row IDs
of ``manifest.json``) and computes, per residual risk category, the gross
notional, the risk weight, the transitional multiplier and the add-on before
and after the multiplier, and the total add-on.

Every rule below is taken from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) as inserted by Regulation (EU) 2019/876,
  Article 325u:
  - paragraph 1: the add-on applies "in addition to" the sensitivities-based
    method to "instruments exposed to residual risks";
  - paragraph 2(a): an instrument that "references an exotic underlying",
    i.e. "an underlying exposure that is not in the scope of the delta, vega
    or curvature risk treatments under the sensitivities-based method ... or
    the own funds requirements for the default risk";
  - paragraph 2(b)(i): an instrument "subject to the own funds requirements
    for vega and curvature risk" whose pay-off "cannot be replicated as a
    finite linear combination of plain-vanilla options with a single
    underlying equity price, commodity price, exchange rate, bond price,
    credit default swap price or interest rate swap";
  - paragraph 2(b)(ii): positions included in the ACTP of Article 325(6);
    hedges included in the ACTP under Article 325(8) "shall not be
    considered";
  - paragraph 3: the add-on is "the sum of gross notional amounts of the
    instruments referred to in paragraph 2, multiplied by" 1.0% (point (a),
    exotic underlying) or 0.1% (point (b), other residual risks);
  - paragraph 4: no add-on for an instrument (a) listed on a recognised
    exchange, (b) eligible for central clearing under Regulation (EU) No
    648/2012, or (c) that perfectly offsets the market risk of another
    trading book position (both positions are exempted);
  - paragraph 5: an RTS was mandated to specify exotic underlyings and
    instruments bearing residual risks; that regulation is not among the texts used
    here.
* Regulation (EU) 2024/1623 (CRR3) leaves paragraphs 1 to 5 unchanged. It
  inserts paragraph 4a: "until 31 December 2032", no add-on for "instruments
  that aim solely to hedge the market risk of positions in the trading book
  that generate an own funds requirement for residual risks and are subject to
  the same type of residual risks as the positions they hedge", with the
  permission of the competent authority, and the institution still reports
  the calculated add-on of those instruments. It adds paragraph 6 (an EBA RTS
  on the criteria for paragraph 4a) and paragraph 7 (an EBA report by 31
  December 2029).
* Delegated Regulation (EU) 2026/1221, Article 495p (applicable from 1
  January 2027, Article 2): "until 31 December 2029", a multiplier equal to 0
  applies to the add-on of instruments that (a) "reference future realised
  volatility as an underlying", (b) "are options that can be exercised on a
  finite set of predetermined dates", or (c) "are options on the difference
  between two constant maturity swap rates denominated in the same currency",
  in each case where they "would not attract a residual risk add-on for other
  reasons". The phase-in multiplier of 0.9 of Article 495s(1) applies to the
  sensitivities-based method only (Article 325h(4)), not to the add-on.

Category codes and the provision each is read from:

* ``EXOTIC``: Article 325u(2)(a), weight 1.0% (Article 325u(3)(a)),
  multiplier 1.
* ``OTHER``: Article 325u(2)(b)(i) or (ii), weight 0.1% (Article
  325u(3)(b)), multiplier 1.
* ``REALIZED_VOL``: an instrument whose only residual risk is future realized
  volatility as underlying. Realized volatility is not a delta, vega or
  curvature risk factor of the sensitivities-based method (vega is the
  implied volatility of an option) nor a default risk, so it is an exotic
  underlying of Article 325u(2)(a); Article 325u(5) names "future realised
  volatility" among the candidate exotic underlyings. Weight 1.0%,
  multiplier 0 until 31 December 2029 (Article 495p(a)).
* ``BERMUDAN``: an option exercisable "on a finite set of predetermined
  dates" whose only residual risk is that feature. The early exercise makes
  the pay-off not a finite linear combination of plain-vanilla options, so it
  is an instrument of Article 325u(2)(b)(i). Weight 0.1%, multiplier 0 until
  31 December 2029 (Article 495p(b)).
* ``CMS_SPREAD``: an option on the difference between two constant maturity
  swap rates of the same currency whose only residual risk is that feature.
  Its pay-off depends on two rates, not on "a single underlying", so it is an
  instrument of Article 325u(2)(b)(i). Weight 0.1%, multiplier 0 until 31
  December 2029 (Article 495p(c)).
* ``EXOTIC_HEDGE`` and ``OTHER_HEDGE``: an instrument with an exotic
  underlying, respectively bearing other residual risks, that the institution
  treats, with permission, as a hedge under Article 325u(4a). Weight of its
  own residual risk (1.0% or 0.1%); the add-on is not applied (multiplier
  0) until 31 December 2032, and the add-on before the multiplier is the
  amount reported under the third subparagraph of paragraph 4a.

Interpretation choices, where the text leaves room:

* Reporting date: the multipliers of 0 apply from 1 January 2027 (the date
  of application of Delegated Regulation (EU) 2026/1221 and, per its recital
  21, of the market risk requirements of Regulation (EU) 2024/1623) to 31
  December 2029 (Article 495p) and 31 December 2032 (Article 325u(4a)), both
  end dates included. The input carries no date; the default reporting date
  is 1 January 2027. Outside a window the multiplier is 1.
* An instrument meeting both point (a) and point (b) of Article 325u(2)
  enters the sum of paragraph 3 once, with the weight of point (a): the
  paragraph sums the gross notional of "the instruments", not of the points.
* Article 495p reads "for the following instruments": the multiplier applies
  instrument by instrument, so the total add-on is the sum of each
  category's add-on times its multiplier.
* The ACTP hedges of Article 325(8) are left out of point (b)(ii) only; such
  a hedge with an exotic underlying or a non-replicable pay-off still falls
  under point (a) or (b)(i).
* The exclusions of Article 325u(4) have no input field: the rows of
  ``rrao.csv`` are read as instruments already in scope. ``classify`` types
  the full rule set for one described instrument.
* A negative gross notional has no meaning for a gross amount and is refused
  (``ValueError``) unless the row is listed as rejected; a zero is accepted.
  Categories are read without case, as are blank surrounding spaces.
"""

from __future__ import annotations

import csv
import json
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date
from pathlib import Path

# Article 325u(3): risk weights.
EXOTIC_WEIGHT = 0.01  # Article 325u(3)(a): 1.0% for instruments of paragraph 2(a)
OTHER_WEIGHT = 0.001  # Article 325u(3)(b): 0.1% for instruments of paragraph 2(b)

# Delegated Regulation (EU) 2026/1221, Article 2: applies from 1 January 2027
# (also the date of application of the market risk requirements of Regulation
# (EU) 2024/1623, recital 21 of 2026/1221).
TRANSITION_START = date(2027, 1, 1)
# Article 495p: "until 31 December 2029".
ARTICLE_495P_END = date(2029, 12, 31)
# Article 325u(4a): "until 31 December 2032".
ARTICLE_325U_4A_END = date(2032, 12, 31)

DEFAULT_AS_OF = TRANSITION_START


@dataclass(frozen=True)
class CategoryRule:
    """The weight and the transitional multiplier of one category."""

    code: str
    provision: str
    risk_weight: float
    zero_until: date | None  # last day of the multiplier of 0; None: always 1


# One rule per category, in output order.
CATEGORIES: Mapping[str, CategoryRule] = {
    rule.code: rule
    for rule in (
        CategoryRule("EXOTIC", "CRR Article 325u(2)(a), (3)(a)", EXOTIC_WEIGHT, None),
        CategoryRule("OTHER", "CRR Article 325u(2)(b), (3)(b)", OTHER_WEIGHT, None),
        # Article 325u(2)(a) (future realized volatility is an exotic underlying),
        # Article 495p(a) of 2026/1221.
        CategoryRule("REALIZED_VOL", "CRR Article 325u(2)(a); Article 495p(a)", EXOTIC_WEIGHT, ARTICLE_495P_END),
        # Article 325u(2)(b)(i) (early exercise), Article 495p(b) of 2026/1221.
        CategoryRule("BERMUDAN", "CRR Article 325u(2)(b)(i); Article 495p(b)", OTHER_WEIGHT, ARTICLE_495P_END),
        # Article 325u(2)(b)(i) (two underlyings), Article 495p(c) of 2026/1221.
        CategoryRule("CMS_SPREAD", "CRR Article 325u(2)(b)(i); Article 495p(c)", OTHER_WEIGHT, ARTICLE_495P_END),
        # Article 325u(4a) as inserted by Regulation (EU) 2024/1623.
        CategoryRule("EXOTIC_HEDGE", "CRR Article 325u(2)(a), (4a)", EXOTIC_WEIGHT, ARTICLE_325U_4A_END),
        CategoryRule("OTHER_HEDGE", "CRR Article 325u(2)(b), (4a)", OTHER_WEIGHT, ARTICLE_325U_4A_END),
    )
}


def multiplier(rule: CategoryRule, as_of: date = DEFAULT_AS_OF) -> float:
    """0 within the transitional window of the category, else 1.

    Article 495p of 2026/1221 and Article 325u(4a): from 1 January 2027 to the
    end date, both included.
    """
    if rule.zero_until is not None and TRANSITION_START <= as_of <= rule.zero_until:
        return 0.0
    return 1.0


# --------------------------------------------------------------------------
# Classification of one instrument (Article 325u(2), (4), (4a); Article 495p)
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class Instrument:
    """The features of one trading book instrument that decide its residual risk category."""

    exotic_underlying: bool = False  # Article 325u(2)(a), an exotic underlying other than realized volatility
    realized_volatility_underlying: bool = False  # Article 325u(2)(a) and Article 495p(a)
    non_replicable_payoff: bool = False  # Article 325u(2)(b)(i), for a reason other than those below
    bermudan_exercise: bool = False  # Article 325u(2)(b)(i) and Article 495p(b)
    cms_spread_option: bool = False  # Article 325u(2)(b)(i) and Article 495p(c)
    subject_to_vega_and_curvature: bool = True  # Article 325u(2)(b)(i), first condition
    actp_position: bool = False  # Article 325u(2)(b)(ii), Article 325(6)
    actp_hedge: bool = False  # Article 325u(2)(b)(ii), Article 325(8)
    listed: bool = False  # Article 325u(4)(a)
    centrally_clearable: bool = False  # Article 325u(4)(b)
    perfectly_offset: bool = False  # Article 325u(4)(c)
    permitted_hedge: bool = False  # Article 325u(4a), with the competent authority's permission


def residual_risk_reasons(instrument: Instrument) -> set[str]:
    """The reasons for which Article 325u(2) puts the instrument in scope."""
    reasons: set[str] = set()
    # Article 325u(2)(a): exotic underlying.
    if instrument.exotic_underlying:
        reasons.add("EXOTIC")
    if instrument.realized_volatility_underlying:
        reasons.add("REALIZED_VOL")
    # Article 325u(2)(b)(i): subject to vega and curvature and not replicable.
    if instrument.subject_to_vega_and_curvature:
        if instrument.non_replicable_payoff:
            reasons.add("OTHER")
        if instrument.bermudan_exercise:
            reasons.add("BERMUDAN")
        if instrument.cms_spread_option:
            reasons.add("CMS_SPREAD")
    # Article 325u(2)(b)(ii): ACTP positions; ACTP hedges of Article 325(8) are not considered.
    if instrument.actp_position and not instrument.actp_hedge:
        reasons.add("OTHER")
    return reasons


def classify(instrument: Instrument) -> str | None:
    """The category of the instrument, or None when it attracts no add-on.

    Article 325u(4) excludes listed, centrally clearable and perfectly
    offsetting instruments. Article 325u(4a) exempts a permitted hedge, at the
    weight of its own residual risk. Article 495p applies only where the
    instrument "would not attract a residual risk add-on for other reasons",
    i.e. where its single reason is realized volatility, Bermudan exercise or
    a CMS spread. Otherwise an exotic reason gives point (a), else point (b).
    """
    # Article 325u(4)(a) to (c).
    if instrument.listed or instrument.centrally_clearable or instrument.perfectly_offset:
        return None
    reasons = residual_risk_reasons(instrument)
    if not reasons:
        return None
    exotic = bool(reasons & {"EXOTIC", "REALIZED_VOL"})
    # Article 325u(4a): the hedge keeps the weight of its own residual risk.
    if instrument.permitted_hedge:
        return "EXOTIC_HEDGE" if exotic else "OTHER_HEDGE"
    # Article 495p(a) to (c): a single reason.
    if len(reasons) == 1:
        (reason,) = reasons
        return reason
    # Article 325u(3): one weight per instrument, point (a) first.
    return "EXOTIC" if exotic else "OTHER"


# --------------------------------------------------------------------------
# Add-on (Article 325u(3), Article 495p, Article 325u(4a))
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class RraoRow:
    """One row of rrao.csv."""

    id: str
    category: str
    gross_notional: float


@dataclass(frozen=True)
class CategoryResult:
    """The add-on of one category."""

    category: str
    gross_notional: float
    risk_weight: float
    multiplier: float
    addon_before: float
    addon: float


@dataclass(frozen=True)
class RraoResult:
    """The add-on of a case."""

    categories: list[CategoryResult]
    before_multiplier: float
    total: float


def validate(row: RraoRow) -> None:
    """A known category and a gross notional of zero or more."""
    if row.category not in CATEGORIES:
        raise ValueError(f"row {row.id}: unknown RRAO category {row.category!r}")
    if row.gross_notional < 0.0:
        raise ValueError(
            f"row {row.id}: a gross notional (CRR Article 325u(3)) cannot be negative; got {row.gross_notional}"
        )


def compute(rows: Iterable[RraoRow], as_of: date = DEFAULT_AS_OF) -> RraoResult:
    """Article 325u(3): sum of gross notional times weight, each category times its multiplier."""
    notionals: dict[str, float] = {}
    for row in rows:
        validate(row)
        notionals[row.category] = notionals.get(row.category, 0.0) + row.gross_notional
    results: list[CategoryResult] = []
    for code, rule in CATEGORIES.items():
        if code not in notionals:
            continue
        before = notionals[code] * rule.risk_weight
        factor = multiplier(rule, as_of)
        results.append(CategoryResult(code, notionals[code], rule.risk_weight, factor, before, before * factor))
    return RraoResult(
        categories=results,
        before_multiplier=sum(r.addon_before for r in results),
        total=sum(r.addon for r in results),
    )


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def read_rejected(manifest_json: Path) -> set[str]:
    """The RRAO row IDs the manifest lists as rejected."""
    if not manifest_json.exists():
        return set()
    manifest = json.loads(manifest_json.read_text(encoding="utf-8"))
    rejected = manifest.get("rejected", {})
    if isinstance(rejected, dict):
        return {str(item) for item in rejected.get("rrao", [])}
    return set()


def read_rrao(rrao_csv: Path, rejected: set[str]) -> list[RraoRow]:
    """Read rrao.csv, skipping the rejected rows."""
    rows: list[RraoRow] = []
    if not rrao_csv.exists():
        return rows
    with rrao_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.DictReader(handle):
            row_id = (record.get("id") or "").strip()
            if row_id and row_id in rejected:
                continue
            text = (record.get("gross_notional") or "").strip()
            try:
                notional = float(text)
            except ValueError:
                raise ValueError(f"row {row_id}: gross notional {text!r} is not a number") from None
            rows.append(
                RraoRow(
                    id=row_id,
                    category=(record.get("category") or "").strip().upper(),
                    gross_notional=notional,
                )
            )
    return rows


HEADER = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]


def result_rows(result: RraoResult) -> list[list[str]]:
    """The output rows in the results format of the benchmark."""
    out: list[list[str]] = []
    for c in result.categories:
        prefix = ["rrao_category", "", "", "", "", c.category]
        for measure, value in (
            ("gross_notional", c.gross_notional),
            ("risk_weight", c.risk_weight),
            ("multiplier", c.multiplier),
            ("addon_before", c.addon_before),
            ("addon", c.addon),
        ):
            out.append(prefix + [measure, repr(value), ""])
    out.append(["summary", "", "", "", "", "", "RRAO_BEFORE_MULTIPLIER", repr(result.before_multiplier), ""])
    out.append(["summary", "", "", "", "", "", "RRAO", repr(result.total), ""])
    return out


def run_case(case_dir: Path, out_csv: Path, as_of: date = DEFAULT_AS_OF) -> RraoResult:
    """Compute a case folder and write its results."""
    rejected = read_rejected(case_dir / "manifest.json")
    result = compute(read_rrao(case_dir / "rrao.csv", rejected), as_of)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(result_rows(result))
    return result


def main(argv: Sequence[str]) -> int:
    """Command line entry point: CASE_DIR OUT_CSV [--as-of YYYY-MM-DD]."""
    args = list(argv)
    as_of = DEFAULT_AS_OF
    if len(args) == 4 and args[2] == "--as-of":
        as_of = date.fromisoformat(args[3])
        args = args[:2]
    if len(args) != 2:
        print("usage: analytical_rrao.py CASE_DIR OUT_CSV [--as-of YYYY-MM-DD]", file=sys.stderr)
        return 2
    run_case(Path(args[0]), Path(args[1]), as_of)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
