# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the FRTB curvature capital charge (EU CRR3).

The module reads a benchmark case (``curvature.csv``, the ``settings`` rows
of ``params.csv`` and the rejected curvature row IDs of ``manifest.json``)
and computes, for every risk class present and every correlation scenario,
K_b and S_b per bucket and the risk class curvature charge.

Every rule below is taken from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) as inserted by Regulation (EU) 2019/876:
  Articles 325l(8) and (9), 325m(3) and (4), 325n(3)(c), (4) and (5)(c),
  325o(4) and 325p(4) (curvature risk factors and their netting), Article
  325ax(4) (curvature buckets are the delta buckets) and Article 325ay(5)
  (curvature correlations are the squares of the delta correlations);
* Delegated Regulation (EU) 2021/424: Article 325g as replaced (net
  curvature risk positions, K_b, the other-sector buckets, the risk class
  charge), Article 325h(2)(c) (the low correlations scenario) and Article
  325q(3), (5) and (6) (FX curvature risk factors and the optional 1.5
  divisor);
* Regulation (EU) 2024/1623 (CRR3) amends none of Articles 325g, 325h,
  325l, 325m, 325n, 325o, 325p, 325q(3), (5) or (6) or 325ay. It amends
  Article 325ax(6) (the curvature risk weight of a curve is now based on the
  highest delta risk weight of the risk *bucket* instead of the risk class),
  which only changes how CVR are computed, not their aggregation here, and
  Articles 325ai(1) (rho(name) of 80 % for the index buckets) and 325aj
  (gamma(rating)), which reach curvature through the squared delta
  correlations;
* the delta buckets, delta correlations and cross-bucket correlations,
  which Article 325ax(4) and Article 325ay(5) reuse, are imported from
  ``analytical_delta`` (Articles 325ag-325aw).

Interpretation choices, where the text leaves room:

* The tie rule (Article 325g(4)): K_b = K_b+ where K_b+ = K_b- and
  sum CVR+ > sum CVR-, otherwise K_b-. The equality is tested with a
  relative and absolute tolerance of 1e-12 so that two mathematically equal
  values computed in a different order still tie. S_b of Article 325g(6)
  follows the side chosen "in accordance with paragraph 4", not a numerical
  comparison, so a tie with sum CVR+ <= sum CVR- gives S_b = sum CVR-.
* The other-sector buckets (Article 325g(5): CSR non-securitization bucket
  18, ACTP bucket 18, non-ACTP bucket 25, equity bucket 11) take
  K_b = max(sum max(CVR+, 0); sum max(CVR-, 0)). The definition of S_b in
  Article 325g(6) refers to paragraph 4 only; for these buckets the two
  arguments of paragraph 5 are read as K_b+ and K_b- and the selection rule
  of paragraph 4, tie included, picks S_b. Their cross-bucket correlations
  are 0 (Article 325aj, Table 5, Article 325al(2), Article 325ao(1) and
  Article 325ar), so S_b of these buckets
  never changes the charge. The commodity bucket 11 is not in the list of
  paragraph 5 and keeps the formula of paragraph 4 with rho = 15 %^2.
* Bucket 25 of the non-ACTP securitizations: Article 325g(6) aggregates all
  buckets of the risk class under one square root, while Article 325ao(2)
  adds bucket 25 outside it. Article 325ao(2) is a provision of the delta
  subsection that Article 325ax(4) carries over with the delta buckets; the
  setting ``csr_sec_other_added`` chooses: TRUE adds K_25 outside the square
  root, FALSE keeps it inside with gamma = 0.
* There is no alternative S_b in the curvature aggregation: Article
  325g(6), unlike Article 325f(8), floors the sum under the square root at
  zero and uses psi(S_b, S_c) to drop pairs of negative S_b. A floored sum is
  noted ``FLOOR`` on the risk class row.
* The scenarios of Article 325h(2) apply to the curvature correlations of
  Section 6, which Article 325ay(5) defines as the squared delta
  correlations: rho_curv = rho_delta^2 first, then the scenario.
* Within a bucket the curvature risk factor is a whole curve (Article
  325g(3)), so the tenor and basis components of the delta correlation are 1
  (bond and CDS curves of one issuer are one risk factor, Articles 325m(4)
  and 325n(4); delivery locations of one commodity type are one risk factor,
  Article 325p(4)); the correlation is the squared name, tranche or
  commodity correlation.
* The FX divisor (Article 325q(5) and (6)): with ``fx_curv_divisor_on`` the
  CVR of a row whose underlying does not reference the reporting currency
  (``references_reporting_ccy`` FALSE) is divided by 1.5 (paragraph 5).
  ``fx_curv_divisor_all_on`` is read as the permission of paragraph 6: the
  CVR of every FX row is divided by 1.5, those that reference the reporting
  currency included (paragraph 6 covers "all the foreign exchange risk
  factors", with the reporting-currency ones shifted simultaneously). It
  applies on its own, whatever ``fx_curv_divisor_on`` says.
* Offshore currency codes are mapped to their currency for FX (Article
  325q(4)) and, as in ``analytical_delta``, for the GIRR bucket.

CVR are positive for a loss: CVR_k = -sum_i CVR_ik (Article 325g(2)).

Usage: ``python tests/analytical_curvature.py CASE_DIR OUT_CSV``.
"""

from __future__ import annotations

import csv
import json
import math
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path

from analytical_delta import (
    COM_COMMODITY_CORR,
    COM_RW,
    CSR_CTP_RW,
    CSR_INDEX_NAME_CORR,
    CSR_NAME_CORR,
    CSR_NCTP_RW,
    CSR_NS_RW,
    EQ_SPOT_RW,
    NCTP_TRANCHE_CORR,
    RISK_CLASSES,
    SCENARIOS,
    CommoditySpec,
    CsrCtpSpec,
    CsrNctpSpec,
    CsrNonSecSpec,
    EquitySpec,
    FxSpec,
    GirrSpec,
    RiskClassSpec,
    Settings,
    _bucket_number,
    _equity_base_corr,
    map_currency,
    read_settings,
    scenario_correlation,
)

# --------------------------------------------------------------------------
# Parameters typed from the regulatory text
# --------------------------------------------------------------------------

# Article 325q(5) and (6) (Delegated Regulation (EU) 2021/424): the optional
# divisor of the FX curvature risk positions.
FX_CURVATURE_DIVISOR = 1.5

# Article 325g(5): the buckets whose K_b is the larger of the summed positive
# upward and downward positions.
OTHER_BUCKETS: dict[str, frozenset[str]] = {
    "CSR_NS": frozenset({"18"}),        # bucket 18 of Article 325ah
    "CSR_SEC_CTP": frozenset({"18"}),   # bucket 18 of Article 325ak
    "CSR_SEC_NCTP": frozenset({"25"}),  # bucket 25 of Article 325am
    "EQ": frozenset({"11"}),            # bucket 11 of Article 325ap
}

# Tolerance of the tie K_b+ = K_b- of Article 325g(4).
TIE_TOLERANCE = 1e-12


# --------------------------------------------------------------------------
# Data structures
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class CurvatureSettings:
    """The case settings of the delta module plus the FX curvature divisor."""

    base: Settings = field(default_factory=Settings)
    fx_divisor_on: bool = False
    fx_divisor_all_on: bool = False


@dataclass(frozen=True)
class CurvatureRow:
    """One row of curvature.csv."""

    id: str
    risk_class: str
    bucket: str
    qualifier: str
    sub_type: str
    cvr_up: float
    cvr_down: float
    references_reporting_ccy: bool = False


@dataclass(frozen=True)
class CurvatureFactor:
    """A curvature risk factor: the identity under which CVR net.

    The bucket label as typed (``10A``, ``10B`` or ``10``) is kept for the
    output only: it is not part of the identity, so the same issuer under
    two labels of one bucket nets (Article 325g(1) and (2)).
    """

    bucket: str
    label: str = field(compare=False)
    name: str = ""


@dataclass(frozen=True)
class NetCurvature:
    """The net upward and downward curvature risk positions of a risk factor."""

    factor: CurvatureFactor
    cvr_up: float
    cvr_down: float


@dataclass(frozen=True)
class CurvatureBucket:
    """K_b and S_b of one bucket in one scenario."""

    bucket: str
    label: str
    k_up: float
    k_down: float
    k_b: float
    side: str
    tie: bool
    s_b: float
    other: bool
    outside: bool
    factors: int = 0  # the net risk factors of the bucket


@dataclass(frozen=True)
class CurvatureClass:
    """The curvature charge of one risk class in one scenario."""

    risk_class: str
    scenario: str
    capital: float
    floored: bool
    buckets: tuple[CurvatureBucket, ...]


# --------------------------------------------------------------------------
# Article 325g(4) and (6): psi and the choice between K_b+ and K_b-
# --------------------------------------------------------------------------


def psi(x: float, y: float) -> float:
    """psi(x, y) of Article 325g(4) and (6): 0 where x < 0 and y < 0, else 1."""
    return 0.0 if x < 0.0 and y < 0.0 else 1.0


def k_side(cvrs: Sequence[float], rho: Sequence[Sequence[float]]) -> float:
    """K_b+ or K_b- of Article 325g(4).

    sqrt(max(0, sum_k max(CVR_k, 0)^2
                + sum_k sum_{l != k} rho_kl CVR_k CVR_l psi(CVR_k, CVR_l))).
    The cross terms use the signed CVR; psi removes a pair of two negative
    positions. ``rho[k][j]`` is the curvature correlation of the scenario.
    """
    total = sum(max(c, 0.0) ** 2 for c in cvrs)
    for k, ck in enumerate(cvrs):
        for j, cj in enumerate(cvrs):
            if j != k:
                total += rho[k][j] * ck * cj * psi(ck, cj)
    return math.sqrt(max(0.0, total))


def select_k(k_up: float, k_down: float, sum_up: float, sum_down: float) -> tuple[float, str, bool]:
    """K_b of Article 325g(4) and the side ("UP" or "DOWN") that S_b follows.

    max(K_b+, K_b-) where K_b+ != K_b-; K_b+ where K_b+ = K_b- and
    sum_k CVR_k+ > sum_k CVR_k-; K_b- otherwise. Returns (K_b, side, tie).
    """
    tie = math.isclose(k_up, k_down, rel_tol=TIE_TOLERANCE, abs_tol=TIE_TOLERANCE)
    if not tie:
        return (k_up, "UP", False) if k_up > k_down else (k_down, "DOWN", False)
    if sum_up > sum_down:
        return k_up, "UP", True
    return k_down, "DOWN", True


# --------------------------------------------------------------------------
# Risk class specifications
# --------------------------------------------------------------------------


class CurvatureSpec:
    """The curvature risk factors and correlations of one risk class.

    ``delta`` is the delta specification of the same risk class: Article
    325ax(4) reuses its buckets and Article 325ay(5) squares its
    correlations.
    """

    risk_class: str = ""
    delta_spec: type[RiskClassSpec] = RiskClassSpec

    def __init__(self, settings: CurvatureSettings) -> None:
        self.settings = settings
        self.delta = self.delta_spec(settings.base)

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        """Map a row to its curvature risk factor."""
        raise NotImplementedError

    def divisor(self, row: CurvatureRow) -> float:
        """The divisor of the CVR of a row (1 except for FX)."""
        return 1.0

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        """The delta correlation of two different curvature risk factors of
        one bucket, with tenor and basis components equal to 1."""
        raise NotImplementedError

    def rho(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        """Article 325ay(5): the square of the delta correlation."""
        return self.rho_delta(a, b) ** 2

    def gamma(self, b: str, c: str) -> float:
        """Article 325ay(5): the square of the delta cross-bucket correlation."""
        return self.delta.gamma(b, c) ** 2

    def is_other(self, bucket: str) -> bool:
        """Article 325g(5): K_b from the summed positive positions."""
        return bucket in OTHER_BUCKETS.get(self.risk_class, frozenset())

    def is_outside(self, bucket: str) -> bool:
        """K_b added outside the square root (Article 325ao(2))."""
        return False

    def sort_key(self, bucket: str) -> tuple[int, str]:
        """Order of the buckets in the output."""
        return self.delta.sort_key(bucket)


class GirrCurvature(CurvatureSpec):
    """GIRR curvature: Articles 325l(8), (9), 325ag and 325ay(5).

    One risk factor per currency: the yield curves of a currency are one
    risk factor and there is one net sensitivity per bucket (325l(9)), so
    no intra-bucket correlation arises. Inflation and cross-currency basis
    have no curvature (325l(9), second subparagraph).
    """

    risk_class = "GIRR"
    delta_spec = GirrSpec

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        if row.sub_type not in ("", "YIELD"):
            raise ValueError(f"row {row.id}: no GIRR curvature for sub_type {row.sub_type} (Article 325l(9))")
        ccy = map_currency(row.bucket, self.settings.base)
        return CurvatureFactor(ccy, ccy, ccy)

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        raise ValueError("a GIRR curvature bucket holds a single risk factor (Article 325l(9))")


class CsrNonSecCurvature(CurvatureSpec):
    """CSR non-securitization curvature: Articles 325m(3), (4), 325ai, 325aj.

    One risk factor per issuer curve, whether inferred from bonds or CDS
    (325m(4)); rho = rho(name)^2, rho(name) of Article 325ai(1) as amended
    by CRR3 (35 % in buckets 1 to 18, 80 % in the index buckets 19 and 20).
    Bucket 10 is one bucket (10A and 10B only split the delta weight).
    """

    risk_class = "CSR_NS"
    delta_spec: type[RiskClassSpec] = CsrNonSecSpec
    weights: Mapping[str, float] = CSR_NS_RW

    def aggregation_bucket(self, label: str) -> str:
        return "10" if label in ("10", "10A", "10B") else label

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        valid = set(self.weights) | {self.aggregation_bucket(label) for label in self.weights}
        if row.bucket not in valid:
            raise ValueError(f"row {row.id}: unknown {row.risk_class} bucket {row.bucket}")
        if row.sub_type not in ("", "BOND", "CDS"):
            raise ValueError(f"row {row.id}: unknown CSR sub_type {row.sub_type}")
        if not row.qualifier:
            raise ValueError(f"row {row.id}: {row.risk_class} curvature needs an issuer")
        return CurvatureFactor(self.aggregation_bucket(row.bucket), row.bucket, row.qualifier)

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        if a.name == b.name:
            return 1.0
        return CSR_NAME_CORR if 1 <= _bucket_number(a.bucket) <= 18 else CSR_INDEX_NAME_CORR


class CsrCtpCurvature(CsrNonSecCurvature):
    """CSR securitization in the ACTP: Articles 325n(3)(c), (4) and 325al.

    One risk factor per issuer of the underlying exposures (325n(4)); the
    correlations of Article 325ai and 325aj apply (325al), the basis
    component not arising once bond and CDS curves are one risk factor.
    """

    risk_class = "CSR_SEC_CTP"
    delta_spec = CsrCtpSpec
    weights = CSR_CTP_RW

    def aggregation_bucket(self, label: str) -> str:
        return label


class CsrNctpCurvature(CurvatureSpec):
    """CSR securitization not in the ACTP: Articles 325n(5)(c), 325an, 325ao.

    One risk factor per tranche curve; rho = rho(tranche)^2 = 40 %^2
    (325an(1)); gamma = 0 (325ao(1)); bucket 25 outside the square root
    when ``csr_sec_other_added`` is set (325ao(2)).
    """

    risk_class = "CSR_SEC_NCTP"
    delta_spec = CsrNctpSpec

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        if row.bucket not in CSR_NCTP_RW:
            raise ValueError(f"row {row.id}: unknown CSR_SEC_NCTP bucket {row.bucket}")
        if row.sub_type not in ("", "BOND", "CDS"):
            raise ValueError(f"row {row.id}: unknown CSR sub_type {row.sub_type}")
        if not row.qualifier:
            raise ValueError(f"row {row.id}: CSR_SEC_NCTP curvature needs a tranche")
        return CurvatureFactor(row.bucket, row.bucket, row.qualifier)

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        return 1.0 if a.name == b.name else NCTP_TRANCHE_CORR

    def is_outside(self, bucket: str) -> bool:
        return bucket == "25" and self.settings.base.csr_sec_other_added


class EquityCurvature(CurvatureSpec):
    """Equity curvature: Articles 325o(4), 325aq(2), 325ar and 325ay(5).

    The risk factors are the equity spot prices; there is no curvature for
    equity repo rates (325o(4)).
    """

    risk_class = "EQ"
    delta_spec = EquitySpec

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        if row.bucket not in EQ_SPOT_RW:
            raise ValueError(f"row {row.id}: unknown EQ bucket {row.bucket}")
        if row.sub_type not in ("", "SPOT"):
            raise ValueError(f"row {row.id}: no equity curvature for sub_type {row.sub_type} (Article 325o(4))")
        if not row.qualifier:
            raise ValueError(f"row {row.id}: EQ curvature needs an issuer")
        return CurvatureFactor(row.bucket, row.bucket, row.qualifier)

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        # Article 325aq(2) as amended by Delegated Regulation (EU) 2021/424.
        return 1.0 if a.name == b.name else _equity_base_corr(_bucket_number(a.bucket))


class CommodityCurvature(CurvatureSpec):
    """Commodity curvature: Articles 325p(4), 325at, 325au and 325ay(5).

    One risk factor per commodity type; delivery locations are not
    distinguished (325p(4)); rho = rho(commodity)^2 of Table 10.
    """

    risk_class = "COM"
    delta_spec = CommoditySpec

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        if row.bucket not in COM_RW:
            raise ValueError(f"row {row.id}: unknown COM bucket {row.bucket}")
        if not row.qualifier:
            raise ValueError(f"row {row.id}: COM curvature needs a commodity")
        return CurvatureFactor(row.bucket, row.bucket, row.qualifier)

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        return 1.0 if a.name == b.name else COM_COMMODITY_CORR[a.bucket]


class FxCurvature(CurvatureSpec):
    """FX curvature: Articles 325q(1), (3), (4), (5), (6) and 325aw.

    One bucket per currency pair of the row currency and the reporting
    currency, holding a single risk factor (325q(1) and (3)).
    """

    risk_class = "FX"
    delta_spec = FxSpec

    def factor(self, row: CurvatureRow) -> CurvatureFactor:
        ccy = map_currency(row.bucket, self.settings.base)
        if ccy == self.settings.base.reporting_ccy:
            raise ValueError(f"row {row.id}: FX curvature of the reporting currency {ccy}")
        if row.sub_type:
            raise ValueError(f"row {row.id}: FX curvature takes no sub_type")
        return CurvatureFactor(ccy, ccy, ccy)

    def divisor(self, row: CurvatureRow) -> float:
        # Article 325q(6): all FX risk factors, reporting currency included.
        if self.settings.fx_divisor_all_on:
            return FX_CURVATURE_DIVISOR
        # Article 325q(5): only an underlying that does not reference the
        # reporting currency.
        if self.settings.fx_divisor_on and not row.references_reporting_ccy:
            return FX_CURVATURE_DIVISOR
        return 1.0

    def rho_delta(self, a: CurvatureFactor, b: CurvatureFactor) -> float:
        raise ValueError("an FX curvature bucket holds a single risk factor (Article 325q(1))")


CURVATURE_SPECS: dict[str, type[CurvatureSpec]] = {
    "GIRR": GirrCurvature,
    "CSR_NS": CsrNonSecCurvature,
    "CSR_SEC_NCTP": CsrNctpCurvature,
    "CSR_SEC_CTP": CsrCtpCurvature,
    "EQ": EquityCurvature,
    "COM": CommodityCurvature,
    "FX": FxCurvature,
}


# --------------------------------------------------------------------------
# Aggregation (Article 325g)
# --------------------------------------------------------------------------


def net_positions(spec: CurvatureSpec, rows: Iterable[CurvatureRow]) -> dict[str, list[NetCurvature]]:
    """Net the CVR per risk factor (Article 325g(1) and (2)), after the divisor."""
    up: dict[CurvatureFactor, float] = {}
    down: dict[CurvatureFactor, float] = {}
    labels: dict[CurvatureFactor, set[str]] = {}
    for row in rows:
        factor = spec.factor(row)
        divisor = spec.divisor(row)
        up[factor] = up.get(factor, 0.0) + row.cvr_up / divisor
        down[factor] = down.get(factor, 0.0) + row.cvr_down / divisor
        labels.setdefault(factor, set()).add(factor.label)
    buckets: dict[str, list[NetCurvature]] = {}
    for factor in up:
        shown = CurvatureFactor(factor.bucket, "+".join(sorted(labels[factor])), factor.name)
        buckets.setdefault(factor.bucket, []).append(NetCurvature(shown, up[factor], down[factor]))
    return buckets


def bucket_result(spec: CurvatureSpec, bucket: str, factors: Sequence[NetCurvature],
                  scenario: str) -> CurvatureBucket:
    """K_b (Article 325g(4) or (5)) and S_b (Article 325g(6)) of a bucket."""
    ups = [f.cvr_up for f in factors]
    downs = [f.cvr_down for f in factors]
    other = spec.is_other(bucket)
    if other:
        # Article 325g(5).
        k_up = sum(max(c, 0.0) for c in ups)
        k_down = sum(max(c, 0.0) for c in downs)
    else:
        n = len(factors)
        rho = [[1.0] * n for _ in range(n)]
        for k in range(n):
            for j in range(n):
                if k != j:
                    rho[k][j] = scenario_correlation(spec.rho(factors[k].factor, factors[j].factor), scenario,
                                                     spec.settings.base)
        k_up = k_side(ups, rho)
        k_down = k_side(downs, rho)
    k_b, side, tie = select_k(k_up, k_down, sum(ups), sum(downs))
    s_b = sum(ups) if side == "UP" else sum(downs)
    return CurvatureBucket(
        bucket=bucket,
        label="+".join(sorted({f.factor.label for f in factors})),
        k_up=k_up,
        k_down=k_down,
        k_b=k_b,
        side=side,
        tie=tie,
        s_b=s_b,
        other=other,
        outside=spec.is_outside(bucket),
        factors=len(factors),
    )


def aggregate(spec: CurvatureSpec, risk_class: str, buckets: Mapping[str, Sequence[NetCurvature]],
              scenario: str) -> CurvatureClass:
    """The risk class curvature charge of Article 325g(6) in one scenario.

    sqrt(max(0, sum_b K_b^2 + sum_b sum_{c != b} gamma_bc S_b S_c psi(S_b, S_c))),
    plus K_b of a bucket added outside the square root (Article 325ao(2)).
    """
    keys = sorted(buckets, key=spec.sort_key)
    results = [bucket_result(spec, b, buckets[b], scenario) for b in keys]
    inside = [r for r in results if not r.outside]
    total = sum(r.k_b ** 2 for r in inside)
    for rb in inside:
        for rc in inside:
            if rb.bucket != rc.bucket:
                gamma = scenario_correlation(spec.gamma(rb.bucket, rc.bucket), scenario, spec.settings.base)
                total += gamma * rb.s_b * rc.s_b * psi(rb.s_b, rc.s_b)
    capital = math.sqrt(max(0.0, total)) + sum(r.k_b for r in results if r.outside)
    return CurvatureClass(risk_class, scenario, capital, total < 0.0, tuple(results))


def compute(rows: Iterable[CurvatureRow], settings: CurvatureSettings) -> list[CurvatureClass]:
    """Curvature charge of every risk class present in every scenario.

    Article 325g(7): only the risk classes to which at least one curvature
    risk factor belongs.
    """
    by_class: dict[str, list[CurvatureRow]] = {rc: [] for rc in RISK_CLASSES}
    for row in rows:
        if row.risk_class not in by_class:
            raise ValueError(f"row {row.id}: unknown risk class {row.risk_class}")
        by_class[row.risk_class].append(row)
    results: list[CurvatureClass] = []
    for risk_class in RISK_CLASSES:
        if not by_class[risk_class]:
            continue
        spec = CURVATURE_SPECS[risk_class](settings)
        buckets = net_positions(spec, by_class[risk_class])
        for scenario in SCENARIOS:
            results.append(aggregate(spec, risk_class, buckets, scenario))
    return results


def total_curvature(results: Iterable[CurvatureClass], scenario: str) -> float:
    """Article 325g(7): the sum of the risk class charges of a scenario."""
    return sum(r.capital for r in results if r.scenario == scenario)


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def _bool(value: str | None) -> bool:
    return (value or "").strip().upper() in ("TRUE", "1", "YES")


def read_curvature_settings(params_csv: Path) -> CurvatureSettings:
    """Read the settings rows of params.csv, with the FX curvature divisor."""
    values: dict[str, str] = {}
    with params_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.reader(handle):
            if len(record) >= 3 and record[0] == "settings":
                values[record[1]] = record[2]
    return CurvatureSettings(
        base=read_settings(params_csv),
        fx_divisor_on=_bool(values.get("fx_curv_divisor_on")),
        fx_divisor_all_on=_bool(values.get("fx_curv_divisor_all_on")),
    )


def read_rejected(manifest_json: Path, component: str = "curvature") -> set[str]:
    """The row IDs of a component that the manifest lists as rejected."""
    if not manifest_json.exists():
        return set()
    manifest = json.loads(manifest_json.read_text(encoding="utf-8"))
    rejected = manifest.get("rejected", {})
    if isinstance(rejected, dict):
        return {str(item) for item in rejected.get(component, [])}
    return set()


def read_curvature(curvature_csv: Path, rejected: set[str]) -> list[CurvatureRow]:
    """Read curvature.csv, skipping the rejected rows."""
    rows: list[CurvatureRow] = []
    with curvature_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.DictReader(handle):
            if record["id"] in rejected:
                continue
            rows.append(
                CurvatureRow(
                    id=record["id"],
                    risk_class=record["risk_class"].strip().upper(),
                    bucket=record["bucket"].strip().upper(),
                    qualifier=(record.get("qualifier") or "").strip().upper(),
                    sub_type=(record.get("sub_type") or "").strip().upper(),
                    cvr_up=float(record["cvr_up"]),
                    cvr_down=float(record["cvr_down"]),
                    references_reporting_ccy=_bool(record.get("references_reporting_ccy")),
                )
            )
    return rows


HEADER = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]


def result_rows(results: Iterable[CurvatureClass]) -> list[list[str]]:
    """The output rows in the results format of the benchmark.

    The K_b note names the side chosen by Article 325g(4) (``UP`` or
    ``DOWN``, with ``TIE`` where K_b+ = K_b-) and the ``OTHER`` and
    ``OUTSIDE`` buckets; the risk class note is ``FLOOR`` where the sum
    under the square root of Article 325g(6) is negative.
    """
    out: list[list[str]] = []
    for result in results:
        out.append(["risk_class", result.risk_class, "CURVATURE", result.scenario, "", "", "capital",
                    repr(result.capital), "FLOOR" if result.floored else ""])
        for bucket in result.buckets:
            flags = [n for n, flag in (("OTHER", bucket.other), ("OUTSIDE", bucket.outside)) if flag]
            k_note = ";".join([bucket.side] + (["TIE"] if bucket.tie else []) + flags)
            prefix = ["bucket", result.risk_class, "CURVATURE", result.scenario, bucket.label, ""]
            out.append(prefix + ["K_b", repr(bucket.k_b), k_note])
            out.append(prefix + ["S_b", repr(bucket.s_b), ";".join(flags)])
            out.append(prefix + ["risk_factors", str(bucket.factors), ""])
    return out


def run_case(case_dir: Path, out_csv: Path) -> list[CurvatureClass]:
    """Compute a case folder and write its results."""
    settings = read_curvature_settings(case_dir / "params.csv")
    rejected = read_rejected(case_dir / "manifest.json")
    rows = read_curvature(case_dir / "curvature.csv", rejected)
    results = compute(rows, settings)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(result_rows(results))
    return results


def main(argv: Sequence[str]) -> int:
    """Command line entry point."""
    if len(argv) != 2:
        print("usage: analytical_curvature.py CASE_DIR OUT_CSV", file=sys.stderr)
        return 2
    run_case(Path(argv[0]), Path(argv[1]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
