# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the FRTB vega capital charge (EU CRR3).

The module reads a benchmark case (``vega.csv``, the ``settings`` rows of
``params.csv`` and the rejected vega row IDs of ``manifest.json``) and
computes, for every risk class and correlation scenario, the weighted
sensitivities, K_b and S_b per bucket and the risk class vega charge.

Every rule below is taken from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) as inserted by Regulation (EU) 2019/876:
  Article 325f (aggregation, shared by delta and vega), Article 325h
  (correlation scenarios), Articles 325l(7), 325m(2), 325n(3)(b) and
  325n(5)(b), 325o(3), 325p(3) and 325q(2) (vega risk factors and their
  option maturities), Article 325s (vega sensitivity and the longest
  maturity for options without one) and Article 325ay (vega correlations);
* Delegated Regulation (EU) 2021/424: Article 325h(2)(c) (the low
  correlations scenario) and Article 325ax(3), Table 11 (liquidity horizon
  and risk weight per risk class);
* Regulation (EU) 2024/1623 (CRR3): Article 325ax(1) and (2), Table 1 (the
  vega risk weights, which replace the liquidity-horizon formula of the
  former Article 325ax(3), now deleted) and Article 325q(2) (FX vega risk
  factors);
* the delta buckets, delta intra-bucket correlations and cross-bucket
  correlations, which Article 325ax(1) and Article 325ay(2) and (3) reuse,
  are imported from ``analytical_delta`` (Articles 325af-325aw).

Usage: ``python tests/analytical_vega.py CASE_DIR OUT_CSV [--underlying=total]``.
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
    FX_GAMMA,
    GIRR_CURVE_CORR,
    GIRR_INFLATION_CORR,
    NCTP_TRANCHE_CORR,
    RISK_CLASSES,
    SCENARIOS,
    BucketResult,
    ClassResult,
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

# Articles 325l(7), 325m(2), 325n(3)(b), 325n(5)(b), 325o(3), 325p(3) and
# 325q(2) (CRR3): every vega risk factor is mapped to one of these option
# maturities; GIRR also maps the residual maturity of the underlying to them.
VEGA_MATURITIES: frozenset[float] = frozenset({0.5, 1.0, 3.0, 5.0, 10.0})
# Article 325s(2): an option without a maturity is mapped to the longest
# prescribed maturity.
LONGEST_MATURITY = 10.0
# Article 325ay(1): alpha of the option-maturity and underlying-maturity
# correlations.
VEGA_ALPHA = 0.01

# Former Article 325ax(3) (Regulation (EU) 2019/876), with Table 11 as
# replaced by Delegated Regulation (EU) 2021/424:
#     RW_k = min(RW_sigma * sqrt(LH_risk class) / sqrt(10); 100 %)
# with RW_sigma = 55 %. CRR3 (Regulation (EU) 2024/1623, Article 325ax(2))
# deletes paragraph 3 and states the resulting weights directly in Table 1;
# the CRR3 table is the one applied, the formula is kept as a cross-check.
RW_SIGMA = 0.55
LH_BASE_DAYS = 10.0
VEGA_RW_CAP = 1.0

# Delegated Regulation (EU) 2021/424, Article 325ax(3), Table 11: the
# regulatory liquidity horizon (days) of each vega sub-category.
VEGA_LIQUIDITY_HORIZON: dict[str, float] = {
    "GIRR": 60.0,
    "CSR_NS": 120.0,
    "CSR_SEC_CTP": 120.0,
    "CSR_SEC_NCTP": 120.0,
    "EQ_LARGE_CAP_AND_INDICES": 20.0,
    "EQ_SMALL_CAP_AND_OTHER_SECTOR": 60.0,
    "COM": 120.0,
    "FX": 40.0,
}

# CRR3 Article 325ax(2), Table 1 (identical to the risk weight column of
# Table 11 of Delegated Regulation (EU) 2021/424).
VEGA_RW_TABLE: dict[str, float] = {
    "GIRR": 1.00,
    "CSR_NS": 1.00,
    "CSR_SEC_CTP": 1.00,
    "CSR_SEC_NCTP": 1.00,
    "EQ_LARGE_CAP_AND_INDICES": 0.7778,
    "EQ_SMALL_CAP_AND_OTHER_SECTOR": 1.00,
    "COM": 1.00,
    "FX": 1.00,
}

# Equity buckets of Article 325ap(1), Table 8 (Delegated Regulation (EU)
# 2021/424) mapped to the two equity rows of Table 1 / Table 11:
# * buckets 1 to 8, "Large" market capitalisation -> large cap (LH 20);
# * buckets 9 and 10, "Small" market capitalisation -> small cap (LH 60);
# * bucket 11, "Other sector" -> other sector (LH 60);
# * bucket 12, "Large market cap, advanced economy indices", and bucket 13,
#   "Other indices" -> indices (LH 20).
# Ambiguity: bucket 13 may hold small-cap or emerging-market indices, whose
# underlying names would fall under "small cap"; Table 1 names "indices"
# without any qualification, so both index buckets take the index weight.
EQ_VEGA_SUBCATEGORY: dict[str, str] = {
    **{str(b): "EQ_LARGE_CAP_AND_INDICES" for b in range(1, 9)},
    "9": "EQ_SMALL_CAP_AND_OTHER_SECTOR",
    "10": "EQ_SMALL_CAP_AND_OTHER_SECTOR",
    "11": "EQ_SMALL_CAP_AND_OTHER_SECTOR",
    "12": "EQ_LARGE_CAP_AND_INDICES",
    "13": "EQ_LARGE_CAP_AND_INDICES",
}


def liquidity_horizon_weight(lh_days: float) -> float:
    """The former Article 325ax(3) formula: min(55 % * sqrt(LH / 10); 100 %)."""
    return min(RW_SIGMA * math.sqrt(lh_days) / math.sqrt(LH_BASE_DAYS), VEGA_RW_CAP)


def vega_risk_weights() -> dict[tuple[str, str], float]:
    """The vega risk weight per (risk class, bucket), "*" for every bucket.

    CRR3 Article 325ax(2), Table 1. The weight does not depend on the bucket
    except for equity, where it follows the market capitalisation of Article
    325ap, Table 8 (see ``EQ_VEGA_SUBCATEGORY``). Neither the sqrt(2)
    divisor of Article 325ae(3) (GIRR) nor that of Article 325av(4) (FX)
    applies: both divide the delta risk weights of those Articles only.
    """
    table: dict[tuple[str, str], float] = {
        ("GIRR", "*"): VEGA_RW_TABLE["GIRR"],
        ("CSR_NS", "*"): VEGA_RW_TABLE["CSR_NS"],
        ("CSR_SEC_NCTP", "*"): VEGA_RW_TABLE["CSR_SEC_NCTP"],
        ("CSR_SEC_CTP", "*"): VEGA_RW_TABLE["CSR_SEC_CTP"],
        ("COM", "*"): VEGA_RW_TABLE["COM"],
        ("FX", "*"): VEGA_RW_TABLE["FX"],
    }
    for bucket, subcategory in EQ_VEGA_SUBCATEGORY.items():
        table[("EQ", bucket)] = VEGA_RW_TABLE[subcategory]
    return table


def vega_risk_weight(risk_class: str, bucket: str) -> float:
    """The risk weight of a vega risk factor of a risk class and bucket."""
    table = vega_risk_weights()
    if (risk_class, bucket) in table:
        return table[(risk_class, bucket)]
    if (risk_class, "*") in table:
        return table[(risk_class, "*")]
    raise ValueError(f"no vega risk weight for {risk_class} bucket {bucket}")


# --------------------------------------------------------------------------
# Data structures
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class VegaSettings:
    """The case settings of the delta module plus the vega-specific ones.

    ``underlying`` says how the GIRR underlying maturity column is read:
    ``RESIDUAL`` (the default) takes it as the residual maturity of the
    underlying at the expiry of the option, the coordinate of Article
    325l(7)(b)(ii) and the T^U of Article 325ay(1); ``TOTAL`` takes it as
    the maturity of the underlying, so that T^U = underlying - option.
    """

    base: Settings = field(default_factory=Settings)
    alpha: float = VEGA_ALPHA
    underlying: str = "RESIDUAL"


@dataclass(frozen=True)
class VegaRow:
    """One row of vega.csv."""

    id: str
    risk_class: str
    bucket: str
    qualifier: str
    sub_type: str
    option_maturity: float | None
    underlying_maturity: float | None
    sensitivity: float


@dataclass(frozen=True)
class VegaFactor:
    """A vega risk factor: the identity under which sensitivities net."""

    bucket: str
    label: str
    kind: str
    name: str
    option_maturity: float
    underlying_maturity: float | None
    rw: float


@dataclass(frozen=True)
class WeightedVega:
    """A vega risk factor with its net sensitivity and weighted sensitivity."""

    factor: VegaFactor
    net: float
    ws: float


# --------------------------------------------------------------------------
# Correlations (Article 325ay)
# --------------------------------------------------------------------------


def maturity_correlation(t_k: float, t_l: float, alpha: float = VEGA_ALPHA) -> float:
    """exp(-alpha * |T_k - T_l| / min(T_k; T_l)) of Article 325ay(1).

    The same form gives rho(option maturity) with the option maturities and
    rho(underlying maturity) with the residual maturities of the underlyings.
    """
    if math.isclose(t_k, t_l):
        return 1.0
    shorter = min(t_k, t_l)
    if shorter <= 0.0:
        # A zero residual maturity against a positive one: the exponent is
        # minus infinity.
        return 0.0
    return math.exp(-alpha * abs(t_k - t_l) / shorter)


def _vertex(value: float | None, row: VegaRow, what: str) -> float:
    """Map a maturity to its vega vertex; an off-vertex value is an error.

    The vega Articles prescribe the vertices but, unlike Article 325l(1) for
    delta GIRR, no method to split an off-vertex maturity, so the input must
    already be mapped to a vertex.
    """
    if value is None or not any(math.isclose(value, v) for v in VEGA_MATURITIES):
        raise ValueError(f"row {row.id}: {what} {value} is not a vega vertex of {row.risk_class}")
    return min(VEGA_MATURITIES, key=lambda v: abs(v - value))


def _option_vertex(row: VegaRow) -> float:
    # Article 325s(2): an option without a maturity takes the longest one.
    value = LONGEST_MATURITY if row.option_maturity is None else row.option_maturity
    return _vertex(value, row, "option maturity")


class VegaSpec:
    """The vega risk factors, weights and correlations of one risk class.

    ``delta`` is the delta specification of the same risk class: Article
    325ax(1) reuses its buckets and Article 325ay(3) its cross-bucket
    correlations; the other-sector buckets keep their delta treatment.
    """

    delta_spec: type[RiskClassSpec] = RiskClassSpec

    def __init__(self, settings: VegaSettings) -> None:
        self.settings = settings
        self.delta = self.delta_spec(settings.base)

    def factor(self, row: VegaRow) -> VegaFactor:
        """Map a row to its vega risk factor."""
        raise NotImplementedError

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        """rho(DELTA) of Article 325ay(2): the delta correlation of the bucket,
        without its tenor component, which the option maturity replaces."""
        raise NotImplementedError

    def rho(self, a: VegaFactor, b: VegaFactor) -> float:
        """Article 325ay(2): min(rho(DELTA) * rho(option maturity); 1)."""
        option = maturity_correlation(a.option_maturity, b.option_maturity, self.settings.alpha)
        return min(self.rho_delta(a, b) * option, 1.0)

    def gamma(self, b: str, c: str) -> float:
        """Article 325ay(3): the delta cross-bucket correlation."""
        return self.delta.gamma(b, c)

    def is_other(self, bucket: str) -> bool:
        """Other-sector bucket: K_b is the sum of absolute weighted sensitivities."""
        return self.delta.is_other(bucket)

    def is_outside(self, bucket: str) -> bool:
        """K_b added outside the square root (Article 325ao(2))."""
        return self.delta.is_outside(bucket)

    def sort_key(self, bucket: str) -> tuple[int, str]:
        """Order of the buckets in the output."""
        return self.delta.sort_key(bucket)


class GirrVega(VegaSpec):
    """GIRR vega: Articles 325l(1), (5), (6), (7) and 325ay(1).

    One bucket per currency. A yield vega risk factor is the implied
    volatility of the risk-free rates of the currency at an option maturity
    and a residual underlying maturity. Article 325ay(1) gives no curve
    dimension, so the yield curves of one currency share their vega risk
    factors (two curves at the same maturities would correlate at 100 %,
    which is the same as netting them). Inflation and cross-currency basis
    vega risk factors (Article 325l(1): GIRR includes inflation and
    cross-currency basis risk) have an option maturity only.
    """

    delta_spec = GirrSpec

    def factor(self, row: VegaRow) -> VegaFactor:
        ccy = map_currency(row.bucket, self.settings.base)
        rw = vega_risk_weight("GIRR", ccy)
        option = _option_vertex(row)
        kind = row.sub_type or "YIELD"
        if kind == "YIELD":
            underlying = self._underlying(row, option)
            return VegaFactor(ccy, ccy, kind, "", option, underlying, rw)
        if row.underlying_maturity is not None:
            raise ValueError(f"row {row.id}: GIRR {kind} vega takes no underlying maturity")
        if kind == "INFLATION":
            # Article 325l(5): inflation is one risk factor per currency; the
            # settings can keep one per inflation curve, as for delta.
            per_currency = self.settings.base.girr_inflation_factor.upper() == "CURRENCY"
            name = "INFLATION" if per_currency else row.qualifier
            return VegaFactor(ccy, ccy, kind, name, option, None, rw)
        if kind == "XCCY":
            # Article 325l(6): basis over the euro or over the US dollar.
            base = map_currency(row.qualifier, self.settings.base)
            if base not in ("EUR", "USD") or base == ccy:
                raise ValueError(f"row {row.id}: cross-currency basis of {ccy} over {base!r}")
            return VegaFactor(ccy, ccy, kind, base, option, None, rw)
        raise ValueError(f"row {row.id}: unknown GIRR sub_type {kind}")

    def _underlying(self, row: VegaRow, option: float) -> float:
        """T^U of Article 325ay(1): residual maturity of the underlying."""
        underlying = _vertex(row.underlying_maturity, row, "underlying maturity")
        if self.settings.underlying.upper() == "TOTAL":
            if underlying < option:
                raise ValueError(f"row {row.id}: underlying maturity shorter than the option maturity")
            # Article 325l(7)(a): aligned maturities give a residual of zero.
            return underlying - option
        return underlying

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        """The delta correlation between the GIRR risk factor types.

        Article 325ay(1) only covers yield vega (it needs an underlying
        maturity). For pairs involving inflation or cross-currency basis
        vega, the structure of Article 325ay(2) is followed: the delta
        correlation of the corresponding delta risk factors, Article
        325af(4) (40 % against inflation) and 325af(5) (0 % for a
        cross-currency basis against any other risk factor), times the
        option-maturity correlation.
        """
        if a.kind == "XCCY" or b.kind == "XCCY":
            return 1.0 if a.kind == b.kind and a.name == b.name else 0.0
        if a.kind != b.kind:
            return GIRR_INFLATION_CORR
        if a.kind == "INFLATION":
            # Only reached with one inflation risk factor per curve: Article
            # 325af(1), different curves.
            return 1.0 if a.name == b.name else GIRR_CURVE_CORR
        return 1.0

    def rho(self, a: VegaFactor, b: VegaFactor) -> float:
        option = maturity_correlation(a.option_maturity, b.option_maturity, self.settings.alpha)
        if a.kind == "YIELD" and b.kind == "YIELD":
            assert a.underlying_maturity is not None and b.underlying_maturity is not None
            underlying = maturity_correlation(a.underlying_maturity, b.underlying_maturity, self.settings.alpha)
            # Article 325ay(1): min(rho(option) * rho(underlying); 1).
            return min(option * underlying, 1.0)
        return min(self.rho_delta(a, b) * option, 1.0)


class CsrNonSecVega(VegaSpec):
    """CSR non-securitisation vega: Articles 325m(2), 325ai and 325ay(2).

    One risk factor per issuer and option maturity: Article 325m(2) infers
    the implied volatilities as in paragraph 1, one rate per issuer whether
    from bonds or CDS, so the bond and CDS sub-types share a risk factor and
    rho(basis) does not arise; rho(tenor) is replaced by the option-maturity
    correlation, leaving rho(name) (Article 325ai(1) as amended by CRR3).
    """

    delta_spec: type[RiskClassSpec] = CsrNonSecSpec
    weights: Mapping[str, float] = CSR_NS_RW
    risk_class = "CSR_NS"

    def aggregation_bucket(self, label: str) -> str:
        """Bucket 10 is one bucket (10A and 10B only split the delta weight)."""
        return "10" if label in ("10", "10A", "10B") else label

    def factor(self, row: VegaRow) -> VegaFactor:
        valid = set(self.weights) | {self.aggregation_bucket(label) for label in self.weights}
        if row.bucket not in valid:
            raise ValueError(f"row {row.id}: unknown {row.risk_class} bucket {row.bucket}")
        if row.sub_type not in ("", "BOND", "CDS"):
            raise ValueError(f"row {row.id}: unknown CSR sub_type {row.sub_type}")
        bucket = self.aggregation_bucket(row.bucket)
        rw = vega_risk_weight(self.risk_class, bucket)
        return VegaFactor(bucket, row.bucket, "CS", row.qualifier, _option_vertex(row), None, rw)

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        if a.name == b.name:
            return 1.0
        return CSR_NAME_CORR if 1 <= _bucket_number(a.bucket) <= 18 else CSR_INDEX_NAME_CORR


class CsrCtpVega(CsrNonSecVega):
    """CSR securitisation in the ACTP: Articles 325n(3)(b), 325al and 325ay(2)."""

    delta_spec = CsrCtpSpec
    weights = CSR_CTP_RW
    risk_class = "CSR_SEC_CTP"

    def aggregation_bucket(self, label: str) -> str:
        return label


class CsrNctpVega(VegaSpec):
    """CSR securitisation not in the ACTP: Articles 325n(5)(b), 325an, 325ao."""

    delta_spec = CsrNctpSpec

    def factor(self, row: VegaRow) -> VegaFactor:
        if row.bucket not in CSR_NCTP_RW:
            raise ValueError(f"row {row.id}: unknown CSR_SEC_NCTP bucket {row.bucket}")
        if row.sub_type not in ("", "BOND", "CDS"):
            raise ValueError(f"row {row.id}: unknown CSR sub_type {row.sub_type}")
        rw = vega_risk_weight("CSR_SEC_NCTP", row.bucket)
        return VegaFactor(row.bucket, row.bucket, "CS", row.qualifier, _option_vertex(row), None, rw)

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        # Article 325an(1): rho(tranche); tenor replaced, basis not arising.
        return 1.0 if a.name == b.name else NCTP_TRANCHE_CORR


class EquityVega(VegaSpec):
    """Equity vega: Articles 325o(3), 325aq and 325ay(2).

    The risk factors are the implied volatilities of equity spot prices;
    Article 325o(3): there is no vega risk for equity repo rates.
    """

    delta_spec = EquitySpec

    def factor(self, row: VegaRow) -> VegaFactor:
        if row.bucket not in EQ_SPOT_RW:
            raise ValueError(f"row {row.id}: unknown EQ bucket {row.bucket}")
        if row.sub_type not in ("", "SPOT"):
            raise ValueError(f"row {row.id}: equity vega has no sub_type {row.sub_type} (Article 325o(3))")
        rw = vega_risk_weight("EQ", row.bucket)
        return VegaFactor(row.bucket, row.bucket, "EQ", row.qualifier, _option_vertex(row), None, rw)

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        # Article 325aq(2) as amended by Delegated Regulation (EU) 2021/424.
        return 1.0 if a.name == b.name else _equity_base_corr(_bucket_number(a.bucket))


class CommodityVega(VegaSpec):
    """Commodity vega: Articles 325p(3), 325at and 325ay(2).

    Article 325p(3): sensitivities to the same commodity type at the same
    option maturity are one risk factor, so delivery locations net and
    rho(basis) does not arise; rho(tenor) is replaced by the option-maturity
    correlation, leaving rho(commodity) of Table 10. The EU ETS divisor of
    Article 495r (Delegated Regulation (EU) 2026/1221) applies to the delta
    tenor correlation only and so does not reach vega.
    """

    delta_spec = CommoditySpec

    def factor(self, row: VegaRow) -> VegaFactor:
        if row.bucket not in COM_RW:
            raise ValueError(f"row {row.id}: unknown COM bucket {row.bucket}")
        rw = vega_risk_weight("COM", row.bucket)
        return VegaFactor(row.bucket, row.bucket, "COM", row.qualifier, _option_vertex(row), None, rw)

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        return 1.0 if a.name == b.name else COM_COMMODITY_CORR[a.bucket]


class FxVega(VegaSpec):
    """FX vega: Articles 325q(2) (CRR3), 325q(4), 325aw and 325ay(2).

    One bucket per currency pair, the pair of the row currency and the
    reporting currency, holding one delta risk factor, so rho(DELTA) = 1 and
    the correlation within a bucket is the option-maturity correlation.
    """

    delta_spec = FxSpec

    def factor(self, row: VegaRow) -> VegaFactor:
        ccy = map_currency(row.bucket, self.settings.base)
        if ccy == self.settings.base.reporting_ccy:
            raise ValueError(f"row {row.id}: FX vega of the reporting currency {ccy}")
        if row.sub_type:
            raise ValueError(f"row {row.id}: FX vega takes no sub_type")
        rw = vega_risk_weight("FX", ccy)
        return VegaFactor(ccy, ccy, "FX", ccy, _option_vertex(row), None, rw)

    def rho_delta(self, a: VegaFactor, b: VegaFactor) -> float:
        return 1.0

    def gamma(self, b: str, c: str) -> float:
        return FX_GAMMA


VEGA_SPECS: dict[str, type[VegaSpec]] = {
    "GIRR": GirrVega,
    "CSR_NS": CsrNonSecVega,
    "CSR_SEC_NCTP": CsrNctpVega,
    "CSR_SEC_CTP": CsrCtpVega,
    "EQ": EquityVega,
    "COM": CommodityVega,
    "FX": FxVega,
}


# --------------------------------------------------------------------------
# Aggregation (Article 325f, applied to vega by Article 325f(1) and (2))
# --------------------------------------------------------------------------


def weighted_sensitivities(spec: VegaSpec, rows: Iterable[VegaRow]) -> dict[str, list[WeightedVega]]:
    """Net the sensitivities per risk factor and weight them (325f(5), (6))."""
    net: dict[VegaFactor, float] = {}
    for row in rows:
        factor = spec.factor(row)
        net[factor] = net.get(factor, 0.0) + row.sensitivity
    buckets: dict[str, list[WeightedVega]] = {}
    for factor, value in net.items():
        buckets.setdefault(factor.bucket, []).append(WeightedVega(factor, value, factor.rw * value))
    return buckets


def bucket_k(spec: VegaSpec, bucket: str, factors: Sequence[WeightedVega], scenario: str) -> float:
    """K_b of Article 325f(7), or the sum of absolute values of an other bucket.

    The other-sector buckets (CSR 18, CSR securitisation ACTP 18 and non-ACTP
    25, equity 11) have no intra-bucket delta correlation: Articles
    325ai(2), 325an(2) and 325aq(5) replace it by the sum of the absolute
    weighted sensitivities. Article 325ay(2) takes rho(DELTA) from the delta
    treatment of the bucket, so that treatment is kept for vega.

    The scenario of Article 325h(2) applies to the vega correlation rho_kl
    of Article 325ay as a whole (the parameter of Section 6), not to its
    option-maturity and delta components separately.
    """
    if spec.is_other(bucket):
        return sum(abs(f.ws) for f in factors)
    total = sum(f.ws * f.ws for f in factors)
    for i, fi in enumerate(factors):
        for fj in factors[i + 1:]:
            corr = scenario_correlation(spec.rho(fi.factor, fj.factor), scenario, spec.settings.base)
            total += 2.0 * corr * fi.ws * fj.ws
    return math.sqrt(max(total, 0.0))


def _across(spec: VegaSpec, keys: Sequence[str], k: Mapping[str, float], s: Mapping[str, float],
            scenario: str) -> float:
    total = sum(k[b] * k[b] for b in keys)
    for i, b in enumerate(keys):
        for c in keys[i + 1:]:
            gamma = scenario_correlation(spec.gamma(b, c), scenario, spec.settings.base)
            total += 2.0 * gamma * s[b] * s[c]
    return total


def aggregate(spec: VegaSpec, risk_class: str, buckets: Mapping[str, Sequence[WeightedVega]],
              scenario: str) -> ClassResult:
    """The risk class vega charge of Article 325f(8) in one scenario.

    The alternative S_b = max(min(sum WS, K_b), -K_b) is used where the sum
    under the square root is negative (Article 325f(8)).
    """
    keys = sorted(buckets, key=spec.sort_key)
    inside = [b for b in keys if not spec.is_outside(b)]
    k = {b: bucket_k(spec, b, buckets[b], scenario) for b in keys}
    s = {b: sum(f.ws for f in buckets[b]) for b in keys}
    total = _across(spec, inside, k, s, scenario)
    used = dict(s)
    alternative = total < 0.0
    if alternative:
        used = {b: max(min(s[b], k[b]), -k[b]) for b in keys}
        total = _across(spec, inside, k, used, scenario)
    capital = math.sqrt(max(total, 0.0)) + sum(k[b] for b in keys if spec.is_outside(b))
    results = tuple(
        BucketResult(
            bucket=b,
            label="+".join(sorted({f.factor.label for f in buckets[b]})),
            k_b=k[b],
            s_b=s[b],
            s_b_used=used[b],
            other=spec.is_other(b),
            outside=spec.is_outside(b),
            factors=len(buckets[b]),
        )
        for b in keys
    )
    return ClassResult(risk_class, scenario, capital, alternative, results)


def compute(rows: Iterable[VegaRow], settings: VegaSettings) -> list[ClassResult]:
    """Vega charge of every risk class in every scenario."""
    by_class: dict[str, list[VegaRow]] = {rc: [] for rc in RISK_CLASSES}
    for row in rows:
        if row.risk_class not in by_class:
            raise ValueError(f"row {row.id}: unknown risk class {row.risk_class}")
        by_class[row.risk_class].append(row)
    results: list[ClassResult] = []
    for risk_class in RISK_CLASSES:
        spec = VEGA_SPECS[risk_class](settings)
        buckets = weighted_sensitivities(spec, by_class[risk_class])
        for scenario in SCENARIOS:
            results.append(aggregate(spec, risk_class, buckets, scenario))
    return results


# --------------------------------------------------------------------------
# Input and output
# --------------------------------------------------------------------------


def read_vega_settings(params_csv: Path, underlying: str = "RESIDUAL") -> VegaSettings:
    """Read the settings rows of params.csv, with the vega alpha if present."""
    alpha = VEGA_ALPHA
    with params_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.reader(handle):
            if len(record) >= 3 and record[0] == "settings" and record[1] == "vega_alpha" and record[2].strip():
                alpha = float(record[2])
    return VegaSettings(base=read_settings(params_csv), alpha=alpha, underlying=underlying)


def read_rejected(manifest_json: Path, component: str = "vega") -> set[str]:
    """The row IDs of a component that the manifest lists as rejected."""
    if not manifest_json.exists():
        return set()
    manifest = json.loads(manifest_json.read_text(encoding="utf-8"))
    rejected = manifest.get("rejected", {})
    if isinstance(rejected, dict):
        return {str(item) for item in rejected.get(component, [])}
    return set()


def _number(text: str | None) -> float | None:
    value = (text or "").strip()
    return float(value) if value else None


def read_vega(vega_csv: Path, rejected: set[str]) -> list[VegaRow]:
    """Read vega.csv, skipping the rejected rows."""
    rows: list[VegaRow] = []
    with vega_csv.open(newline="", encoding="utf-8") as handle:
        for record in csv.DictReader(handle):
            if record["id"] in rejected:
                continue
            rows.append(
                VegaRow(
                    id=record["id"],
                    risk_class=record["risk_class"].strip().upper(),
                    bucket=record["bucket"].strip().upper(),
                    qualifier=(record.get("qualifier") or "").strip().upper(),
                    sub_type=(record.get("sub_type") or "").strip().upper(),
                    option_maturity=_number(record.get("option_maturity")),
                    underlying_maturity=_number(record.get("underlying_maturity")),
                    sensitivity=float(record["sensitivity"]),
                )
            )
    return rows


HEADER = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]


def result_rows(results: Iterable[ClassResult]) -> list[list[str]]:
    """The output rows in the results format of the benchmark."""
    out: list[list[str]] = []
    for result in results:
        note = "ALT_SB" if result.alternative_sb else ""
        out.append(["risk_class", result.risk_class, "VEGA", result.scenario, "", "", "capital",
                    repr(result.capital), note])
        for bucket in result.buckets:
            notes = [n for n, flag in (("OTHER", bucket.other), ("OUTSIDE", bucket.outside)) if flag]
            k_note = ";".join(notes)
            s_note = ";".join(notes + (["ALT_SB"] if result.alternative_sb else []))
            prefix = ["bucket", result.risk_class, "VEGA", result.scenario, bucket.label, ""]
            out.append(prefix + ["K_b", repr(bucket.k_b), k_note])
            out.append(prefix + ["S_b", repr(bucket.s_b_used), s_note])
            out.append(prefix + ["risk_factors", str(bucket.factors), ""])
    return out


def run_case(case_dir: Path, out_csv: Path, underlying: str = "RESIDUAL") -> list[ClassResult]:
    """Compute a case folder and write its results."""
    settings = read_vega_settings(case_dir / "params.csv", underlying)
    rejected = read_rejected(case_dir / "manifest.json")
    rows = read_vega(case_dir / "vega.csv", rejected)
    results = compute(rows, settings)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(result_rows(results))
    return results


def main(argv: Sequence[str]) -> int:
    """Command line entry point."""
    options = [a for a in argv if a.startswith("--")]
    paths = [a for a in argv if not a.startswith("--")]
    underlying = "RESIDUAL"
    for option in options:
        if option.lower() == "--underlying=total":
            underlying = "TOTAL"
        elif option.lower() != "--underlying=residual":
            paths = []
    if len(paths) != 2:
        print("usage: analytical_vega.py CASE_DIR OUT_CSV [--underlying=residual|total]", file=sys.stderr)
        return 2
    run_case(Path(paths[0]), Path(paths[1]), underlying)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
