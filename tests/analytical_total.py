# SPDX-License-Identifier: MPL-2.0
# This Source Code Form is subject to the terms of the Mozilla Public License,
# v. 2.0. If a copy of the MPL was not distributed with this file, You can
# obtain one at https://mozilla.org/MPL/2.0/.
"""Independent analytical calculation of the final aggregation of the FRTB standardized approach (EU CRR3).

The module runs the six analytical modules of this folder on a benchmark case
(delta, vega, curvature, non-securitization DRC, securitization DRC and the
residual risk add-on) and aggregates their results into the summary measures
of the ``Out_Summary`` contract.

Every rule below is taken from the regulatory text:

* Regulation (EU) No 575/2013 (CRR) as inserted by Regulation (EU) 2019/876,
  Article 325h (not amended by Delegated Regulation (EU) 2021/424 except for
  paragraph 2(c), nor by Regulation (EU) 2024/1623):
  - paragraph 2: the risk class charges of Articles 325f and 325g are
    computed "three times per risk class", once per correlation scenario
    (done by the delta, vega and curvature modules);
  - paragraph 3: "the sum of the delta, vega and curvature risk-class
    specific own funds requirements for each scenario" gives "three
    scenario-specific own funds requirements". The scenario is therefore
    chosen on the total across risk classes and components, never per risk
    class;
  - paragraph 4: the requirement under the sensitivities-based method "shall
    be the highest of the three scenario-specific own funds requirements".
* Article 325c(2), as inserted by Regulation (EU) 2019/876 and left unchanged
  by Regulation (EU) 2024/1623 (which replaces paragraph 1 and adds
  paragraphs 3 to 8): the requirement is "the sum of the following three
  components": (a) the sensitivities-based method, (b) the default risk and
  (c) the residual risks. A plain sum: no diversification between them.
* Article 325v(2): the default risk requirement is "the sum of those three
  components" (non-securitizations, securitizations not in the ACTP,
  securitizations in the ACTP).
* Delegated Regulation (EU) 2026/1221 (applies from 1 January 2027, Article
  2):
  - Article 495s(1): "Until 31 December 2029, institutions shall apply a
    multiplier of 0,9 to the result of the calculation of their own funds
    requirements for market risk under the sensitivities-based method in
    accordance with Article 325h(4)". The multiplier is mandatory ("shall"),
    its value is 0.9 and it applies to the result of paragraph 4, that is to
    the highest scenario total, after the scenario selection, and not to the
    DRC or the RRAO. Because 0.9 is positive, max(0.9 x) = 0.9 max(x): the
    binding scenario does not depend on the order, but the module applies it
    after the selection, as the text reads. Outside the window (before
    1 January 2027 or after 31 December 2029) the text gives no multiplier,
    i.e. 1.
  - Article 495v(1): "an institution may choose to apply a multiplier to its
    own funds requirements for market risk calculated using the approaches
    referred to in Article 325(1) and laid out in Articles 325c to 325ay ...".
    The multiplier is optional and bank-specific; it applies to the whole
    requirement of Article 325c(2), after the transitional treatments of
    Articles 495i to 495t (paragraphs 1 and 5), so to SBM after the 0.9 of
    Article 495s plus DRC plus RRAO after the multipliers of Article 495p.
    Paragraph 5 fixes its value as "the ratio between its own funds
    requirements for market risk calculated by applying Part Three, Title
    IV, ... in the version in force on 8 July 2024 and its own funds
    requirements ... in the version in force on 9 July 2024", and paragraph
    1 allows it only where the latter is higher than the former: the ratio
    is therefore below 1. A value of 1 means that the institution does not
    apply it.
* The RRAO multipliers of Article 495p and Article 325u(4a), the EU ETS
  divisor of Article 495r and the DRC maturity derogation of Article 495q
  arrive through ``analytical_rrao``, ``analytical_delta`` and
  ``analytical_drc``; this module does not repeat them.

Settings: ``sbm_multiplier`` and ``market_risk_multiplier`` are read from the
``settings`` rows of ``params.csv``, because they are switches of the case.
The module uses them as given, and warns (on standard error and in the note
of the summary row) where ``sbm_multiplier`` is not the value Article 495s
gives on the reporting date, or where ``market_risk_multiplier`` is above 1
or not 1 outside the window of Article 495v. A multiplier that is negative,
zero (for the SBM) or not finite is refused (``ValueError``). A missing
``sbm_multiplier`` takes the value of the text; a missing
``market_risk_multiplier`` is 1 (not applied).

Interpretation choices, where the text leaves room:

* Tie (Article 325h(4)): the text is silent on which scenario is binding
  when two or three scenario totals are equal, because the requirement (the
  highest total) is the same whichever is named. The module names the first
  of ``TIE_ORDER`` = LOW, MEDIUM, HIGH whose total equals the highest, the
  order of the summary contract. Article 325h(2) lists the scenarios in the
  order medium, high, low; that order would only change the label.
  Equality is tested with ``math.isclose`` and the tolerances
  ``TIE_REL_TOL`` and ``TIE_ABS_TOL``, so that totals that are equal in
  exact arithmetic but summed in another order still tie. The amount
  ``SBM`` is always the exact maximum.
* Reporting date: as ``analytical_rrao``, 1 January 2027 by default
  (``--as-of YYYY-MM-DD`` changes it, for the RRAO multipliers too).
* ``TOTAL_WITHOUT_MULTIPLIERS`` is not written: the summary contract does
  not define it.

Usage: ``python tests/analytical_total.py CASE_DIR OUT_CSV [--as-of YYYY-MM-DD]``.
"""

from __future__ import annotations

import csv
import math
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date
from pathlib import Path

import analytical_curvature
import analytical_delta
import analytical_drc
import analytical_drc_sec
import analytical_rrao
import analytical_vega

# --------------------------------------------------------------------------
# Parameters typed from the regulatory text
# --------------------------------------------------------------------------

# Article 325h(2): the three correlation scenarios.
SCENARIOS: tuple[str, ...] = ("LOW", "MEDIUM", "HIGH")

# Article 325e(1): the three components of the sensitivities-based method.
COMPONENTS: tuple[str, ...] = ("DELTA", "VEGA", "CURVATURE")

# Article 325h(4) is silent on a tie: the first scenario of this order whose
# total equals the highest is named (interpretation choice, see above).
TIE_ORDER: tuple[str, ...] = ("LOW", "MEDIUM", "HIGH")
TIE_REL_TOL = 1e-12
TIE_ABS_TOL = 1e-12

# Delegated Regulation (EU) 2026/1221, Article 495s(1): "a multiplier of 0,9".
ARTICLE_495S_MULTIPLIER = 0.9
# Article 2 of 2026/1221: "It shall apply from 1 January 2027".
TRANSITION_START = analytical_rrao.TRANSITION_START
# Articles 495s(1) and 495v(1): "Until 31 December 2029".
TRANSITION_END = date(2029, 12, 31)
# Article 495v: a multiplier of 1 is the treatment not applied.
NO_MULTIPLIER = 1.0

DEFAULT_AS_OF = analytical_rrao.DEFAULT_AS_OF

# Tolerance of the comparison of a setting with the value of the text.
SETTING_TOL = 1e-12

HEADER = ["level", "risk_class", "component", "scenario", "bucket", "name", "measure", "value", "note"]


# --------------------------------------------------------------------------
# Data structures
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class ComponentCharge:
    """The charge of one risk class, one component and one scenario."""

    risk_class: str
    component: str
    scenario: str
    capital: float


@dataclass(frozen=True)
class Inputs:
    """What the aggregation needs from the six modules and the settings."""

    charges: tuple[ComponentCharge, ...]
    drc_nonsec: float
    drc_sec_nctp: float
    drc_sec_ctp: float
    rrao_before: float
    rrao: float
    sbm_multiplier: float
    market_risk_multiplier: float


@dataclass(frozen=True)
class Summary:
    """The summary measures of a case."""

    sbm_low: float
    sbm_medium: float
    sbm_high: float
    sbm_scenario: str
    sbm: float
    sbm_after_multiplier: float
    drc_nonsec: float
    drc_sec_nctp: float
    drc_sec_ctp: float
    drc: float
    rrao_before: float
    rrao: float
    total_before_multiplier: float
    total: float
    sbm_multiplier_note: str = ""
    market_risk_multiplier_note: str = ""

    def rows(self) -> list[list[str]]:
        """The summary rows in the results format of the benchmark."""
        def number(value: float) -> str:
            return repr(float(value))

        values: list[tuple[str, str, str]] = [
            ("SBM_LOW", number(self.sbm_low), ""),
            ("SBM_MEDIUM", number(self.sbm_medium), ""),
            ("SBM_HIGH", number(self.sbm_high), ""),
            ("SBM_SCENARIO", self.sbm_scenario, ""),
            ("SBM", number(self.sbm), ""),
            ("SBM_AFTER_MULTIPLIER", number(self.sbm_after_multiplier), self.sbm_multiplier_note),
            ("DRC_NONSEC", number(self.drc_nonsec), ""),
            ("DRC_SEC_NCTP", number(self.drc_sec_nctp), ""),
            ("DRC_SEC_CTP", number(self.drc_sec_ctp), ""),
            ("DRC", number(self.drc), ""),
            ("RRAO_BEFORE_MULTIPLIER", number(self.rrao_before), ""),
            ("RRAO", number(self.rrao), ""),
            ("TOTAL_BEFORE_MULTIPLIER", number(self.total_before_multiplier), ""),
            ("TOTAL", number(self.total), self.market_risk_multiplier_note),
            # The total the external implementations report (docs/benchmark.md): SBM plus the DRC plus
            # the RRAO, without the multipliers of Articles 495s(1) and 495v
            ("TOTAL_WITHOUT_MULTIPLIERS", number(self.sbm + self.drc + self.rrao), ""),
        ]
        return [["summary", "", "", "", "", "", measure, value, note] for measure, value, note in values]


# --------------------------------------------------------------------------
# Article 325h(3) and (4): scenario totals and the binding scenario
# --------------------------------------------------------------------------


def scenario_totals(charges: Iterable[ComponentCharge]) -> dict[str, float]:
    """Article 325h(3): per scenario, the sum over risk classes of delta, vega and curvature."""
    totals = dict.fromkeys(SCENARIOS, 0.0)
    for charge in charges:
        if charge.scenario not in totals:
            raise ValueError(f"unknown correlation scenario {charge.scenario!r}")
        if charge.component not in COMPONENTS:
            raise ValueError(f"unknown component {charge.component!r}")
        totals[charge.scenario] += charge.capital
    return totals


def binding_scenario(totals: Mapping[str, float]) -> str:
    """Article 325h(4): the scenario with the highest total; on a tie the first of TIE_ORDER."""
    highest = max(totals[s] for s in SCENARIOS)
    for scenario in TIE_ORDER:
        if math.isclose(totals[scenario], highest, rel_tol=TIE_REL_TOL, abs_tol=TIE_ABS_TOL):
            return scenario
    raise AssertionError("the highest total matches no scenario")  # pragma: no cover


# --------------------------------------------------------------------------
# Transitional multipliers (Delegated Regulation (EU) 2026/1221)
# --------------------------------------------------------------------------


def in_transition(as_of: date) -> bool:
    """Articles 495s and 495v: from 1 January 2027 (Article 2) until 31 December 2029."""
    return TRANSITION_START <= as_of <= TRANSITION_END


def article_495s_multiplier(as_of: date = DEFAULT_AS_OF) -> float:
    """The SBM multiplier the text gives on a reporting date: 0.9 in the window, otherwise 1."""
    return ARTICLE_495S_MULTIPLIER if in_transition(as_of) else NO_MULTIPLIER


def check_sbm_multiplier(value: float, as_of: date = DEFAULT_AS_OF) -> str:
    """A warning where the setting is not the Article 495s value; ValueError where it has no meaning."""
    if not math.isfinite(value) or value <= 0.0:
        raise ValueError(f"sbm_multiplier must be a positive number; got {value}")
    expected = article_495s_multiplier(as_of)
    if math.isclose(value, expected, rel_tol=SETTING_TOL, abs_tol=SETTING_TOL):
        return ""
    return (f"sbm_multiplier {value!r} differs from {expected!r}, the value of Delegated Regulation (EU) "
            f"2026/1221 Article 495s(1) on {as_of.isoformat()}")


def check_market_risk_multiplier(value: float, as_of: date = DEFAULT_AS_OF) -> str:
    """A warning where Article 495v does not allow the setting; ValueError where it has no meaning."""
    if not math.isfinite(value) or value < 0.0:
        raise ValueError(f"market_risk_multiplier must be a number of zero or more; got {value}")
    if math.isclose(value, NO_MULTIPLIER, rel_tol=SETTING_TOL, abs_tol=SETTING_TOL):
        return ""
    if not in_transition(as_of):
        return (f"market_risk_multiplier {value!r} applied on {as_of.isoformat()}, outside the window of "
                "Delegated Regulation (EU) 2026/1221 Article 495v(1) (1 January 2027 to 31 December 2029)")
    if value > NO_MULTIPLIER:
        return (f"market_risk_multiplier {value!r} is above 1: Delegated Regulation (EU) 2026/1221 Article "
                "495v(1) and (5) allow only the ratio of the 8 July 2024 requirement to a higher 9 July 2024 "
                "requirement, a value below 1")
    return ""


# --------------------------------------------------------------------------
# Article 325c(2): the total
# --------------------------------------------------------------------------


def aggregate(inputs: Inputs, as_of: date = DEFAULT_AS_OF) -> Summary:
    """The summary measures of Articles 325h(3)-(4), 325v(2), 325c(2), 495s(1) and 495v(1)."""
    sbm_note = check_sbm_multiplier(inputs.sbm_multiplier, as_of)
    mrm_note = check_market_risk_multiplier(inputs.market_risk_multiplier, as_of)
    totals = scenario_totals(inputs.charges)
    scenario = binding_scenario(totals)
    # Article 325h(4): the highest of the three scenario totals.
    sbm = max(totals[s] for s in SCENARIOS)
    # Article 495s(1): the multiplier applies to the result of Article 325h(4).
    sbm_after = sbm * inputs.sbm_multiplier
    # Article 325v(2): the sum of the three default risk components.
    drc = inputs.drc_nonsec + inputs.drc_sec_nctp + inputs.drc_sec_ctp
    # Article 325c(2): the sum of (a) SBM, (b) DRC and (c) RRAO, no diversification.
    total_before = sbm_after + drc + inputs.rrao
    # Article 495v(1): the bank-specific multiplier on the whole requirement.
    total = total_before * inputs.market_risk_multiplier
    return Summary(
        sbm_low=totals["LOW"],
        sbm_medium=totals["MEDIUM"],
        sbm_high=totals["HIGH"],
        sbm_scenario=scenario,
        sbm=sbm,
        sbm_after_multiplier=sbm_after,
        drc_nonsec=inputs.drc_nonsec,
        drc_sec_nctp=inputs.drc_sec_nctp,
        drc_sec_ctp=inputs.drc_sec_ctp,
        drc=drc,
        rrao_before=inputs.rrao_before,
        rrao=inputs.rrao,
        total_before_multiplier=total_before,
        total=total,
        sbm_multiplier_note=sbm_note,
        market_risk_multiplier_note=mrm_note,
    )


# --------------------------------------------------------------------------
# Input: settings and the six modules
# --------------------------------------------------------------------------


class ModuleFailure(RuntimeError):
    """One of the six analytical modules failed on a case."""

    def __init__(self, module: str, reason: str) -> None:
        super().__init__(f"{module}: {reason}")
        self.module = module
        self.reason = reason


def _setting_float(values: Mapping[str, str], key: str) -> float | None:
    text = (values.get(key) or "").strip()
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        raise ValueError(f"setting {key} {text!r} is not a number") from None


def read_multipliers(params_csv: Path, as_of: date = DEFAULT_AS_OF) -> tuple[float, float]:
    """``sbm_multiplier`` and ``market_risk_multiplier`` of the settings rows of params.csv.

    A missing ``sbm_multiplier`` takes the value of Article 495s(1) on the
    reporting date; a missing ``market_risk_multiplier`` is 1 (Article 495v
    not applied).
    """
    values: dict[str, str] = {}
    if params_csv.exists():
        with params_csv.open(newline="", encoding="utf-8") as handle:
            for record in csv.reader(handle):
                if len(record) >= 3 and record[0] == "settings":
                    values[record[1].strip()] = record[2]
    sbm = _setting_float(values, "sbm_multiplier")
    mrm = _setting_float(values, "market_risk_multiplier")
    return (article_495s_multiplier(as_of) if sbm is None else sbm, NO_MULTIPLIER if mrm is None else mrm)


def _sbm_charges(case_dir: Path) -> list[ComponentCharge]:
    """The risk class charges of the delta, vega and curvature modules (missing file: no charge)."""
    charges: list[ComponentCharge] = []
    params = case_dir / "params.csv"
    manifest = case_dir / "manifest.json"
    try:
        if (case_dir / "delta.csv").exists():
            rows_d = analytical_delta.read_delta(case_dir / "delta.csv", analytical_delta.read_rejected(manifest))
            for d in analytical_delta.compute(rows_d, analytical_delta.read_settings(params)):
                charges.append(ComponentCharge(d.risk_class, "DELTA", d.scenario, d.capital))
    except Exception as exc:
        raise ModuleFailure("analytical_delta", f"{type(exc).__name__}: {exc}") from exc
    try:
        if (case_dir / "vega.csv").exists():
            rows_v = analytical_vega.read_vega(case_dir / "vega.csv", analytical_vega.read_rejected(manifest))
            for v in analytical_vega.compute(rows_v, analytical_vega.read_vega_settings(params)):
                charges.append(ComponentCharge(v.risk_class, "VEGA", v.scenario, v.capital))
    except Exception as exc:
        raise ModuleFailure("analytical_vega", f"{type(exc).__name__}: {exc}") from exc
    try:
        if (case_dir / "curvature.csv").exists():
            rows_c = analytical_curvature.read_curvature(case_dir / "curvature.csv",
                                                         analytical_curvature.read_rejected(manifest))
            settings_c = analytical_curvature.read_curvature_settings(params)
            for c in analytical_curvature.compute(rows_c, settings_c):
                charges.append(ComponentCharge(c.risk_class, "CURVATURE", c.scenario, c.capital))
    except Exception as exc:
        raise ModuleFailure("analytical_curvature", f"{type(exc).__name__}: {exc}") from exc
    return charges


def read_inputs(case_dir: Path, as_of: date = DEFAULT_AS_OF) -> Inputs:
    """Run the six analytical modules on a case folder and read the two multipliers."""
    manifest = case_dir / "manifest.json"
    charges = _sbm_charges(case_dir)
    try:
        drc = analytical_drc.compute(
            analytical_drc.read_drc(case_dir / "drc.csv", analytical_drc.read_rejected(manifest)),
            analytical_drc.read_drc_settings(case_dir / "params.csv"),
        )
    except Exception as exc:
        raise ModuleFailure("analytical_drc", f"{type(exc).__name__}: {exc}") from exc
    try:
        sec = analytical_drc_sec.compute(
            analytical_drc_sec.read_drc_sec(case_dir / "drc_sec.csv", analytical_drc_sec.read_rejected(manifest))
        )
    except Exception as exc:
        raise ModuleFailure("analytical_drc_sec", f"{type(exc).__name__}: {exc}") from exc
    try:
        rrao = analytical_rrao.compute(
            analytical_rrao.read_rrao(case_dir / "rrao.csv", analytical_rrao.read_rejected(manifest)), as_of
        )
    except Exception as exc:
        raise ModuleFailure("analytical_rrao", f"{type(exc).__name__}: {exc}") from exc
    sbm_multiplier, market_risk_multiplier = read_multipliers(case_dir / "params.csv", as_of)
    return Inputs(
        charges=tuple(charges),
        drc_nonsec=drc.total,
        drc_sec_nctp=sec.total_nctp,
        drc_sec_ctp=sec.total_ctp,
        rrao_before=rrao.before_multiplier,
        rrao=rrao.total,
        sbm_multiplier=sbm_multiplier,
        market_risk_multiplier=market_risk_multiplier,
    )


# --------------------------------------------------------------------------
# Output
# --------------------------------------------------------------------------


def write_summary(summary: Summary, out_csv: Path) -> None:
    """Write the summary rows with the header of the benchmark results format."""
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with out_csv.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle, lineterminator="\n")
        writer.writerow(HEADER)
        writer.writerows(summary.rows())


def run_case(case_dir: Path, out_csv: Path, as_of: date = DEFAULT_AS_OF) -> Summary:
    """Compute a case folder and write its summary."""
    summary = aggregate(read_inputs(case_dir, as_of), as_of)
    for note in (summary.sbm_multiplier_note, summary.market_risk_multiplier_note):
        if note:
            print(f"warning: {case_dir.name}: {note}", file=sys.stderr)
    write_summary(summary, out_csv)
    return summary


def main(argv: Sequence[str]) -> int:
    """Command line entry point: CASE_DIR OUT_CSV [--as-of YYYY-MM-DD]."""
    args = list(argv)
    as_of = DEFAULT_AS_OF
    if len(args) == 4 and args[2] == "--as-of":
        as_of = date.fromisoformat(args[3])
        args = args[:2]
    if len(args) != 2:
        print("usage: analytical_total.py CASE_DIR OUT_CSV [--as-of YYYY-MM-DD]", file=sys.stderr)
        return 2
    try:
        run_case(Path(args[0]), Path(args[1]), as_of)
    except ModuleFailure as failure:
        print(f"error: {Path(args[0]).name}: module {failure.module} failed: {failure.reason}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
