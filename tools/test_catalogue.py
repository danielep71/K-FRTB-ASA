"""The catalogue of the 76 regression items on Test_Expected (#352).

update_expected.py writes one row per expected value with the columns Area,
Description, Source and Source status, so a new item cannot lack a row: an item
that describe() does not know raises. The paragraphs come from
docs/methodology.md. Agreement with the independent reference shows that the
VBA and the reference read the regulation the same way; it does not prove the
reading, which the status says.
"""

from __future__ import annotations

SUMMARY: dict[str, tuple[str, str, str]] = {
    "SBM_LOW": ("SBM", "Sum over risk classes of delta, vega and curvature, low scenario", "CRR Article 325h(3)"),
    "SBM_MEDIUM": ("SBM", "Sum over risk classes of delta, vega and curvature, medium scenario", "CRR Article 325h(3)"),
    "SBM_HIGH": ("SBM", "Sum over risk classes of delta, vega and curvature, high scenario", "CRR Article 325h(3)"),
    "SBM": ("SBM", "The largest of the three scenario totals", "CRR Article 325h(4)"),
    "SBM_AFTER_MULTIPLIER": ("SBM", "SBM times the multiplier of the sensitivities-based method",
                             "Delegated Regulation (EU) 2026/1221, Article 495s(1)"),
    "DRC_NONSEC": ("DRC", "Default risk capital of non-securitizations, sum of the buckets", "CRR Articles 325w-325y"),
    "DRC_SEC_NCTP": ("DRC", "Default risk capital of securitizations not in the ACTP, sum of the buckets",
                     "CRR Articles 325z, 325aa"),
    "DRC_SEC_CTP": ("DRC", "Default risk capital of the ACTP, with half of a negative bucket",
                    "CRR Articles 325ab-325ad"),
    "DRC": ("DRC", "The three default risk charges added, with no diversification", "CRR Articles 325v(2), 325ab(1)"),
    "RRAO_BEFORE_MULTIPLIER": ("RRAO", "Gross notional times the risk weight of the category", "CRR Article 325u"),
    "RRAO": ("RRAO", "Gross notional times the risk weight and the multiplier of the category",
             "CRR Article 325u; Delegated Regulation (EU) 2026/1221, Article 495p"),
    "TOTAL_BEFORE_MULTIPLIER": ("Total", "SBM after its multiplier plus the three DRC charges plus RRAO", "CRR Article 325c(2)"),
    "TOTAL": ("Total", "The total times the multiplier of the total requirement",
              "CRR Article 325c(2); Delegated Regulation (EU) 2026/1221, Article 495v"),
}

#: Paragraphs of the delta risk weights and correlations per risk class.
DELTA = {
    "GIRR": "CRR Articles 325l, 325ae-325ag",
    "CSR_NS": "CRR Articles 325ah-325aj",
    "CSR_SEC_NCTP": "CRR Articles 325am-325ao",
    "CSR_SEC_CTP": "CRR Articles 325ak-325al",
    "EQ": "CRR Articles 325o, 325ap-325ar",
    "COM": "CRR Articles 325p, 325as-325au",
    "FX": "CRR Articles 325q, 325av-325aw",
}
#: Vega risk weights and correlations; curvature aggregation, risk weights and correlations.
VEGA = "CRR Articles 325f, 325ax(2), 325ay(1)-(4)"
CURVATURE = "CRR Articles 325g, 325ax(4)-(6), 325ay(5)"
COMPONENT = {"DELTA": "Delta", "VEGA": "Vega", "CURVATURE": "Curvature"}
SCENARIO = {"LOW": "low", "MEDIUM": "medium", "HIGH": "high"}
RISK_CLASS = {"GIRR": "GIRR", "CSR_NS": "CSR non-securitization",
              "CSR_SEC_NCTP": "CSR securitization not in the ACTP", "CSR_SEC_CTP": "CSR securitization in the ACTP",
              "EQ": "equity", "COM": "commodity", "FX": "FX"}

#: What agreement with the independent reference does and does not show. Every item follows the
#: CRR (docs/crr3-differences.md).
STATUS = "Parameters checked against the CRR text; reading not independently reviewed (#29)"


def describe(item: str) -> tuple[str, str, str, str]:
    """(area, description, source, source status) of an expected-value item."""
    if item in SUMMARY:
        area, description, paragraphs = SUMMARY[item]
        return area, description, f"{paragraphs}; independent reference", STATUS
    risk_class, component, scenario = item.split("|")
    paragraphs = {"DELTA": DELTA[risk_class], "VEGA": VEGA, "CURVATURE": CURVATURE}[component]
    return (
        f"SBM | {risk_class} | {COMPONENT[component]}",
        f"{COMPONENT[component]} capital of {RISK_CLASS[risk_class]}, {SCENARIO[scenario]} scenario",
        f"{paragraphs}; independent reference",
        STATUS,
    )
