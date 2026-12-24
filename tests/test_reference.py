"""Hand-calculated checks of the reference implementation.

Each expected value is written out from the CRR formulas with the
numbers of a small, explicit example, so that the reference (and through
reconciliation the VBA engine) is tied to arithmetic that can be followed
on paper.
"""

import dataclasses
import math

import pytest

import frtb_reference as ref
from regulatory_defaults import build_params


@pytest.fixture
def p():
    return build_params()


def run_delta(p, rows):
    capital, alt, buckets = ref.sbm_component(p, "DELTA", ref.delta_risk_factors(p, rows))
    return capital, alt, buckets


def approx(x):
    return pytest.approx(x, rel=1e-10, abs=1e-8)


# CRR Articles 325ae(3) and 325av(4): the weights of the most liquid currencies
# (EUR, USD, ...) and of the most liquid currency pairs are divided by sqrt(2).
SQRT2 = math.sqrt(2)


# --------------------------------------------------------------------------
# Correlation scenarios (CRR Article 325h(2))
# --------------------------------------------------------------------------
@pytest.mark.parametrize(
    "rho, low, high",
    [(0.5, 0.375, 0.625), (0.9, 0.8, 1.0), (0.2, 0.15, 0.25), (1.0, 1.0, 1.0), (0.0, 0.0, 0.0)],
)
def test_scenario_transform(p, rho, low, high):
    assert float(ref.scenario(rho, "LOW", p)) == approx(low)
    assert float(ref.scenario(rho, "MEDIUM", p)) == approx(rho)
    assert float(ref.scenario(rho, "HIGH", p)) == approx(high)


# --------------------------------------------------------------------------
# GIRR delta
# --------------------------------------------------------------------------
def test_girr_same_curve_two_tenors(p):
    rows = [["1", "GIRR", "EUR", "ESTR", "YIELD", 1, 1_000_000], ["2", "GIRR", "EUR", "ESTR", "YIELD", 5, -500_000]]
    capital, _, _ = run_delta(p, rows)
    ws1, ws2 = 0.016 / SQRT2 * 1_000_000, 0.011 / SQRT2 * -500_000
    rho = max(math.exp(-0.03 * 4 / 1), 0.40)
    k = lambda r: math.sqrt(ws1**2 + ws2**2 + 2 * r * ws1 * ws2)  # noqa: E731
    assert capital["GIRR"]["MEDIUM"] == approx(k(rho))
    assert capital["GIRR"]["HIGH"] == approx(10_500.0 / SQRT2)  # rho_high = 1
    assert capital["GIRR"]["LOW"] == approx(k(max(2 * rho - 1, 0.75 * rho)))


def test_girr_tenor_correlation_floor(p):
    rows = [["1", "GIRR", "EUR", "ESTR", "YIELD", 0.25, 1_000_000], ["2", "GIRR", "EUR", "ESTR", "YIELD", 30, 1_000_000]]
    capital, _, _ = run_delta(p, rows)
    ws1, ws2 = 17_000.0 / SQRT2, 11_000.0 / SQRT2
    # exp(-0.03 * 29.75 / 0.25) is far below the 40% floor
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(ws1**2 + ws2**2 + 2 * 0.40 * ws1 * ws2))


def test_girr_different_curves_inflation_and_xccy(p):
    rows = [
        ["1", "GIRR", "EUR", "ESTR", "YIELD", 5, 1_000_000],
        ["2", "GIRR", "EUR", "EURIBOR6M", "YIELD", 5, 1_000_000],
        ["3", "GIRR", "EUR", "HICP", "INFLATION", None, 1_000_000],
        ["4", "GIRR", "EUR", "USD", "XCCY", None, 1_000_000],  # the basis of EUR over USD
    ]
    capital, _, _ = run_delta(p, rows)
    y, i, x = 11_000.0 / SQRT2, 16_000.0 / SQRT2, 16_000.0 / SQRT2
    k2 = 2 * y**2 + i**2 + x**2 + 2 * 0.999 * y * y + 2 * 2 * 0.40 * y * i
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(k2))


def test_girr_two_currencies(p):
    rows = [["1", "GIRR", "EUR", "ESTR", "YIELD", 10, 1_000_000], ["2", "GIRR", "USD", "SOFR", "YIELD", 10, -1_000_000]]
    capital, alt, _ = run_delta(p, rows)
    k = 11_000.0 / SQRT2
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(2 * k**2 - 2 * 0.50 * k * k))
    assert capital["GIRR"]["LOW"] == approx(math.sqrt(2 * k**2 - 2 * 0.375 * k * k))
    assert capital["GIRR"]["HIGH"] == approx(math.sqrt(2 * k**2 - 2 * 0.625 * k * k))
    assert not any(alt["GIRR"].values())


def test_girr_netting_of_identical_risk_factors(p):
    rows = [["1", "GIRR", "USD", "SOFR", "YIELD", 10, 2_000_000], ["2", "GIRR", "USD", "SOFR", "YIELD", 10, 500_000]]
    capital, _, buckets = run_delta(p, rows)
    assert capital["GIRR"]["MEDIUM"] == approx(0.011 / SQRT2 * 2_500_000)
    assert buckets[("GIRR", "MEDIUM", "USD")][2] == 1



def test_girr_and_csr_tenors_off_the_vertices_are_rejected(p):
    # CRR Articles 325l(1) and 325m(1): the risk factors are the listed maturities; a CSR delta risk
    # factor is the bond or the CDS curve of the issuer (#473)
    assert ref.delta_risk_factors(p, [["1", "GIRR", "EUR", "ESTR", "YIELD", 7, 1_000]]) == []
    assert ref.delta_risk_factors(p, [["1", "CSR_NS", 4, "A", "BOND", 7, 1_000]]) == []
    assert ref.delta_risk_factors(p, [["1", "CSR_NS", 4, "A", "LOAN", 5, 1_000]]) == []
    assert len(ref.delta_risk_factors(p, [["1", "GIRR", "EUR", "ESTR", "YIELD", 5, 1_000]])) == 1
    assert len(ref.delta_risk_factors(p, [["1", "CSR_NS", 4, "A", "CDS", 5, 1_000]])) == 1


def test_girr_most_liquid_currencies_divide_by_sqrt2(p):
    # CRR Article 325ae(3): the most liquid currencies and the domestic currency
    assert p.girr_specified_on
    rows = [["1", "GIRR", "EUR", "ESTR", "YIELD", 10, 1_000_000], ["2", "GIRR", "PLN", "WIBOR", "YIELD", 10, 1_000_000]]
    rfs = ref.delta_risk_factors(p, rows)
    assert rfs[0].rw == approx(0.011 / math.sqrt(2))
    assert rfs[1].rw == approx(0.011)
    # points (a) and (b): the inflation and cross-currency basis weights too (#29)
    rows = [["1", "GIRR", "EUR", "HICP", "INFLATION", None, 1], ["2", "GIRR", "USD", "EUR", "XCCY", None, 1],
            ["3", "GIRR", "PLN", "CPI", "INFLATION", None, 1]]
    rw = [f.rw for f in ref.delta_risk_factors(p, rows)]
    assert rw == [approx(0.016 / math.sqrt(2)), approx(0.016 / math.sqrt(2)), approx(0.016)]
    # the domestic currency is the reporting currency (docs/crr3-differences.md, decision O1)
    p.reporting_ccy = "PLN"
    assert ref.delta_risk_factors(p, [["1", "GIRR", "PLN", "CPI", "INFLATION", None, 1]])[0].rw == approx(0.016 / SQRT2)
    # the switch stays, so the parameters can also carry a regime where the division is a discretion
    p.girr_specified_on = False
    infl = ref.delta_risk_factors(p, [["1", "GIRR", "EUR", "HICP", "INFLATION", None, 1]])
    assert infl[0].rw == approx(0.016)


def test_girr_erm2_currency_divides_by_sqrt2(p):
    # CRR Article 325bd(5a), inserted by Regulation (EU) 2024/1623: the ERM II currencies are in the most
    # liquid currencies sub-category that Article 325ae(3) divides by sqrt(2); the krone at 5 years: 1.1%
    assert "DKK" in p.girr_specified
    rows = [["1", "GIRR", "DKK", "CIBOR", "YIELD", 5, 1_000_000], ["2", "GIRR", "DKK", "CPI", "INFLATION", None, 1]]
    assert [f.rw for f in ref.delta_risk_factors(p, rows)] == [approx(0.011 / SQRT2), approx(0.016 / SQRT2)]
    # The suite case GIRR-ERM2 (#650): 2,000,000 EUR and -1,800,000 DKK at 5 years, gamma 80% (Article 325ag(2))
    rows = [["1", "GIRR", "EUR", "ESTR", "YIELD", 5, 2_000_000], ["2", "GIRR", "DKK", "CIBOR", "YIELD", 5, -1_800_000]]
    capital, _, _ = run_delta(p, rows)
    e, d = 22_000.0 / SQRT2, -19_800.0 / SQRT2
    for scenario, gamma in (("LOW", 0.60), ("MEDIUM", 0.80), ("HIGH", 1.00)):
        assert capital["GIRR"][scenario] == approx(math.sqrt(e * e + d * d + 2 * gamma * e * d))
    # 13,291.35 / 9,462.56 / 1,555.63, the values of the analytical calculation of #650
    assert round(capital["GIRR"]["MEDIUM"], 2) == 9_462.56


def test_girr_inflation_is_one_risk_factor_per_currency(p):
    # CRR Article 325l(5): the inflation sensitivities of a currency net into one, whatever the curve
    rows = [["1", "GIRR", "EUR", "HICP", "INFLATION", None, 1_000_000],
            ["2", "GIRR", "EUR", "FR_CPI", "INFLATION", None, -400_000],
            ["3", "GIRR", "EUR", "", "INFLATION", None, 100_000]]  # the curve name is not read
    rfs = ref.delta_risk_factors(p, rows)
    assert [(f.bucket, f.qual, f.sub, f.a1) for f in rfs] == [("EUR", "EUR", "INFLATION", 700_000)]
    capital, _, _ = run_delta(p, rows)
    assert capital["GIRR"]["MEDIUM"] == approx(0.016 / SQRT2 * 700_000)
    # one risk factor per curve, 99.90% between two curves, when the parameter says CURVE
    p.girr_inflation_factor = "CURVE"
    a, b = 0.016 / SQRT2 * 1_000_000, 0.016 / SQRT2 * -400_000
    capital, _, _ = run_delta(p, rows[:2])
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * 0.999 * a * b))
    assert ref.delta_risk_factors(p, rows[2:]) == []  # a curve name is then required


def test_girr_cross_currency_basis_is_over_an_admitted_base(p):
    # CRR Article 325l(6): at most two risk factors per currency, basis over EUR and basis over USD
    rows = [["1", "GIRR", "GBP", "EUR", "XCCY", None, 1_000_000],
            ["2", "GIRR", "GBP", "USD", "XCCY", None, 500_000],
            ["3", "GIRR", "GBP", "EUR", "XCCY", None, 250_000],    # nets with row 1
            ["4", "GIRR", "GBP", "JPY", "XCCY", None, 9_000_000],  # another basis: rejected
            ["5", "GIRR", "GBP", "GBP-USD", "XCCY", None, 9_000_000],
            ["6", "GIRR", "GBP", "", "XCCY", None, 9_000_000]]
    rfs = ref.delta_risk_factors(p, rows)
    assert [(f.qual, f.a1) for f in rfs] == [("EUR", 1_250_000), ("USD", 500_000)]
    capital, _, _ = run_delta(p, rows)
    a, b = 0.016 / SQRT2 * 1_250_000, 0.016 / SQRT2 * 500_000
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(a * a + b * b))  # 0% between the two bases
    # no admitted basis listed: every qualifier is a risk factor
    p.girr_xccy_bases = set()
    assert [f.qual for f in ref.delta_risk_factors(p, rows)] == ["EUR", "USD", "JPY", "GBP-USD"]


def test_girr_cross_currency_basis_over_its_own_currency_is_rejected(p):
    # #533: EUR over EUR and USD over USD have no meaning, with or without admitted bases
    rows = [["1", "GIRR", "EUR", "EUR", "XCCY", None, 1_000_000],
            ["2", "GIRR", "USD", "USD", "XCCY", None, 1_000_000],
            ["3", "GIRR", "GBP", "EUR", "XCCY", None, 500_000],
            ["4", "GIRR", "GBP", "USD", "XCCY", None, 300_000],
            ["5", "GIRR", "EUR", "USD", "XCCY", None, 200_000]]
    vega = [[r[0], r[1], r[2], r[3], r[4], 1, None, r[6]] for r in rows]
    for bases in ({"EUR", "USD"}, set()):
        p.girr_xccy_bases = bases
        assert [(f.bucket, f.qual) for f in ref.delta_risk_factors(p, rows)] == [
            ("GBP", "EUR"), ("GBP", "USD"), ("EUR", "USD")]
        assert [(f.bucket, f.qual) for f in ref.vega_risk_factors(p, vega)] == [
            ("GBP", "EUR"), ("GBP", "USD"), ("EUR", "USD")]


def test_girr_gamma_between_the_euro_and_an_erm2_currency(p):
    # CRR Article 325ag(2): 80% between the euro and an ERM II currency with a narrower band (DKK)
    assert ref.gamma(p, "GIRR", "EUR", "DKK") == ref.gamma(p, "GIRR", "DKK", "EUR") == 0.80
    assert ref.gamma(p, "GIRR", "EUR", "PLN") == ref.gamma(p, "GIRR", "USD", "DKK") == 0.50
    rows = [["1", "GIRR", "EUR", "ESTR", "YIELD", 10, 1_000_000], ["2", "GIRR", "DKK", "CIBOR", "YIELD", 10, -1_000_000]]
    capital, _, _ = run_delta(p, rows)
    e, d = 11_000.0 / SQRT2, -11_000.0 / SQRT2  # Article 325bd(5a): the krone, an ERM II currency, is divided too
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(e * e + d * d + 2 * 0.80 * e * d))
    assert capital["GIRR"]["HIGH"] == approx(math.sqrt(e * e + d * d + 2 * 1.00 * e * d))
    assert capital["GIRR"]["LOW"] == approx(math.sqrt(e * e + d * d + 2 * 0.60 * e * d))


# --------------------------------------------------------------------------
# CSR delta: alternative Sb and the other-sector bucket
# --------------------------------------------------------------------------
CSR_ROWS = [
    ["1", "CSR_NS", 1, "ITALY", "BOND", 5, 3_000_000],
    ["2", "CSR_NS", 1, "SPAIN", "BOND", 5, 3_000_000],
    ["3", "CSR_NS", 3, "REGION_X", "BOND", 3, -2_000_000],
    ["4", "CSR_NS", 3, "REGION_Y", "BOND", 5, -1_800_000],
]


def test_csr_alternative_sb(p):
    capital, alt, buckets = run_delta(p, CSR_ROWS)
    k1 = math.sqrt(2 * 15_000**2 + 2 * 0.35 * 15_000**2)
    k2 = math.sqrt(20_000**2 + 18_000**2 + 2 * 0.35 * 0.65 * 20_000 * 18_000)
    s1, s2 = 30_000.0, -38_000.0
    assert k1**2 + k2**2 + 2 * 0.75 * s1 * s2 < 0  # radicand negative: CRR Article 325f(8)
    s1a, s2a = min(s1, k1), max(s2, -k2)
    assert alt["CSR_NS"]["MEDIUM"]
    assert capital["CSR_NS"]["MEDIUM"] == approx(math.sqrt(k1**2 + k2**2 + 2 * 0.75 * s1a * s2a))
    assert buckets[("CSR_NS", "MEDIUM", "1")][1] == approx(s1a)
    assert buckets[("CSR_NS", "MEDIUM", "1")][3] == "ALT_SB"


OTHER_CSR_ROWS = [
    ["5", "CSR_NS", 18, "MISC_CO", "BOND", 5, 200_000],
    ["6", "CSR_NS", 18, "MISC_CO2", "BOND", 5, -150_000],
]


def test_csr_other_sector_bucket_inside_the_square_root_with_zero_gamma(p):
    # CRR Article 325ai(2): Kb of bucket 18 is the sum of |WS|, within the bucket only.
    # Articles 325f(8) and 325aj, Table 5: across buckets it stays inside the square root,
    # with gamma 0% to every other bucket; only bucket 25 is added outside (Article 325ao(2)) (#458).
    capital, _, buckets = run_delta(p, CSR_ROWS[:2] + OTHER_CSR_ROWS)
    k1 = math.sqrt(2 * 15_000**2 + 2 * 0.35 * 15_000**2)
    assert buckets[("CSR_NS", "MEDIUM", "18")][0] == approx(24_000 + 18_000)
    assert buckets[("CSR_NS", "MEDIUM", "18")][3] == "OTHER"
    assert capital["CSR_NS"]["MEDIUM"] == approx(math.sqrt(k1**2 + 42_000**2))
    k1_high = 15_000 * math.sqrt(2 + 2 * 0.4375)
    assert capital["CSR_NS"]["HIGH"] == approx(math.sqrt(k1_high**2 + 42_000**2))


def test_csr_other_sector_bucket_counts_in_the_radicand(p):
    # Without bucket 18 the radicand of buckets 1 and 3 is negative (test_csr_alternative_sb);
    # K18 squared inside the root makes it positive, so the alternative Sb is not used.
    capital, alt, buckets = run_delta(p, CSR_ROWS + OTHER_CSR_ROWS)
    k1 = math.sqrt(2 * 15_000**2 + 2 * 0.35 * 15_000**2)
    k2 = math.sqrt(20_000**2 + 18_000**2 + 2 * 0.35 * 0.65 * 20_000 * 18_000)
    s1, s2 = 30_000.0, -38_000.0
    radicand = k1**2 + k2**2 + 42_000**2 + 2 * 0.75 * s1 * s2
    assert radicand > 0 > radicand - 42_000**2
    assert not alt["CSR_NS"]["MEDIUM"]
    assert capital["CSR_NS"]["MEDIUM"] == approx(math.sqrt(radicand))
    assert buckets[("CSR_NS", "MEDIUM", "1")][1] == approx(s1)


def test_csr_bond_cds_basis_and_index_bucket(p):
    rows = [["1", "CSR_NS", 4, "BANK_A", "BOND", 3, 1_500_000], ["2", "CSR_NS", 4, "BANK_A", "CDS", 3, -1_400_000]]
    capital, _, _ = run_delta(p, rows)
    a, b = 75_000.0, -70_000.0
    assert capital["CSR_NS"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * 0.999 * a * b))
    rows = [["1", "CSR_NS", 19, "ITRAXX_MAIN", "CDS", 5, 1_000_000], ["2", "CSR_NS", 19, "CDX_IG", "CDS", 5, 1_000_000]]
    capital, _, _ = run_delta(p, rows)
    assert capital["CSR_NS"]["MEDIUM"] == approx(15_000 * math.sqrt(2 + 2 * 0.80))


# --------------------------------------------------------------------------
# CSR securitization not in the correlation trading portfolio (#538)
# --------------------------------------------------------------------------
def test_csr_sec_correlation_is_tranche_tenor_and_basis(p):
    # CRR Article 325am(1), Table 7: bucket 1 weighs 0.9% at every vertex. Article 325an(1): the
    # correlation is 40% between two tranches, 80% between two vertices and 99.9% between two curves,
    # multiplied; the qualifier is the tranche
    rows = [["1", "CSR_SEC_NCTP", 1, "T_A", "BOND", 5, 100_000], ["2", "CSR_SEC_NCTP", 1, "T_A", "CDS", 3, -50_000],
            ["3", "CSR_SEC_NCTP", 1, "T_B", "BOND", 5, 80_000]]
    capital, _, _ = run_delta(p, rows)
    a, b, c = 900.0, -450.0, 720.0
    radicand = a * a + b * b + c * c + 2 * (0.8 * 0.999 * a * b + 0.4 * a * c + 0.4 * 0.8 * 0.999 * b * c)
    assert capital["CSR_SEC_NCTP"]["MEDIUM"] == approx(math.sqrt(radicand))


def test_csr_sec_other_bucket_is_added_outside_the_square_root(p):
    # CRR Article 325an(2): K_25 is the sum of |WS|. Article 325ao(2): it is added to the risk class
    # requirement with no diversification; Article 325ao(1): gamma is 0% between the other buckets
    rows = [["1", "CSR_SEC_NCTP", 1, "T_A", "BOND", 5, 100_000], ["2", "CSR_SEC_NCTP", 2, "T_C", "BOND", 5, -100_000],
            ["3", "CSR_SEC_NCTP", 25, "T_X", "BOND", 5, 100_000], ["4", "CSR_SEC_NCTP", 25, "T_Y", "CDS", 1, -40_000]]
    capital, alt, buckets = run_delta(p, rows)
    assert buckets[("CSR_SEC_NCTP", "MEDIUM", "25")][0] == approx(3_500 + 1_400)
    assert buckets[("CSR_SEC_NCTP", "MEDIUM", "25")][3] == "OTHER;ADDED"
    for scenario in ref.SCENARIOS:
        assert capital["CSR_SEC_NCTP"][scenario] == approx(math.sqrt(900**2 + 1_500**2) + 4_900)
        assert not alt["CSR_SEC_NCTP"][scenario]
    # OTHER_ADDED FALSE keeps bucket 25 inside the square root, as bucket 18 of CSR_NS
    capital, _, buckets = run_delta(dataclasses.replace(p, csr_sec_other_added=False), rows)
    assert buckets[("CSR_SEC_NCTP", "MEDIUM", "25")][3] == "OTHER"
    assert capital["CSR_SEC_NCTP"]["MEDIUM"] == approx(math.sqrt(900**2 + 1_500**2 + 4_900**2))


def test_csr_sec_vega_and_curvature_take_the_tranche_correlation(p):
    # Vega: weight 100%; the sub-type is dropped, so two rows of a tranche and an option maturity are
    # one risk factor; rho = min(tranche rho x option maturity rho, 1) (Article 325ay(1) and (2)).
    rows = [["1", "CSR_SEC_NCTP", 1, "T_A", "BOND", 1, None, 100_000], ["2", "CSR_SEC_NCTP", 1, "T_A", "CDS", 1, None, 50_000],
            ["3", "CSR_SEC_NCTP", 1, "T_B", None, 5, None, -80_000]]
    capital, _, _ = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    rho = 0.4 * math.exp(-0.01 * 4 / 1)
    assert capital["CSR_SEC_NCTP"]["MEDIUM"] == approx(math.sqrt(150_000**2 + 80_000**2 - 2 * rho * 150_000 * 80_000))
    # Curvature: the CVRs of a tranche are merged across sub-types; rho is the tranche rho squared
    # (Article 325ay(5)), and the bucket takes the larger of the up and down requirements
    rows = [["1", "CSR_SEC_NCTP", 1, "T_A", "BOND", 10_000, -5_000], ["2", "CSR_SEC_NCTP", 1, "T_A", "CDS", 2_000, 1_000],
            ["3", "CSR_SEC_NCTP", 1, "T_B", None, -3_000, 6_000]]
    capital, _, buckets = run_curv(p, rows)
    up = math.sqrt(12_000**2 + 2 * 0.16 * 12_000 * -3_000)
    assert buckets[("CSR_SEC_NCTP", "MEDIUM", "1")][3] == "UP"
    assert capital["CSR_SEC_NCTP"]["MEDIUM"] == approx(up)


def test_csr_ctp_correlation_is_name_tenor_and_basis(p):
    # CRR Article 325ak, Table 6: bucket 4 weighs 8% at every vertex. Article 325al(1): the
    # correlation of Article 325ai, 35% between two names and 65% between two vertices, with a basis
    # correlation of 99.00%; the qualifier is the issuer of an underlying exposure
    rows = [["1", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 5, 100_000], ["2", "CSR_SEC_CTP", 4, "BANK_X", "CDS", 3, -50_000],
            ["3", "CSR_SEC_CTP", 4, "BANK_Y", "BOND", 5, 80_000]]
    capital, _, _ = run_delta(p, rows)
    a, b, c = 8_000.0, -4_000.0, 6_400.0
    radicand = a * a + b * b + c * c + 2 * (0.65 * 0.99 * a * b + 0.35 * a * c + 0.35 * 0.65 * 0.99 * b * c)
    assert capital["CSR_SEC_CTP"]["MEDIUM"] == approx(math.sqrt(radicand))
    # Vega: weight 100%; the rows of an issuer and an option maturity are one risk factor;
    # rho = min(name rho x option maturity rho, 1) (Article 325ay(1) and (2))
    rows = [["1", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 1, None, 100_000], ["2", "CSR_SEC_CTP", 4, "BANK_X", "CDS", 1, None, 50_000],
            ["3", "CSR_SEC_CTP", 4, "BANK_Y", None, 5, None, -80_000]]
    capital, _, _ = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    rho = 0.35 * math.exp(-0.01 * 4 / 1)
    assert capital["CSR_SEC_CTP"]["MEDIUM"] == approx(math.sqrt(150_000**2 + 80_000**2 - 2 * rho * 150_000 * 80_000))
    # Curvature: the CVRs of an issuer are merged across sub-types; rho is the name rho squared
    # (Article 325ay(5))
    rows = [["1", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 10_000, -5_000], ["2", "CSR_SEC_CTP", 4, "BANK_X", "CDS", 2_000, 1_000],
            ["3", "CSR_SEC_CTP", 4, "BANK_Y", None, -3_000, 6_000]]
    capital, _, buckets = run_curv(p, rows)
    assert buckets[("CSR_SEC_CTP", "MEDIUM", "4")][3] == "UP"
    assert capital["CSR_SEC_CTP"]["MEDIUM"] == approx(math.sqrt(12_000**2 + 2 * 0.35**2 * 12_000 * -3_000))


def test_csr_ctp_gamma_takes_the_rating_and_sector_factors(p):
    # CRR Article 325al(2), which takes Article 325aj: the rating factor is 1 within a credit
    # quality category of Table 6 and 50% across them (bucket 1 counts with steps 1 to 10); the sector
    # factor is Table 5, 0% with the other sector
    assert ref.gamma(p, "CSR_SEC_CTP", "4", "13") == approx(0.5)            # same sector, two categories
    assert ref.gamma(p, "CSR_SEC_CTP", "4", "5") == approx(0.05)            # same category, Table 5
    assert ref.gamma(p, "CSR_SEC_CTP", "1", "2") == approx(1.0)             # bucket 1 with steps 1 to 10
    assert ref.gamma(p, "CSR_SEC_CTP", "1", "11") == approx(0.5)
    assert ref.gamma(p, "CSR_SEC_CTP", "14", "18") == approx(0.0)
    rows = [["1", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 5, 100_000], ["2", "CSR_SEC_CTP", 13, "BANK_Z", "BOND", 5, -50_000]]
    capital, _, _ = run_delta(p, rows)
    assert capital["CSR_SEC_CTP"]["MEDIUM"] == approx(math.sqrt(8_000**2 + 8_000**2 - 2 * 0.5 * 8_000 * 8_000))


def test_csr_ctp_other_bucket_is_a_simple_sum_inside_the_root(p):
    # Article 325ai(2), through Article 325al(1): K_18 is the sum of |WS|; across buckets bucket 18
    # stays inside the square root with gamma 0%, as bucket 18 of CSR_NS (no OTHER_ADDED for the ACTP)
    rows = [["1", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 5, 100_000], ["2", "CSR_SEC_CTP", 18, "OTHER_U", "BOND", 5, 50_000],
            ["3", "CSR_SEC_CTP", 18, "OTHER_V", "CDS", 1, -30_000]]
    capital, _, buckets = run_delta(p, rows)
    assert buckets[("CSR_SEC_CTP", "MEDIUM", "18")][0] == approx(6_500 + 3_900)
    assert buckets[("CSR_SEC_CTP", "MEDIUM", "18")][3] == "OTHER"
    for scenario in ref.SCENARIOS:
        assert capital["CSR_SEC_CTP"][scenario] == approx(math.sqrt(8_000**2 + 10_400**2))


# --------------------------------------------------------------------------
# Equity, commodity and FX delta
# --------------------------------------------------------------------------
def test_equity_spot_repo_and_names(p):
    rows = [
        ["1", "EQ", 8, "BANK_A", "SPOT", None, 2_000_000],
        ["2", "EQ", 8, "BANK_B", "SPOT", None, -1_200_000],
        ["3", "EQ", 8, "BANK_A", "REPO", None, 50_000],
    ]
    capital, _, _ = run_delta(p, rows)
    a, b, r = 1_000_000.0, -600_000.0, 250.0
    k2 = a * a + b * b + r * r + 2 * (0.25 * a * b + 0.999 * a * r + 0.25 * 0.999 * b * r)
    assert capital["EQ"]["MEDIUM"] == approx(math.sqrt(k2))


def test_equity_cross_bucket_index(p):
    rows = [["1", "EQ", 8, "BANK_A", "SPOT", None, 2_000_000], ["2", "EQ", 12, "SX5E", "SPOT", None, -1_500_000]]
    capital, _, _ = run_delta(p, rows)
    a, b = 1_000_000.0, -225_000.0
    assert capital["EQ"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * 0.45 * a * b))



def test_equity_repo_rates_of_two_indices_take_the_index_correlation(p):
    # CRR Article 325aq(4) read for repo rates too (decision O4): 80% between two names of an index
    # bucket; the repo weight is the spot weight of bucket 12, 15%, divided by 100 (#473)
    rows = [["1", "EQ", 12, "SX5E", "REPO", None, 1_000_000], ["2", "EQ", 12, "SPX", "REPO", None, -500_000]]
    capital, _, _ = run_delta(p, rows)
    a, b = 0.0015 * 1_000_000, 0.0015 * -500_000
    assert capital["EQ"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * 0.80 * a * b))
    assert capital["EQ"]["HIGH"] == approx(math.sqrt(a * a + b * b + 2 * 1.00 * a * b))
    assert capital["EQ"]["LOW"] == approx(math.sqrt(a * a + b * b + 2 * 0.60 * a * b))


def test_equity_other_sector_bucket_sums_absolute_values(p):
    # CRR Article 325aq(5): Kb of bucket 11 is the sum of |WS|, with no offset between its names.
    # Article 325ar(b): gamma is 0% between bucket 11 and any other bucket (#473)
    rows = [["1", "EQ", 11, "A", "SPOT", None, 100_000], ["2", "EQ", 11, "B", "SPOT", None, -60_000],
            ["3", "EQ", 8, "BANK_A", "SPOT", None, 2_000_000]]
    capital, _, buckets = run_delta(p, rows)
    k11, k8 = 0.70 * 100_000 + 0.70 * 60_000, 1_000_000.0
    assert buckets[("EQ", "MEDIUM", "11")][0] == approx(k11)
    assert buckets[("EQ", "MEDIUM", "11")][1] == approx(0.70 * 40_000)
    assert buckets[("EQ", "MEDIUM", "11")][3] == "OTHER"
    for name in ref.SCENARIOS:
        assert capital["EQ"][name] == approx(math.sqrt(k8**2 + k11**2))


def test_commodity_tenor_and_location(p):
    rows = [
        ["1", "COM", 2, "BRENT", "ROTTERDAM", 0.5, 800_000],
        ["2", "COM", 2, "BRENT", "ROTTERDAM", 1, -500_000],
        ["3", "COM", 2, "WTI", "CUSHING", 1, 300_000],
    ]
    capital, _, _ = run_delta(p, rows)
    a, b, c = 280_000.0, -175_000.0, 105_000.0
    k2 = a * a + b * b + c * c + 2 * (0.99 * a * b + 0.95 * 0.99 * 0.999 * a * c + 0.95 * 0.999 * b * c)
    assert capital["COM"]["MEDIUM"] == approx(math.sqrt(k2))


def test_commodity_carbon_trading_buckets(p):
    # CRR Article 325as, Table 9: 3 electricity 60%, 3A EU ETS carbon trading 40%, 3B other carbon
    # trading 60%. Article 325au sets gamma by bucket number: 3A and 3B are within 1 to 10 (decision O5)
    rows = [
        ["1", "COM", 3, "POWER_DE", "EEX", 1, 100_000],
        ["2", "COM", "3A", "EUA", "ICE", 1, 100_000],
        ["3", "COM", "3b", "CCA", "ICE", 1, 100_000],
        ["4", "COM", 11, "OTHER", "X", 1, 100_000],
    ]
    capital, _, buckets = run_delta(p, rows)
    assert [buckets[("COM", "MEDIUM", b)][0] for b in ("3", "3A", "3B", "11")] == [approx(k) for k in
                                                                                 (60_000, 40_000, 60_000, 50_000)]
    e, a, b, o = 60_000.0, 40_000.0, 60_000.0, 50_000.0
    assert capital["COM"]["MEDIUM"] == approx(math.sqrt(e * e + a * a + b * b + o * o + 2 * 0.20 * (e * a + e * b + a * b)))
    assert ref.gamma(p, "COM", "3A", "3B") == ref.gamma(p, "COM", "3", "3A") == ref.gamma(p, "COM", "3B", "10") == 0.20
    assert ref.gamma(p, "COM", "3A", "11") == 0.0
    # Table 10 has one row 3, electricity and carbon trading, 40%: two allowances in 3A
    capital, _, _ = run_delta(p, [["1", "COM", "3A", "EUA", "ICE", 1, 100_000], ["2", "COM", "3A", "EUAA", "ICE", 1, 100_000]])
    assert capital["COM"]["MEDIUM"] == approx(math.sqrt(2 * 40_000.0**2 * (1 + 0.40)))
    # a label that is not a row of COM_BUCKETS is no bucket
    assert ref.delta_risk_factors(p, [["1", "COM", "3C", "EUA", "ICE", 1, 100_000]]) == []


def test_commodity_tenor_correlation_of_eu_ets_carbon_trading(p):
    # Delegated Regulation (EU) 2026/1221, Article 495r: until December 31, 2029 the tenor correlation
    # of Article 325at(2), 99%, is divided by 99.1% for EU ETS carbon trading delta risk
    assert ref.com_rho_tenor(p, "3A") == approx(0.99 / 0.991)
    assert ref.com_rho_tenor(p, "3") == ref.com_rho_tenor(p, "3B") == 0.99
    for bucket, rw, rho in (("3A", 0.40, 0.99 / 0.991), ("3B", 0.60, 0.99)):
        rows = [["1", "COM", bucket, "CO2", "ICE", 1, 1_000_000], ["2", "COM", bucket, "CO2", "ICE", 2, -1_000_000]]
        capital, _, _ = run_delta(p, rows)
        ws = rw * 1_000_000
        assert capital["COM"]["MEDIUM"] == approx(math.sqrt(2 * ws * ws * (1 - rho)))


def test_commodity_spot_sensitivity_goes_to_the_shortest_vertex(p):
    # CRR Article 325p(2) has no 0-year vertex; decision O6 assigns a spot sensitivity to 0.25 years
    rows = [["1", "COM", 7, "GOLD", "LONDON", 0, 1_000_000], ["2", "COM", 7, "GOLD", "LONDON", 0.25, -400_000],
            ["3", "COM", 7, "GOLD", "LONDON", None, 100_000]]
    rfs = ref.delta_risk_factors(p, rows)
    assert [(f.t1, f.a1) for f in rfs] == [(0.25, 700_000)]
    # SPOT_VERTEX = 0 keeps the tenor, which then has to be a vertex itself
    p.com["SPOT_VERTEX"] = 0.0
    assert [(f.t1, f.a1) for f in ref.delta_risk_factors(p, rows)] == [(0.25, -400_000)]
    p.vertices["COM_TENORS"] = [0, *p.vertices["COM_TENORS"]]
    assert sorted((f.t1, f.a1) for f in ref.delta_risk_factors(p, rows)) == [(0.0, 1_100_000), (0.25, -400_000)]


def test_mar_treatment_keeps_a_commodity_spot_sensitivity_at_0(p):
    # #669: COM_SPOT_TENOR = MAR keeps a tenor of 0 at 0, the first vertex of MAR21.13, without 0 in
    # COM_TENORS; SPOT_VERTEX stays the vertex of the CRR treatment
    rows = [["1", "COM", 7, "GOLD", "LONDON", 0, 1_000_000], ["2", "COM", 7, "GOLD", "LONDON", 0.25, -400_000]]
    p.com_spot_tenor = "MAR"
    assert sorted((f.t1, f.a1) for f in ref.delta_risk_factors(p, rows)) == [(0.0, 1_000_000), (0.25, -400_000)]
    assert 0 not in p.vertices["COM_TENORS"] and p.com["SPOT_VERTEX"] == 0.25
    p.com_spot_tenor = "CRR"
    assert [(f.t1, f.a1) for f in ref.delta_risk_factors(p, rows)] == [(0.25, 600_000)]


def test_offshore_codes_are_currencies_of_their_own_with_the_map_off(p):
    # #669: OFFSHORE_CCY_MAP = FALSE leaves the currency rows of CURRENCY_MAP out: CNH is read as CNH,
    # a bucket CURRENCIES does not list; the commodity rows still apply, so a metal stays out of FX
    assert ref.mapped_bucket(p, "FX", "CNH") == "CNY" and ref.mapped_bucket(p, "FX", "XAU") is None
    p.offshore_ccy_map = False
    assert ref.mapped_bucket(p, "FX", "CNH") == "CNH" and ref.mapped_bucket(p, "FX", "XAU") is None
    assert not ref._bucket_valid(p, "FX", "CNH")
    assert ref.mapped_codes(p, {"delta": [["1", "FX", "CNH", "CNH", None, None, 1]]}) == {}


def test_bucket_labels_sort_by_number_then_text():
    labels = ["10", "3B", "3", "11", "3A", "2", "10B", "10A"]
    assert sorted(labels, key=ref._bucket_sort_key) == ["2", "3", "3A", "3B", "10", "10A", "10B", "11"]
    assert sorted(["USD", "EUR", "GBP"], key=ref._bucket_sort_key) == ["EUR", "GBP", "USD"]


def test_fx_buckets_and_specified_pairs(p):
    rows = [["1", "FX", "USD", "USD", None, None, 3_000_000], ["2", "FX", "GBP", "GBP", None, None, -1_500_000]]
    capital, _, _ = run_delta(p, rows)
    a, b = 450_000.0 / SQRT2, -225_000.0 / SQRT2  # EUR/USD and EUR/GBP are most liquid pairs
    assert capital["FX"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * 0.60 * a * b))
    assert p.fx_specified_on  # CRR Article 325av(4)
    rfs = ref.delta_risk_factors(p, rows + [["3", "FX", "PLN", "PLN", None, None, 1]])
    rw = {f.bucket: f.rw for f in rfs}
    assert rw["USD"] == approx(0.15 / math.sqrt(2))  # EUR/USD is listed
    assert rw["GBP"] == approx(0.15 / math.sqrt(2))  # EUR/GBP is listed
    assert rw["PLN"] == approx(0.15)
    p.fx_specified_on = False
    assert {f.rw for f in ref.delta_risk_factors(p, rows)} == {0.15}


def test_fx_erm2_currency_and_permitted_peg(p):
    # CRR Article 325av(3): the krone against the euro takes its band, 2.25%, whichever is the reporting currency
    rows = [["1", "FX", "DKK", "DKK", None, None, 1_000_000], ["2", "FX", "USD", "USD", None, None, 1_000_000]]
    rw = {f.bucket: f.rw for f in ref.delta_risk_factors(p, rows)}
    assert rw == {"DKK": approx(0.0225), "USD": approx(0.15 / SQRT2)}
    p.reporting_ccy = "DKK"
    rows = [["1", "FX", "EUR", "EUR", None, None, 1_000_000], ["2", "FX", "USD", "USD", None, None, 1_000_000]]
    rw = {f.bucket: f.rw for f in ref.delta_risk_factors(p, rows)}
    assert rw == {"EUR": approx(0.0225), "USD": approx(0.15 / SQRT2)}  # USD/DKK is a most liquid pair
    # Article 325av(2)(a) and (5): the general weight divided by 3 (ERM II standard band) or by 2
    # (permitted constant peg); a pair with a weight of its own is not divided again
    p.reporting_ccy = "EUR"
    p.fx_rw_pairs[ref.ccy_pair("EUR", "PLN")] = ("DIVISOR", 3.0)
    p.fx_rw_pairs[ref.ccy_pair("SEK", "EUR")] = ("DIVISOR", 2.0)
    rows = [["1", "FX", "PLN", "PLN", None, None, 1], ["2", "FX", "SEK", "SEK", None, None, 1]]
    rw = {f.bucket: f.rw for f in ref.delta_risk_factors(p, rows)}
    assert rw == {"PLN": approx(0.05), "SEK": approx(0.075)}  # EUR/SEK is listed, yet not divided by sqrt(2)


def test_fx_reporting_currency_is_not_a_risk_factor(p):
    assert ref.delta_risk_factors(p, [["1", "FX", "EUR", "EUR", None, None, 1_000]]) == []


def test_currency_map_reads_cnh_as_cny_and_skips_metals(p):
    # #640: CURRENCY_MAP reads the offshore code CNH as CNY (CRR Article 325q(4)): the FX rows net
    # into one risk factor, the GIRR curves stay apart, and the CNY risk weight applies. A precious
    # metal named as a GIRR or FX bucket belongs to commodity bucket 7 (CRR Article 325as, Table 9):
    # its row is skipped, while a COM row of bucket 7 is kept
    delta = [["1", "FX", "CNH", "CNH", None, None, 1_000],
             ["2", "FX", "CNY", "CNY", None, None, -400],
             ["3", "GIRR", "CNH", "CNH_OIS", "YIELD", 5, 100],
             ["4", "GIRR", "CNY", "CNY_REPO", "YIELD", 5, 50],
             ["5", "FX", "XAU", "XAU", None, None, 1_000],
             ["6", "GIRR", "XPT", "XPT_LEASE", "YIELD", 5, 100],
             ["7", "COM", 7, "XAU", "LONDON", 0.25, 1_000]]
    fx = [f for f in ref.delta_risk_factors(p, delta) if f.rc == "FX"]
    assert [(f.bucket, f.qual, f.a1) for f in fx] == [("CNY", "CNY", 600)]
    assert fx[0].rw == ref.delta_rw(p, ref.RF("FX", "CNY", "CNY", "", 0.0, 0.0, 1.0))
    girr = [(f.bucket, f.qual) for f in ref.delta_risk_factors(p, delta) if f.rc == "GIRR"]
    assert sorted(girr) == [("CNY", "CNH_OIS"), ("CNY", "CNY_REPO")]
    assert [(f.rc, f.bucket) for f in ref.delta_risk_factors(p, delta) if f.rc == "COM"] == [("COM", "7")]
    inputs = {"delta": delta, "vega": [], "curvature": [], "drc": [], "rrao": []}
    assert ref.rejected_rows(p, inputs) == 2
    assert ref.mapped_codes(p, inputs) == {"CNH": ("CNY", 2, ["In_Delta"], True)}
    assert ref.mapped_bucket(p, "COM", "XAU") == "XAU"  # only GIRR and FX buckets are mapped


# --------------------------------------------------------------------------
# Vega
# --------------------------------------------------------------------------
def test_vega_risk_weights(p):
    # CRR Article 325ax(2), Table 1
    assert ref.vega_rw(p, "GIRR", "EUR") == 1.0
    assert ref.vega_rw(p, "CSR_NS", "10") == 1.0
    assert ref.vega_rw(p, "FX", "USD") == 1.0
    assert ref.vega_rw(p, "COM", "3A") == 1.0
    for bucket in ("1", "8", "12", "13"):       # large cap and indices
        assert ref.vega_rw(p, "EQ", bucket) == 0.7778
    for bucket in ("9", "10", "11"):            # small cap and other sector
        assert ref.vega_rw(p, "EQ", bucket) == 1.0


def test_vega_risk_weight_table_carries_other_values(p):
    # The table holds the weights themselves, so the liquidity horizon formula of another set of
    # rules, min(55% x sqrt(LH / 10), 100%), is entered as its results; a bucket row beats the * row
    p.vega_weights = [("EQ", "*", min(0.55 * math.sqrt(20 / 10), 1.0)), ("EQ", "9", 0.9), ("FX", "*", 1.0)]
    assert ref.vega_rw(p, "EQ", "5") == approx(0.55 * math.sqrt(2))     # 77.7817%
    assert ref.vega_rw(p, "EQ", "9") == 0.9
    rows = [["1", "EQ", "5", "A", None, 1, None, 1_000.0], ["2", "EQ", "9", "B", None, 1, None, 1_000.0]]
    weighted = {f.bucket: f.rw * f.a1 for f in ref.vega_risk_factors(p, rows)}
    assert weighted == {"5": approx(550.0 * math.sqrt(2)), "9": approx(900.0)}
    with pytest.raises(StopIteration):          # no row for the risk class
        ref.vega_rw(p, "GIRR", "EUR")


def test_vega_option_maturity_correlation(p):
    rows = [["1", "EQ", 8, "BANK_A", None, 0.5, None, 300_000], ["2", "EQ", 8, "BANK_A", None, 1, None, -100_000]]
    capital, _, _ = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    rw = 0.7778
    a, b = rw * 300_000, rw * -100_000
    rho = math.exp(-0.01 * 0.5 / 0.5)
    assert capital["EQ"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * rho * a * b))


def test_vega_across_buckets_uses_the_delta_gamma(p):
    # CRR Article 325ay(3): across buckets, vega takes the gamma of delta; FX: 60% (Article 325aw) (#473)
    rows = [["1", "FX", "USD", "USD", None, 1, None, 100_000], ["2", "FX", "GBP", "GBP", None, 1, None, -40_000]]
    capital, _, _ = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    a, b = 100_000.0, -40_000.0                 # the vega risk weight of FX is 100%
    k = lambda gamma: math.sqrt(a * a + b * b + 2 * gamma * a * b)  # noqa: E731
    assert capital["FX"]["MEDIUM"] == approx(k(0.60))
    assert capital["FX"]["HIGH"] == approx(k(0.75))
    assert capital["FX"]["LOW"] == approx(k(0.45))



def test_vega_other_sector_bucket_sums_absolute_values(p):
    # CRR Article 325aq(5) through Article 325ay(1): in equity bucket 11 the vega Kb is the sum of
    # |WS| too; its vega weight is 100%, that of bucket 8 is 77.78%, and gamma is 0% (#473)
    rows = [["1", "EQ", 11, "A", None, 1, None, 100_000], ["2", "EQ", 11, "B", None, 1, None, -60_000],
            ["3", "EQ", 8, "BANK_A", None, 1, None, 100_000]]
    capital, _, buckets = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    assert buckets[("EQ", "MEDIUM", "11")][:2] == (approx(160_000), approx(40_000))
    assert buckets[("EQ", "MEDIUM", "11")][3] == "OTHER"
    for name in ref.SCENARIOS:
        assert capital["EQ"][name] == approx(math.sqrt(77_780**2 + 160_000**2))


def test_vega_girr_underlying_maturity(p):
    rows = [["1", "GIRR", "EUR", None, None, 1, 5, 400_000], ["2", "GIRR", "EUR", None, None, 5, 10, -250_000]]
    capital, _, _ = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    rho = math.exp(-0.01 * 4 / 1) * math.exp(-0.01 * 5 / 5)
    a, b = 400_000.0, -250_000.0
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * rho * a * b))



VEGA_INFLATION_XCCY_ROWS = [
    ["1", "GIRR", "EUR", None, None, 1, 5, 400_000],            # yield surface (blank sub-type)
    ["2", "GIRR", "EUR", "HICP", "INFLATION", 1, None, 300_000],
    ["3", "GIRR", "EUR", "FR_CPI", "INFLATION", 5, None, -100_000],
    ["4", "GIRR", "EUR", "USD", "XCCY", 1, None, 200_000],      # the basis of EUR over USD
]


@pytest.mark.parametrize("inflation_factor, rho_inflation", [("CURRENCY", 1.0), ("CURVE", 0.999)])
def test_vega_girr_inflation_and_xccy_risk_factors(p, inflation_factor, rho_inflation):
    # MAR21.8 FAQ4: inflation and cross-currency basis vega along the option maturity only
    p.girr_inflation_factor = inflation_factor
    rfs = ref.vega_risk_factors(p, VEGA_INFLATION_XCCY_ROWS)
    assert sorted(f.sub for f in rfs) == ["INFLATION", "INFLATION", "XCCY", "YIELD"]
    capital, _, _ = ref.sbm_component(p, "VEGA", rfs)
    y, i1, i2, x = 400_000.0, 300_000.0, -100_000.0, 200_000.0   # vega RW for GIRR is 100%
    opt_1_5 = math.exp(-0.01 * 4 / 1)
    # the two inflation rows are one risk factor of the currency at two option maturities (CRR
    # Article 325l(5)), or two curves at 99.9% (MAR21.47 FAQ) when the parameter says CURVE
    pairs = (0.4 * y * i1                     # yield x inflation: 40%, same option maturity
             + opt_1_5 * 0.4 * y * i2
             + opt_1_5 * rho_inflation * i1 * i2)
    # cross-currency basis: 0% with every other GIRR risk factor
    expected = math.sqrt(y * y + i1 * i1 + i2 * i2 + x * x + 2 * pairs)
    assert capital["GIRR"]["MEDIUM"] == approx(expected)


def test_vega_girr_inflation_nets_per_currency_and_xccy_needs_an_admitted_base(p):
    rows = [["1", "GIRR", "EUR", "HICP", "INFLATION", 1, None, 300_000],
            ["2", "GIRR", "EUR", "FR_CPI", "INFLATION", 1, None, -100_000],
            ["3", "GIRR", "EUR", "EURUSD", "XCCY", 1, None, 200_000],  # not EUR or USD: rejected
            ["4", "GIRR", "EUR", "", "XCCY", 1, None, 200_000]]
    rfs = ref.vega_risk_factors(p, rows)
    assert [(f.qual, f.sub, f.a1) for f in rfs] == [("EUR", "INFLATION", 200_000)]
    p.girr_inflation_factor, p.girr_xccy_bases = "CURVE", set()
    assert [(f.qual, f.sub) for f in ref.vega_risk_factors(p, rows)] == [
        ("HICP", "INFLATION"), ("FR_CPI", "INFLATION"), ("EURUSD", "XCCY"), ("", "XCCY")]


def test_vega_girr_same_inflation_curve_correlates_by_option_maturity_only(p):
    rows = [["1", "GIRR", "EUR", "HICP", "INFLATION", 1, None, 300_000],
            ["2", "GIRR", "EUR", "HICP", "INFLATION", 5, None, -100_000]]
    capital, _, _ = ref.sbm_component(p, "VEGA", ref.vega_risk_factors(p, rows))
    rho = math.exp(-0.01 * 4 / 1)
    a, b = 300_000.0, -100_000.0
    assert capital["GIRR"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * rho * a * b))


def test_vega_girr_invalid_rows_are_skipped(p):
    rows = [["1", "GIRR", "EUR", "HICP", "INFLATION", 1, 5, 300_000],  # inflation takes no underlying maturity
            ["2", "GIRR", "EUR", "", "XCCY", 1, 0, 200_000],          # nor does the cross-currency basis
            ["3", "GIRR", "EUR", "", "CDS", 1, 5, 100_000],           # unknown GIRR sub-type
            ["4", "GIRR", "EUR", "", "YIELD", 1, None, 100_000]]      # a yield surface needs it
    assert ref.vega_risk_factors(p, rows) == []

def test_vega_sub_types_outside_girr(p):
    # CSR bond/CDS and equity spot are one vega risk factor per name; the
    # commodity sub-type is the delivery location (#245)
    rows = [["1", "CSR_NS", 1, "X", "BOND", 1, None, 100_000],
            ["2", "CSR_NS", 1, "X", "CDS", 1, None, 50_000],
            ["3", "EQ", 8, "A", "SPOT", 1, None, 70_000],
            ["4", "COM", 2, "BRENT", "ROTTERDAM", 1, None, 30_000]]
    rfs = ref.vega_risk_factors(p, rows)
    assert sorted((f.rc, f.qual, f.a1) for f in rfs) == [("COM", "BRENT", 30_000), ("CSR_NS", "X", 150_000),
                                                     ("EQ", "A", 70_000)]
    rejected = [["5", "CSR_NS", 1, "X", "LOAN", 1, None, 1_000],  # not a CSR curve
                ["6", "EQ", 8, "A", "REPO", 1, None, 1_000],      # repo rates have no vega (Article 325o(3))
                ["7", "FX", "USD", "", "SPOT", 1, None, 1_000]]   # FX takes no sub-type
    assert ref.vega_risk_factors(p, rejected) == []


def test_delta_fx_takes_no_sub_type(p):
    assert ref.delta_risk_factors(p, [["1", "FX", "USD", "", "SPOT", None, 1_000]]) == []
    assert len(ref.delta_risk_factors(p, [["1", "FX", "USD", "", None, None, 1_000]])) == 1


# --------------------------------------------------------------------------
# Curvature
# --------------------------------------------------------------------------
def run_curv(p, rows):
    return ref.sbm_component(p, "CURVATURE", ref.curvature_risk_factors(p, rows))


def test_curvature_bucket_selection_and_psi(p):
    rows = [["1", "EQ", 8, "BANK_A", None, -80_000, 40_000], ["2", "EQ", 8, "BANK_B", None, 20_000, -60_000]]
    capital, _, buckets = run_curv(p, rows)
    rho = 0.25**2
    k_up = math.sqrt(0 + 20_000**2 + 2 * rho * -80_000 * 20_000)
    k_dn = math.sqrt(40_000**2 + 0 + 2 * rho * 40_000 * -60_000)
    assert k_dn > k_up
    assert capital["EQ"]["MEDIUM"] == approx(k_dn)
    assert buckets[("EQ", "MEDIUM", "8")][1] == approx(-20_000)
    assert buckets[("EQ", "MEDIUM", "8")][3] == "DOWN"


def test_curvature_rejects_sub_types_without_curvature(p):
    # CRR Article 325l(9): no GIRR curvature for inflation or cross-currency basis; Article
    # 325o(4): no equity repo curvature; FX takes no sub-type (#245)
    accepted = [["1", "GIRR", "EUR", "", "YIELD", 1_000, 2_000, None],
                ["2", "GIRR", "EUR", "", None, 1_000, 2_000, None],
                ["3", "CSR_NS", 1, "X", "CDS", 1_000, 2_000, None],
                ["4", "EQ", 8, "A", "SPOT", 1_000, 2_000, None]]
    rfs = ref.curvature_risk_factors(p, accepted)
    assert sorted((f.rc, f.qual, f.a1) for f in rfs) == [("CSR_NS", "X", 1_000), ("EQ", "A", 1_000),
                                                      ("GIRR", "", 2_000)]
    rejected = [["5", "GIRR", "EUR", "", "INFLATION", 1_000, 2_000, None],
                ["6", "GIRR", "EUR", "", "XCCY", 1_000, 2_000, None],
                ["7", "CSR_NS", 1, "X", "LOAN", 1_000, 2_000, None],
                ["8", "EQ", 8, "A", "REPO", 1_000, 2_000, None],
                ["9", "FX", "USD", "", "SPOT", 1_000, 2_000, None]]
    assert ref.curvature_risk_factors(p, rejected) == []


def test_curvature_both_negative_has_no_cross_term(p):
    rows = [["1", "EQ", 8, "A", None, -10_000, 0], ["2", "EQ", 8, "B", None, -20_000, 0]]
    _, _, buckets = run_curv(p, rows)
    # K+ = 0 (psi removes the cross term); K- = 0; tie broken by the larger sum (0 > -30000)
    kb, sb, _, note = buckets[("EQ", "MEDIUM", "8")]
    assert kb == approx(0.0) and sb == approx(0.0) and note == "DOWN"


def test_curvature_across_buckets_floor_at_zero(p):
    rows = [["1", "FX", "USD", "USD", None, -40_000, -35_000], ["2", "FX", "GBP", "GBP", None, 15_000, 12_000]]
    capital, _, buckets = run_curv(p, rows)
    assert buckets[("FX", "MEDIUM", "USD")][1] == approx(-35_000)  # tie at K = 0 -> larger sum
    assert 15_000**2 + 2 * 0.36 * -35_000 * 15_000 < 0
    assert capital["FX"]["MEDIUM"] == approx(0.0)



def test_curvature_across_buckets_with_the_squared_gamma_in_each_scenario(p):
    # CRR Articles 325g(6) and 325ay(5): the FX gamma of 60% is squared, 36%, and the scenario
    # then gives 45% (x 1.25) and 27% (x 0.75, above 2 x 36% - 1) (#473)
    rows = [["1", "FX", "USD", "USD", None, 30_000, 10_000], ["2", "FX", "GBP", "GBP", None, 20_000, 5_000]]
    capital, _, buckets = run_curv(p, rows)
    assert buckets[("FX", "MEDIUM", "USD")][:2] == (approx(30_000), approx(30_000))
    assert buckets[("FX", "MEDIUM", "GBP")][3] == "UP"
    for name, gamma in (("MEDIUM", 0.36), ("HIGH", 0.45), ("LOW", 0.27)):
        assert capital["FX"][name] == approx(math.sqrt(30_000**2 + 20_000**2 + 2 * gamma * 30_000 * 20_000))


def test_curvature_across_buckets_psi(p):
    # CRR Article 325g(6): psi is 0 when both Sb are negative, 1 otherwise (#473)
    # Both negative: Kb = 0 and no cross term; without psi the result would be sqrt(2 x 36% x 35,000 x 12,000)
    rows = [["1", "FX", "USD", "USD", None, -40_000, -35_000], ["2", "FX", "GBP", "GBP", None, -15_000, -12_000]]
    capital, _, buckets = run_curv(p, rows)
    assert (buckets[("FX", "MEDIUM", "USD")][1], buckets[("FX", "MEDIUM", "GBP")][1]) == (approx(-35_000), approx(-12_000))
    assert capital["FX"]["MEDIUM"] == approx(0.0)
    # One negative: the cross term stays and lowers the requirement
    rows = [["1", "FX", "USD", "USD", None, 30_000, 10_000], ["2", "FX", "GBP", "GBP", None, -5_000, -8_000]]
    capital, _, buckets = run_curv(p, rows)
    assert buckets[("FX", "MEDIUM", "GBP")][:2] == (approx(0.0), approx(-5_000))
    assert capital["FX"]["MEDIUM"] == approx(math.sqrt(30_000**2 + 2 * 0.36 * 30_000 * -5_000))


def test_curvature_within_a_bucket_squares_the_correlation_before_the_scenario(p):
    # CRR Article 325ay(5) and 325h(2): the 25% of equity bucket 8 is squared, 6.25%, and the
    # scenario then gives 7.8125% and 4.6875% (#473)
    rows = [["1", "EQ", 8, "BANK_A", None, 30_000, 0], ["2", "EQ", 8, "BANK_B", None, 20_000, 0]]
    capital, _, _ = run_curv(p, rows)
    for name, rho in (("MEDIUM", 0.0625), ("HIGH", 0.078125), ("LOW", 0.046875)):
        assert capital["EQ"][name] == approx(math.sqrt(30_000**2 + 20_000**2 + 2 * rho * 30_000 * 20_000))


def test_curvature_fx_divisor(p):
    # CRR Article 325q(5) (#29, item 3): the discretion divides options that do not reference
    # the reporting currency; the approved alternative of Article 325q(6) (_ALL) divides every FX row
    rows = [["1", "FX", "USD", "USD", None, 30_000, 0, None], ["2", "FX", "USD", "USD", None, 30_000, 0, True]]
    assert run_curv(p, rows)[0]["FX"]["MEDIUM"] == approx(60_000)
    p.fx_curv_divisor_on = True
    assert run_curv(p, rows)[0]["FX"]["MEDIUM"] == approx(20_000 + 30_000)
    p.fx_curv_divisor_all_on = True
    assert run_curv(p, rows)[0]["FX"]["MEDIUM"] == approx(40_000)
    p.fx_curv_divisor_on = False
    assert run_curv(p, rows)[0]["FX"]["MEDIUM"] == approx(40_000)


@pytest.mark.parametrize("flag", ["maybe", "YES", "y", "No", "N", "1", "-1", "0", 1, -1, 0, 2, 0.5])
def test_curvature_reporting_ccy_flag_rejects_other_values(p, flag):
    # Only TRUE, FALSE or blank are accepted; an alias skips the row (#144)
    rows = [["1", "FX", "USD", "USD", None, 30_000, 0, flag], ["2", "FX", "GBP", "GBP", None, 10_000, 0, None]]
    capital, _, _ = run_curv(p, rows)
    assert capital["FX"]["MEDIUM"] == approx(10_000)


@pytest.mark.parametrize("flag, divided", [(None, True), ("", True), ("  ", True), (False, True), ("false", True),
                                           (" FALSE ", True), (True, False), ("TRUE", False), ("true", False)])
def test_curvature_reporting_ccy_flag_accepts_true_false_or_blank(p, flag, divided):
    p.fx_curv_divisor_on = True
    rows = [["1", "FX", "USD", "USD", None, 30_000, 0, flag]]
    capital, _, _ = run_curv(p, rows)
    assert capital["FX"]["MEDIUM"] == approx(20_000 if divided else 30_000)


def test_curvature_other_bucket(p):
    rows = [["1", "EQ", 11, "A", None, 10_000, -5_000], ["2", "EQ", 11, "B", None, 4_000, 7_000]]
    capital, _, _ = run_curv(p, rows)
    assert capital["EQ"]["MEDIUM"] == approx(max(14_000, 7_000))


def test_curvature_other_bucket_inside_the_square_root(p):
    # CRR Article 325g(6) with Article 325ar(b): gamma is 0% between bucket 11 and any other bucket,
    # and stays 0 when squared for curvature (Article 325ay(5)) and in every scenario (#458).
    rows = [["1", "EQ", 11, "A", None, 10_000, -5_000], ["2", "EQ", 11, "B", None, 4_000, 7_000],
            ["3", "EQ", 8, "BANK_A", None, 30_000, -10_000]]
    capital, _, buckets = run_curv(p, rows)
    assert buckets[("EQ", "MEDIUM", "11")][3] == "UP;OTHER"
    for scenario in ("LOW", "MEDIUM", "HIGH"):
        assert capital["EQ"][scenario] == approx(math.sqrt(30_000**2 + 14_000**2))


# --------------------------------------------------------------------------
# DRC
# --------------------------------------------------------------------------
def drc_row(obl, bucket, quality, seniority, notional, mv, maturity=1, lgd=None):
    return ["x", obl, bucket, quality, seniority, notional, mv, maturity, lgd]


def test_drc_jtd_long_short_and_maturity(p):
    total, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95)])
    assert obl["A"][3] == approx(0.75 * 100 + (95 - 100))
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", -100, -95)])
    assert obl["A"][4] == approx(70)
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95, maturity=0.1)])
    assert obl["A"][3] == approx(70 * 0.25)
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95, maturity=0.5)])
    assert obl["A"][3] == approx(70 * 0.5)
    assert total == approx(0.06 * 70)



def test_drc_jtd_of_a_long_is_floored_and_of_a_short_is_capped_at_zero(p):
    # CRR Article 325w(1) and (2): max(LGD x notional + P&L, 0) and min(LGD x notional + P&L, 0) (#473)
    total, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 10)])      # 75 - 90 = -15
    assert obl["A"][3:5] == (approx(0.0), approx(0.0)) and total == approx(0.0)
    total, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", -100, -10)])    # -75 + 90 = 15
    assert obl["A"][3:5] == (approx(0.0), approx(0.0)) and total == approx(0.0)


def test_drc_lgd_by_seniority_and_per_row(p):
    # CRR Article 325w(3) and (6): 100% for equity and non-senior debt, 75% for senior debt, 25% for
    # covered bonds; a number in the LGD column replaces it for the row (decision O7) (#473)
    rows = [drc_row("A", "CORP", "CQS3", "COVERED", 100, 100), drc_row("B", "CORP", "CQS3", "NON_SENIOR", 100, 100),
            drc_row("C", "CORP", "CQS3", "SENIOR", 100, 100), drc_row("D", "CORP", "CQS3", "EQUITY", 100, 100),
            drc_row("E", "CORP", "CQS3", "SENIOR", 100, 100, lgd=0.4), drc_row("F", "CORP", "CQS3", "SENIOR", 100, 100, lgd=0)]
    total, obl, _ = ref.drc(p, rows)
    assert [obl[name][3] for name in "ABCDEF"] == approx([25, 100, 75, 100, 40, 0])
    assert total == approx(0.06 * 340)


def test_drc_seniority_offsetting(p):
    # A senior short does not hedge an equity long ...
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS2", "EQUITY", 100, 100), drc_row("A", "CORP", "CQS2", "SENIOR", -100, -100)])
    assert obl["A"][3] == approx(100) and obl["A"][4] == approx(75)
    # ... but an equity short hedges a senior long
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS2", "SENIOR", 100, 100), drc_row("A", "CORP", "CQS2", "EQUITY", -60, -60)])
    assert obl["A"][3] == approx(15) and obl["A"][4] == approx(0)


def test_drc_hedge_benefit_ratio(p):
    rows = [drc_row("A", "CORP", "CQS3", "EQUITY", 100, 100), drc_row("B", "CORP", "CQS1", "EQUITY", -50, -50)]
    total, _, buckets = ref.drc(p, rows)
    hbr = 100 / 150
    assert buckets["CORP"][2] == approx(hbr)
    assert total == approx(max(0.06 * 100 - hbr * 0.005 * 50, 0))


def test_drc_buckets_do_not_offset(p):
    rows = [drc_row("A", "CORP", "CQS3", "EQUITY", 100, 100), drc_row("B", "SOV", "CQS3", "SENIOR", -100, -100)]
    total, _, _ = ref.drc(p, rows)
    assert total == approx(6.0)


def test_drc_risk_weights_by_credit_quality_step(p):
    # CRR Article 325y(1), Table 2: an equity long of 100 has a JTD of 100
    table = {"CQS1": 0.005, "CQS2": 0.03, "CQS3": 0.06, "CQS4": 0.15, "CQS5": 0.30, "CQS6": 0.50,
             "UNRATED": 0.15, "DEFAULTED": 1.0}
    for quality, weight in table.items():
        total, obl, _ = ref.drc(p, [drc_row("A", "CORP", quality, "EQUITY", 100, 100)])
        assert obl["A"][2] == approx(weight) and total == approx(weight * 100), quality
    # The rating bands of the Basel text are not credit qualities of the CRR table
    assert ref.drc(p, [drc_row("A", "CORP", "AA", "EQUITY", 100, 100)])[1] == {}


def test_drc_zero_risk_weight_exposure(p):
    # CRR Article 325y(2): 0% where the standardized approach for credit risk gives 0%. The
    # net JTD still counts in the hedge benefit ratio of its bucket (Article 325y(4)).
    total, obl, buckets = ref.drc(p, [drc_row("A", "SOV", "ZERO_RW", "SENIOR", 100, 100)])
    assert obl["A"][2:4] == (0.0, approx(75)) and total == 0
    rows = [drc_row("A", "SOV", "ZERO_RW", "SENIOR", 100, 100), drc_row("B", "SOV", "CQS3", "SENIOR", 100, 100),
            drc_row("C", "SOV", "CQS3", "SENIOR", -100, -100)]
    total, _, buckets = ref.drc(p, rows)
    hbr = 150 / 225
    assert buckets["SOV"][2] == approx(hbr)
    assert total == approx(0.06 * 75 - hbr * 0.06 * 75)
    # An obligor with a zero-weight position and a rated one takes the rated quality, the worst
    rows = [drc_row("A", "SOV", "ZERO_RW", "SENIOR", 100, 100), drc_row("A", "SOV", "CQS1", "SENIOR", 100, 100)]
    assert ref.drc(p, rows)[1]["A"][1:3] == ("CQS1", approx(0.005))


def test_drc_obligor_split_across_buckets_is_rejected(p):
    # CRR Article 325y(3) (#29, item 4a): every position of a split obligor is excluded
    rows = [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 100), drc_row("A", "SOV", "CQS3", "SENIOR", -50, -50),
            drc_row("B", "CORP", "CQS3", "SENIOR", 100, 100)]
    total, obl, buckets = ref.drc(p, rows)
    assert list(obl) == ["B"]
    assert total == approx(0.06 * 75)
    assert buckets["SOV"][:2] == (0, 0)


def test_drc_obligor_takes_the_worst_credit_quality(p):
    # A reading of CRR Article 325y(1) (#29, item 4b): the highest risk weight, in either order
    for first, second in (("CQS2", "CQS3"), ("CQS3", "CQS2")):
        rows = [drc_row("A", "CORP", first, "SENIOR", 100, 100), drc_row("A", "CORP", second, "SENIOR", 100, 100)]
        total, obl, _ = ref.drc(p, rows)
        assert obl["A"][1:3] == ("CQS3", approx(0.06))
        assert total == approx(0.06 * 150)
    # Equal risk weights keep the first quality
    rows = [drc_row("A", "CORP", "UNRATED", "SENIOR", 100, 100), drc_row("A", "CORP", "CQS4", "SENIOR", 100, 100)]
    assert ref.drc(p, rows)[1]["A"][1] == "UNRATED"


# --------------------------------------------------------------------------
# RRAO
# --------------------------------------------------------------------------
def test_rrao(p):
    rows = [["1", "EXOTIC", 5_000_000], ["2", "OTHER", 20_000_000], ["3", "UNKNOWN", 1_000]]
    assert ref.rrao(p, rows) == approx(50_000 + 20_000)
    assert ref.rrao(p, rows, multipliers=False) == approx(50_000 + 20_000)



def test_rrao_negative_gross_notional_is_rejected(p):
    # CRR Article 325u(3): the add-on is on the gross notional, which is not negative (#473)
    rows = [["1", "EXOTIC", -5_000_000], ["2", "OTHER", 1_000_000]]
    assert ref.rrao(p, rows) == approx(1_000)


def test_rrao_zero_multiplier_categories(p):
    # Delegated Regulation (EU) 2026/1221, Article 495p, and CRR Article 325u(4a): a multiplier
    # of 0; the requirement before the multipliers keeps the weight of each category.
    rows = [["1", "EXOTIC", 5_000_000], ["2", "REALIZED_VOL", 1_000_000], ["3", "BERMUDAN", 2_000_000],
            ["4", "CMS_SPREAD", 3_000_000], ["5", "EXOTIC_HEDGE", 4_000_000], ["6", "OTHER_HEDGE", 6_000_000]]
    assert ref.rrao(p, rows) == approx(50_000)
    assert ref.rrao(p, rows, multipliers=False) == approx(50_000 + 10_000 + 2_000 + 3_000 + 40_000 + 6_000)


def test_rrao_multiplier_is_a_parameter(p):
    # After the transitional period the multiplier goes back to 1; any other value scales the row
    rows = [["1", "BERMUDAN", 2_000_000], ["2", "OTHER", 1_000_000]]
    p.rrao_multiplier["BERMUDAN"] = 1.0
    assert ref.rrao(p, rows) == approx(2_000 + 1_000)
    p.rrao_multiplier["OTHER"] = 0.5
    assert ref.rrao(p, rows) == approx(2_000 + 500)
    assert ref.rrao(p, rows, multipliers=False) == approx(2_000 + 1_000)


# --------------------------------------------------------------------------
# Aggregation (CRR Articles 325c(2) and 325h; Delegated Regulation (EU) 2026/1221)
# --------------------------------------------------------------------------
AGGREGATION_INPUTS = {
    "delta": [["1", "GIRR", "EUR", "ESTR", "YIELD", 1, 1_000_000]], "vega": [], "curvature": [],
    "drc": [drc_row("A", "CORP", "CQS3", "SENIOR", 1_000_000, 1_000_000)],
    "rrao": [["1", "EXOTIC", 2_000_000], ["2", "BERMUDAN", 5_000_000]],
}


def test_sbm_multiplier_applies_to_the_largest_scenario_total(p):
    # Article 495s(1): 0.9 on the result of Article 325h(4); the scenario totals and SBM stay as they are
    summary = ref.run(p, AGGREGATION_INPUTS)["summary"]
    assert p.sbm_multiplier == 0.9 and p.market_risk_multiplier == 1.0
    assert summary["SBM"] == max(summary[f"SBM_{name}"] for name in ref.SCENARIOS) > 0
    # By hand: 1.6% / sqrt(2) on the EUR 1-year vertex; 75% x 1,000,000 at 6%; 1% x 2,000,000
    assert summary["SBM"] == approx(16_000 / SQRT2) and summary["DRC_NONSEC"] == approx(45_000)
    assert summary["TOTAL"] == approx(0.9 * 16_000 / SQRT2 + 45_000 + 20_000)
    assert summary["SBM_AFTER_MULTIPLIER"] == approx(0.9 * summary["SBM"])
    assert summary["DRC_NONSEC"] > 0 and summary["RRAO"] == approx(20_000)
    assert summary["RRAO_BEFORE_MULTIPLIER"] == approx(25_000)
    total = 0.9 * summary["SBM"] + summary["DRC_NONSEC"] + 20_000
    assert summary["TOTAL_BEFORE_MULTIPLIER"] == approx(total) and summary["TOTAL"] == approx(total)



def test_sbm_is_the_largest_scenario_total(p):
    # CRR Article 325h(4): the largest of the three scenario totals; on a tie the first of low,
    # medium and high is reported (interpretation 5, #138) (#473)
    def summary_of(*delta):
        return ref.run(p, {"delta": list(delta), "vega": [], "curvature": [], "drc": [], "rrao": []})["summary"]

    k = 11_000 / SQRT2
    eur = ["1", "GIRR", "EUR", "ESTR", "YIELD", 10, 1_000_000]
    summary = summary_of(eur, ["2", "GIRR", "USD", "SOFR", "YIELD", 10, -1_000_000])    # opposite signs: low
    assert summary["SBM_SCENARIO"] == "LOW" and summary["SBM"] == approx(math.sqrt(2 * k * k - 2 * 0.375 * k * k))
    summary = summary_of(eur, ["2", "GIRR", "USD", "SOFR", "YIELD", 10, 1_000_000])     # same sign: high
    assert summary["SBM_SCENARIO"] == "HIGH" and summary["SBM"] == approx(math.sqrt(2 * k * k + 2 * 0.625 * k * k))
    summary = summary_of(eur)                                                           # one risk factor: a tie
    assert summary["SBM_SCENARIO"] == "LOW" and summary["SBM"] == approx(k)


def test_aggregation_multipliers_are_parameters(p):
    # 1 for the SBM after the transitional period; Article 495v: the institution's own multiplier
    # scales the sum of the three components
    base = ref.run(p, AGGREGATION_INPUTS)["summary"]
    p.sbm_multiplier, p.market_risk_multiplier = 1.0, 0.85
    summary = ref.run(p, AGGREGATION_INPUTS)["summary"]
    assert summary["SBM"] == base["SBM"] == summary["SBM_AFTER_MULTIPLIER"]
    total = base["SBM"] + base["DRC_NONSEC"] + base["RRAO"]
    assert summary["TOTAL_BEFORE_MULTIPLIER"] == approx(total)
    assert summary["TOTAL"] == approx(0.85 * total)
    assert summary["TOTAL"] == approx(0.85 * (16_000 / SQRT2 + 45_000 + 20_000))    # by hand


def test_scenario_total_sums_risk_classes_and_components(p):
    # CRR Article 325h(3): the total of a scenario is the simple sum of the delta, vega and curvature
    # requirements of every risk class. One risk factor each, so the three scenarios are equal (#473)
    inputs = {
        "delta": [["1", "GIRR", "EUR", "ESTR", "YIELD", 10, 1_000_000], ["2", "FX", "USD", "USD", None, None, 1_000_000]],
        "vega": [["3", "EQ", 1, "A", None, 1, None, 100_000]],
        "curvature": [["4", "FX", "GBP", "GBP", None, 10_000, 0, None]],
        "drc": [], "rrao": [],
    }
    summary = ref.run(p, inputs)["summary"]
    total = 0.011 / SQRT2 * 1_000_000 + 0.15 / SQRT2 * 1_000_000 + 0.7778 * 100_000 + 10_000
    for name in ref.SCENARIOS:
        assert summary[f"SBM_{name}"] == approx(total)
    assert summary["SBM"] == approx(total) and summary["TOTAL"] == approx(0.9 * total)


# --------------------------------------------------------------------------
# CSR cross-bucket gamma (CRR Article 325aj, Table 5)
# --------------------------------------------------------------------------
@pytest.mark.parametrize(
    "b, c, expected",
    [
        ("1", "2", 1.0),  # same sector; bucket 1 counts as steps 1 to 3 for point (a)
        ("1", "3", 0.75),  # same category, sovereigns vs local authorities
        ("1", "11", 0.50),  # same sector, steps 1-3 vs 4-6 (point (a))
        ("3", "13", 0.5 * 0.05),  # rating x sector
        ("9", "10", 1.0),  # Member State and third-country covered bonds: one sector
        ("10", "13", 0.5 * 0.20),  # covered bonds vs financials of steps 4-6
        ("13", "18", 0.0),  # other sector: rating 1 (point (b)), sector 0
        ("2", "19", 0.45),  # IG index vs steps 1-3 (point (c))
        ("13", "19", 0.5 * 0.45),
        ("1", "19", 0.5 * 0.45),  # bucket 1 has no step under (c) (decision O3)
        ("13", "20", 0.45),  # HY index vs steps 4-6 (point (d))
        ("4", "20", 0.5 * 0.45),
        ("19", "20", 0.5 * 0.75),  # literal (c) and (d) (decision O3)
    ],
)
def test_csr_cross_bucket_gamma(p, b, c, expected):
    assert ref.gamma(p, "CSR_NS", b, c) == approx(expected)
    assert ref.gamma(p, "CSR_NS", c, b) == approx(expected)


def test_csr_rating_gamma_follows_article_325aj_on_every_pair(p):
    from regulatory_defaults import csr_rating_325aj

    for b in range(1, 21):
        for c in range(1, 21):
            if b != c:
                rb, rc = ref.csr_bucket(p, str(b))["rating"], ref.csr_bucket(p, str(c))["rating"]
                assert p.csr_rating[(rb, rc)] == csr_rating_325aj(b, c), (b, c)


def test_csr_sector_table_other_sector_column(p):
    assert all(p.csr_sector[("18", g)] == 0 for g in ["1", "3", "4", "5", "6", "7", "8", "9", "19", "20"])


def test_csr_bucket_10_sub_buckets(p):
    # Table 4: bucket 10 weighs 1.5% at credit quality step 1 and 2.5% at steps 2 to 3;
    # both are aggregated in bucket 10, with the name correlation between them.
    rows = [["1", "CSR_NS", "10A", "COVERED_A", "BOND", 5, 1_000_000],
            ["2", "CSR_NS", "10b", "COVERED_B", "BOND", 5, 1_000_000],
            ["3", "CSR_NS", 10, "COVERED_C", "BOND", 5, 1_000_000]]  # rejected: no step
    rfs = ref.delta_risk_factors(p, rows)
    assert [(f.bucket, f.rw_key, f.rw) for f in rfs] == [("10", "10A", 0.015), ("10", "10B", 0.025)]
    capital, _, buckets = run_delta(p, rows)
    assert list(buckets) == [("CSR_NS", s, "10") for s in ("LOW", "MEDIUM", "HIGH")]
    assert capital["CSR_NS"]["MEDIUM"] == approx(math.sqrt(15_000**2 + 25_000**2 + 2 * 0.35 * 15_000 * 25_000))


def test_csr_bucket_10_vega_and_curvature_take_the_bucket(p):
    vega = ref.vega_risk_factors(p, [["1", "CSR_NS", 10, "C", "BOND", 1, None, 100],
                                     ["2", "CSR_NS", "10A", "C", "BOND", 1, None, 50]])
    assert [(f.bucket, f.a1) for f in vega] == [("10", 150)]
    curvature = ref.curvature_risk_factors(p, [["1", "CSR_NS", "10B", "C", "BOND", 10, 5, None]])
    assert [f.bucket for f in curvature] == ["10"]


def test_fx_first_order_crosses(p):
    # The annex of the CRR lists every pair, so a cross of two listed pairs does not qualify
    # by itself: USD/DKK and USD/AUD are listed, AUD/DKK is not
    p.reporting_ccy = "DKK"
    rows = [["1", "FX", c, c, None, None, 1_000] for c in ("USD", "AUD", "PLN")]
    rw = {f.bucket: f.rw for f in ref.delta_risk_factors(p, rows)}
    assert rw == {"USD": approx(0.15 / math.sqrt(2)), "AUD": approx(0.15), "PLN": approx(0.15)}
    # MAR21.88 counts the first-order cross: the parameter carries that rule
    p.fx_first_order_crosses = True
    rw = {f.bucket: f.rw for f in ref.delta_risk_factors(p, rows)}
    assert rw == {"USD": approx(0.15 / math.sqrt(2)), "AUD": approx(0.15 / math.sqrt(2)), "PLN": approx(0.15)}


def test_most_liquid_pairs_of_the_annex():
    import regulatory_defaults as defaults

    pairs = defaults.most_liquid_pairs()
    assert len(pairs) == 202
    currencies = {c for pair in pairs for c in pair.split("/")}
    assert len(currencies) == 23
    assert not {f"{b}/{a}" for a, b in (pair.split("/") for pair in pairs)} & pairs  # no pair listed twice
    # with the euro, the 19 currencies whose weight was divisible under MAR21.88 too
    with_euro = {c for pair in pairs if "EUR" in pair.split("/") for c in pair.split("/")} - {"EUR"}
    assert with_euro == {"USD", "JPY", "GBP", "CHF", "CAD", "MXN", "CNY", "NZD", "RUB", "HKD", "SGD", "TRY", "KRW",
                         "SEK", "ZAR", "INR", "NOK", "BRL", "AUD"}
    # every pair of the 20 currencies that are not DKK, BGN or HRK, and those three against USD, JPY, GBP and CHF
    assert len(pairs) == 20 * 19 // 2 + 3 * 4


def test_csr_vega_uses_name_correlation_only(p):
    rows = [
        ["1", "CSR_NS", 1, "ITALY", "BOND", 1, None, 100_000],
        ["2", "CSR_NS", 1, "ITALY", "CDS", 1, None, -40_000],
        ["3", "CSR_NS", 1, "SPAIN", "BOND", 3, None, 50_000],
    ]
    rfs = ref.vega_risk_factors(p, rows)
    assert len(rfs) == 2  # bond and CDS vega of one issuer are one risk factor
    capital, _, _ = ref.sbm_component(p, "VEGA", rfs)
    rho = 0.35 * math.exp(-0.01 * 2 / 1)  # name x option maturity, no basis or tenor
    a, b = 60_000.0, 50_000.0
    assert capital["CSR_NS"]["MEDIUM"] == approx(math.sqrt(a * a + b * b + 2 * rho * a * b))


def test_csr_and_commodity_curvature_risk_factors(p):
    rows = [
        ["1", "CSR_NS", 1, "ITALY", "BOND", 10_000, -2_000],
        ["2", "CSR_NS", 1, "ITALY", "CDS", -4_000, 1_000],
        ["3", "COM", 2, "BRENT", "ROTTERDAM", 5_000, 0],
        ["4", "COM", 2, "BRENT", "CUSHING", 1_000, 0],
        ["5", "COM", 2, "WTI", "CUSHING", 3_000, 0],
    ]
    rfs = ref.curvature_risk_factors(p, rows)
    assert len([f for f in rfs if f.rc == "CSR_NS"]) == 1  # bond and CDS curves together
    capital, _, _ = ref.sbm_component(p, "CURVATURE", rfs)
    assert capital["CSR_NS"]["MEDIUM"] == approx(6_000)
    rho = 0.95**2  # commodity correlation squared; delivery location is not a curvature dimension
    assert capital["COM"]["MEDIUM"] == approx(math.sqrt(6_000**2 + 3_000**2 + 2 * rho * 6_000 * 3_000))


# --------------------------------------------------------------------------
# Invalid optional numerics and fractional buckets are rejected, not coerced
# --------------------------------------------------------------------------
def test_fractional_bucket_is_rejected(p):
    assert ref.delta_risk_factors(p, [["1", "EQ", 8.6, "A", "SPOT", None, 1_000]]) == []
    assert ref.delta_risk_factors(p, [["1", "EQ", "8.6", "A", "SPOT", None, 1_000]]) == []
    assert len(ref.delta_risk_factors(p, [["1", "EQ", 8.0, "A", "SPOT", None, 1_000]])) == 1


def test_nonnumeric_tenor_is_rejected(p):
    assert ref.delta_risk_factors(p, [["1", "COM", 2, "BRENT", "X", "abc", 1_000]]) == []
    assert ref.vega_risk_factors(p, [["1", "EQ", 8, "A", None, "abc", None, 1_000]]) == []


def test_drc_nonnumeric_maturity_or_lgd_is_rejected(p):
    total, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95, maturity="abc")])
    assert total == 0 and obl == {}
    total, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95, lgd="x")])
    assert total == 0 and obl == {}
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95, maturity=None)])
    assert obl["A"][3] == approx(70)  # blank maturity: one year


def test_drc_cash_equity_maturity_is_three_months_or_one_year(p):
    # CRR Article 325x(4): no cash-equity maturity between three months and one year.
    # Equity LGD is 100%: JTD = 1.0 x 100 + (95 - 100) = 95.
    for maturity, scale in [(0.25, 0.25), (1, 1), (3, 1), (None, 1)]:
        _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "EQUITY", 100, 95, maturity=maturity)])
        assert obl["A"][3] == approx(95 * scale), maturity
    for maturity in [0.1, 0.5, 0.99]:
        total, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "EQUITY", 100, 95, maturity=maturity)])
        assert total == 0 and obl == {}, maturity
    # The rule applies to cash equity only: a senior bond at 0.5 years is still scaled.
    _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "SENIOR", 100, 95, maturity=0.5)])
    assert obl["A"][3] == approx(70 * 0.5)


def test_drc_cash_equity_takes_any_maturity_with_the_parameter(p):
    # Delegated Regulation (EU) 2026/1221, Article 495q(a): a cash equity that hedges a derivative
    # may take the derivative's maturity. EQUITY_ANY_MATURITY lets the row in; the scaling of
    # CRR Article 325x(3), with its three-month floor, still applies.
    p.drc_equity_any_maturity = True
    for maturity, scale in [(0.1, 0.25), (0.25, 0.25), (0.5, 0.5), (0.99, 0.99), (1, 1), (3, 1), (None, 1)]:
        _, obl, _ = ref.drc(p, [drc_row("A", "CORP", "CQS3", "EQUITY", 100, 95, maturity=maturity)])
        assert obl["A"][3] == approx(95 * scale), maturity



def sec_row(portfolio, pool, tranche, bucket, mv, maturity=1, rw=0.2, product="TRANCHED", quality=None, cash=None):
    return ["x", portfolio, pool, tranche, bucket, product, rw, quality, mv, maturity, cash]


def test_drc_sec_jtd_is_the_market_value_netted_per_tranche_and_scaled_by_maturity(p):
    # CRR Articles 325z(1) and (2), 325x(3) through 325z(5); weight 8% x RW (Article 325aa(1))
    rows = [sec_row("NCTP", "P1", "A", "RMBS_EUROPE", 500, maturity=5),
            sec_row("NCTP", "P1", "A", "RMBS_EUROPE", -200, maturity=0.5),
            sec_row("NCTP", "P1", "B", "RMBS_EUROPE", -100)]
    out = ref.drc_sec(p, rows)
    a = out["groups"][("NCTP", "P1", "A", "TRANCHED")]
    assert a[0] == "RMBS_EUROPE" and a[1] == approx(0.016) and a[2] == approx(400) and a[3] == 0
    lg, sh, ratio, wl, wsh, charge = out["buckets"][("NCTP", "RMBS_EUROPE")]
    assert (lg, sh, ratio) == (approx(400), approx(100), approx(0.8))
    assert charge == approx(0.016 * 400 - 0.8 * 0.016 * 100)
    assert out["NCTP"] == approx(charge) and out["CTP"] == 0


def test_drc_sec_buckets_outside_the_actp_are_floored_and_added(p):
    # CRR Article 325aa(6) and (7): the formula of Article 325y(4) per bucket, then the sum
    rows = [sec_row("NCTP", "P1", "A", "CLO_EUROPE", -100, rw=1),
            sec_row("NCTP", "P2", "A", "CMBS_ASIA", 100, rw=0.5),
            sec_row("NCTP", "P3", "A", "CORPORATE", 100, rw=12.5)]
    out = ref.drc_sec(p, rows)
    assert [b for _, b in out["buckets"]] == ["CORPORATE", "CMBS_ASIA", "CLO_EUROPE"]
    assert out["buckets"][("NCTP", "CLO_EUROPE")][5] == 0
    assert out["NCTP"] == approx(0.04 * 100 + 1.0 * 100)
    # A bucket outside DRC_SEC_BUCKETS is rejected
    assert ref.drc_sec(p, [sec_row("NCTP", "P1", "A", "RMBS_MARS", 100)])["groups"] == {}


def test_drc_sec_cash_cap_applies_outside_the_actp_only(p):
    # CRR Article 325aa(3): the weighted amount of a cash exposure is capped at its fair value;
    # Article 325ad(1)(b) takes only the weight of Article 325aa(1)
    rows = [sec_row("NCTP", "P1", "A", "CORPORATE", 100, rw=15, cash="Y")]
    group = ref.drc_sec(p, rows)["groups"][("NCTP", "P1", "A", "TRANCHED")]
    assert group[4] == approx(100) and group[6] is True
    mixed = rows + [sec_row("NCTP", "P1", "A", "CORPORATE", 10, rw=15, cash="N")]
    assert ref.drc_sec(p, mixed)["groups"][("NCTP", "P1", "A", "TRANCHED")][6] is False
    actp = [sec_row("CTP", "IDX", "0-3%", "IDX", 100, rw=15, cash="Y")]
    group = ref.drc_sec(p, actp)["groups"][("CTP", "IDX", "0-3%", "TRANCHED")]
    assert group[4] == approx(1.2 * 100) and group[6] is False


def test_drc_sec_actp_ratio_spans_the_portfolio_and_halves_a_negative_bucket(p):
    # CRR Article 325ad(1)-(4): non-tranched hedges take the weight of their credit quality, one
    # bucket per index, one ratio over the whole ACTP, max(sum(max(c,0) + 0.5 min(c,0)), 0)
    rows = [sec_row("CTP", "IDX_A", "3-6%", "IDX_A", 300, rw=0.6),
            sec_row("CTP", "IDX_A", None, "IDX_A", -400, rw=None, product="NON_TRANCHED", quality="CQS3"),
            sec_row("CTP", "IDX_B", "7-15%", "IDX_B", -200, rw=0.3),
            sec_row("CTP", "IDX_B", None, "IDX_B", 30, rw=None, product="NON_TRANCHED", quality="CQS2")]
    out = ref.drc_sec(p, rows)
    wts = 330 / 930
    a = out["buckets"][("CTP", "IDX_A")]
    b = out["buckets"][("CTP", "IDX_B")]
    assert a[2] == approx(wts) and b[2] == approx(wts)
    assert a[5] == approx(0.048 * 300 - wts * 0.06 * 400)
    assert b[5] == approx(0.03 * 30 - wts * 0.024 * 200) and b[5] < 0
    assert out["CTP"] == approx(max(max(a[5], 0) + 0.5 * b[5], 0))
    # A tranche outside the ACTP is the only product there
    assert ref.drc_sec(p, [sec_row("NCTP", "P", None, "CORPORATE", 1, product="NON_TRANCHED",
                                   quality="CQS1")])["groups"] == {}


def test_drc_sec_group_takes_its_highest_weight_and_a_split_group_is_rejected(p):
    rows = [sec_row("NCTP", "P1", "A", "CORPORATE", 100, rw=0.2),
            sec_row("NCTP", "P1", "A", "CORPORATE", 50, rw=0.5)]
    assert ref.drc_sec(p, rows)["groups"][("NCTP", "P1", "A", "TRANCHED")][1] == approx(0.04)
    split = [sec_row("NCTP", "P1", "A", "CORPORATE", 100), sec_row("NCTP", "P1", "A", "CLO_ASIA", 50)]
    assert ref.drc_sec(p, split)["groups"] == {}


def test_drc_sec_invalid_rows_are_rejected(p):
    bad = [sec_row("OTHER", "P", "A", "CORPORATE", 1), sec_row("NCTP", None, "A", "CORPORATE", 1),
           sec_row("NCTP", "P", None, "CORPORATE", 1), sec_row("NCTP", "P", "A", "CORPORATE", 1, product="X"),
           sec_row("CTP", "P", "A", None, 1), sec_row("NCTP", "P", "A", "CORPORATE", "x"),
           sec_row("NCTP", "P", "A", "CORPORATE", 1, maturity="x"),
           sec_row("NCTP", "P", "A", "CORPORATE", 1, cash="maybe"),
           sec_row("NCTP", "P", "A", "CORPORATE", 1, rw=-0.1), sec_row("NCTP", "P", "A", "CORPORATE", 1, rw=None),
           sec_row("CTP", "P", None, "P", 1, product="NON_TRANCHED", quality="AA")]
    for row in bad:
        assert ref.drc_sec(p, [row])["groups"] == {}, row


def test_input_reader_reads_a_boolean_formatted_number_as_the_flag_it_shows():
    # LibreOffice saves TRUE as 1 with a TRUE/FALSE format; a plain 1 is no flag (#144)
    import openpyxl

    ws = openpyxl.Workbook().active
    assert ws is not None
    fmt = '"TRUE";"TRUE";"FALSE"'
    cells: list[tuple[int | str, str]] = [
        (1, fmt), (0, fmt), (2, fmt), (-1, fmt), (1, "General"), (0, "#,##0.####"), ("TRUE", "@")
    ]
    for i, (v, f) in enumerate(cells, start=1):
        ws.cell(1, i).value = v
        ws.cell(1, i).number_format = f
    assert [ref._cell_value(ws.cell(1, i)) for i in range(1, 8)] == [True, False, True, True, 1, 0, "TRUE"]


def test_the_fingerprint_takes_the_smallest_and_largest_numbers() -> None:
    # Scaling to fifteen digits must not overflow at either end of the Double range (#596)
    for value in (5e-324, 1e-300, 2.2250738585072014e-308, 1.7976931348623157e308):
        assert len(ref.rows_fingerprint([[value], [-value]])) == 16
    assert ref.rows_fingerprint([[1e-300]]) != ref.rows_fingerprint([[1.0000000000001e-300]])
