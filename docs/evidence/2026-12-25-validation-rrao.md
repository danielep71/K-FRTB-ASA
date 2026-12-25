# 📐 Residual risk add-on validation — December 25, 2026

This is the record of issue #655. I ran the residual risk cases of the
synthetic suite (#649) through an independent analytical calculation written
from the CRR text and through the three external implementations of the
[benchmark](../benchmark.md), compared each with my reference, and set out
the eligibility conditions of each category of `RRAO_RW` from the text. The
VBA engine is reconciled with the reference on every case of the suite in
CI.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `3ea7426283348dda562754915ebf1f73efc3e89e`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The 4 cases of the suite with residual risk rows: `AGG-EMPTY-CLASSES`, `AGG-TRANSITIONAL`, `REJECT-RRAO` and `RRAO-CATEGORIES`, 10 rows in all, every category of `RRAO_RW` among them |
| Compared | `RRAO` with every source and `RRAO_BEFORE_MULTIPLIER` with the analytical calculation, which also gives the weight, the multiplier and the add-on of each category; at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_rrao.py`, standard library only, written from CRR Article 325u and Article 495p of Delegated Regulation (EU) 2026/1221 without reading the reference, the VBA, the methodology or the multipliers of the workbook. 30 tests in `tests/test_analytical_rrao.py` |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime (`--regime crr`). **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set (`--regime crr`), with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, in the full suite of this pull request. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | Every source matches the reference on all 4 cases: no difference to classify |

## ▶️ How it was run

Each implementation runs only in its own environment, outside the
repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_rrao.py SUITE/CASE ANALYTICAL/CASE.csv
MIT_ENV/bin/python tools/benchmark_python_mit.py SUITE/CASE IMPL_DIR OUT/mit --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py SUITE/CASE OUT/gpl --regime crr [--diagnostic]
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/IMPL/results.csv
```

The adapters map each category to the exotic or the other weight by the
weight of the workbook. The adapter of A marks a category with a multiplier
of 0 as exempt, which A's EU regime applies; those of B and C leave its rows
out, since neither has such a multiplier. The three are evidence for the
weights and the sum, not for the multipliers or for which category an
instrument belongs to.

## 📋 Status by case

The statuses are those of #658.

| Case | Analytical | A | B | B, diagnostic | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- | --- |
| `AGG-EMPTY-CLASSES` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `AGG-TRANSITIONAL` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `REJECT-RRAO` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `RRAO-CATEGORIES` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |

`RRAO-CATEGORIES` holds one row of each of the seven categories: an add-on
of 84,700 before the multipliers and 55,000 after them, the exotic and other
rows alone. `REJECT-RRAO` keeps its row with a valid notional; its rows with an
unknown category or a negative notional are rejected before the export, and the calculation refuses a negative notional itself.

## 🧾 Eligibility of the categories

The category is an input: the workbook does not classify instruments and
does not check the permission of Article 325u(4a). The analytical
calculation set out the conditions of each category from the text; they
agree with the methodology, category by category.

| Category | Provision | Conditions in the text | Weight | Multiplier |
| --- | --- | --- | ---: | --- |
| `EXOTIC` | Article 325u(2)(a) | An exotic underlying: an underlying exposure outside the delta, vega and curvature treatments of the sensitivities-based method and outside the default risk charge | 1.0% (Article 325u(3)(a)) | 1 |
| `OTHER` | Article 325u(2)(b) | (i) subject to vega and curvature and with pay-offs that cannot be replicated as a finite linear combination of plain-vanilla options on a single underlying; or (ii) a position of the ACTP, its hedges of Article 325(8) aside | 0.1% (Article 325u(3)(b)) | 1 |
| `REALIZED_VOL` | Articles 325u(2)(a) and 495p(a) | References future realized volatility as an underlying and would not attract the add-on for another reason | 1.0% | 0 until December 31, 2029 |
| `BERMUDAN` | Articles 325u(2)(b)(i) and 495p(b) | An option exercisable on a finite set of predetermined dates that would not attract the add-on for another reason | 0.1% | 0 until December 31, 2029 |
| `CMS_SPREAD` | Articles 325u(2)(b)(i) and 495p(c) | An option on the difference between two constant maturity swap rates in the same currency that would not attract the add-on for another reason | 0.1% | 0 until December 31, 2029 |
| `EXOTIC_HEDGE` | Articles 325u(2)(a) and 325u(4a) | Aims solely to hedge positions with a residual risk add-on and bears the same type of residual risk, with the permission of the competent authority; the calculated add-on is still reported | 1.0% | 0 until December 31, 2032 |
| `OTHER_HEDGE` | Articles 325u(2)(b) and 325u(4a) | As `EXOTIC_HEDGE`, for a residual risk of point (b) | 0.1% | 0 until December 31, 2032 |

Every category is subject to the exclusions of Article 325u(4): an
instrument listed on a recognized exchange, eligible for central clearing,
or perfectly offsetting another trading book position bears no add-on. The
workbook leaves these to the bank, which enters only the instruments in
scope. The criteria of the hedges of Article 325u(4a) are left to an EBA
regulatory technical standard (Article 325u(6); EBA/RTS/2024/20, a final
draft not adopted).

Two readings of the analytical calculation go beyond my own, without effect
on the suite: an instrument with two features of Article 495p together, such
as a Bermudan option on a CMS spread, does not qualify, each feature being
another reason for the add-on; and an instrument that qualifies under both
Article 495p and Article 325u(4a) keeps the longer exemption. It places
realized volatility under point (a) from the candidates Article 325u(5)
names; I rely on Delegated Regulation (EU) 2022/2328, which it was not
given.

## 🗺️ Coverage

- The charge, which A and B covered, now has the analytical calculation and
  C.
- The multipliers of 0, which only A covered through an exemption flag its
  adapter sets from my parameters, now have the analytical calculation.

## ⚠️ Limitations

- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness. Listing the category codes of the case, it saw the
  weights of `RRAO_RW`, which match those it typed from Article 325u(3), so
  its weights are not fully independent; it did not see the multipliers.
- Which instrument belongs to which category, the exclusions of Article
  325u(4) and the permission of Article 325u(4a) are the bank's: the
  workbook takes the category as input, and nothing here validates the
  classification of real instruments.
- The multipliers are parameters: the workbook does not end them on their
  dates, so `P_RRAO` has to be updated when a transitional rule ends.
- The suite is synthetic: 10 rows over 4 cases.
