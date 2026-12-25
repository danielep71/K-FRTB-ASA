# 📐 Aggregation and transitional rules validation — December 25, 2026

This is the record of issue #656. I ran the aggregation cases of the
synthetic suite (#649) through an independent analytical calculation written
from the CRR text and through the three external implementations of the
[benchmark](../benchmark.md), compared each with my reference, and switched
each transitional rule of Delegated Regulation (EU) 2026/1221 that the
workbook carries on and off. The VBA engine is reconciled with the reference
on every case of the suite in CI.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `48638f54ad6871b16503ef1fcb32dc8fd0776e1b`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The analytical calculation on all 54 cases of the suite. The implementations on the 9 cases that test the aggregation or a transitional rule: the 7 `AGG-*` cases, `DRC-EQUITY-MATURITY` and `RRAO-CATEGORIES` |
| Compared | The `Out_Summary` measures: `SBM_LOW`, `SBM_MEDIUM`, `SBM_HIGH`, `SBM_SCENARIO`, `SBM`, `SBM_AFTER_MULTIPLIER`, the three DRC parts and `DRC`, `RRAO_BEFORE_MULTIPLIER`, `RRAO`, `TOTAL_BEFORE_MULTIPLIER` and `TOTAL`; with A and B, which run without the multipliers, `TOTAL_WITHOUT_MULTIPLIERS`. At the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_total.py`, standard library only, written from CRR Articles 325c(2) and 325h(3) and (4) and Articles 495s and 495v of Delegated Regulation (EU) 2026/1221 without reading the reference, the VBA or the methodology. It takes the charge of each risk class, component and scenario, the DRC parts and the RRAO from the six analytical modules of #650 to #655, and adds the aggregation. 31 tests in `tests/test_analytical_total.py` |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime (`--regime crr`). **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set (`--regime crr`), with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, in the full suite of this pull request. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | The analytical calculation matches every measure on 53 of the 54 cases; on `CSR-EVERY-BUCKET` the SBM differs by decision O3 of the [delta record](2026-12-23-validation-delta.md), already recorded there. Every on/off variant matches. A and B match wherever they carry the components; C gives no total. No defect found |

## ▶️ How it was run

Each implementation runs only in its own environment, outside the
repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_total.py SUITE/CASE ANALYTICAL/CASE.csv
MIT_ENV/bin/python tools/benchmark_python_mit.py SUITE/CASE IMPL_DIR OUT/mit --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py SUITE/CASE OUT/gpl --regime crr [--diagnostic]
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/IMPL/results.csv
```

For the variants, a scratch script changed one parameter at a time in the
reference run and the same setting in the case given to the analytical
calculation, and compared the two summaries; it is not part of the
repository.

The engines of A and B give the SBM total of each scenario and the largest;
the scenario named in `SBM_SCENARIO` is the adapters' choice, so they are not
evidence for the reported scenario on a tie. B gives the totals only when a
case also holds default and residual risk rows. The adapter of C gives the
charge of each risk class and the DRC and RRAO parts, but no total.

## 📋 Status by case

The statuses are those of #658. A case is NOT COVERED by an implementation
that gives none of the measures compared.

| Case | Analytical | A | B | B, diagnostic | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- | --- |
| `AGG-SINGLE-FACTOR` | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `AGG-NETTING-TO-ZERO` | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `AGG-ALTERNATIVE-SB` | ✅ PASS | 🟡 EXPLAINED DIFFERENCE | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `AGG-LOW-SCENARIO` | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `AGG-HIGH-SCENARIO` | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `AGG-EMPTY-CLASSES` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `AGG-TRANSITIONAL` | ✅ PASS | 🟡 EXPLAINED DIFFERENCE | 🟡 EXPLAINED DIFFERENCE | 🟡 EXPLAINED DIFFERENCE | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `DRC-EQUITY-MATURITY` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED |
| `RRAO-CATEGORIES` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ⬜ NOT COVERED | ⬜ NOT COVERED |

The two explained differences are of scope:

- **`AGG-ALTERNATIVE-SB`**: A does not carry credit spread risk of
  non-securitizations ([#488](2026-12-15-benchmark-crr3.md)), the only class
  of the case, so its SBM is 0.
- **`AGG-TRANSITIONAL`**: the SBM totals match; A and B give a total without
  multipliers of 135,056.35 against my 200,656.35. The gap of 65,600 is the
  DRC of securitizations, 40,000 outside and 25,600 inside the ACTP, which
  neither carries.

On `AGG-SINGLE-FACTOR` and `AGG-TRANSITIONAL` the three scenario totals are
equal; on `AGG-LOW-SCENARIO` the low scenario binds, on `AGG-HIGH-SCENARIO`
the high one, and on `AGG-ALTERNATIVE-SB` the medium one.

## 🔀 Transitional rules on and off

Each rule was run with the value of the template and with the rule off. The
analytical calculation matches the reference on every variant.

| Rule | Provision | Case | On | Off |
| --- | --- | --- | --- | --- |
| SBM multiplier | Article 495s(1) | `AGG-TRANSITIONAL`, `AGG-HIGH-SCENARIO` | ✅ 0.9 | ✅ 1 |
| Bank-specific multiplier | Article 495v | `AGG-TRANSITIONAL`, `AGG-HIGH-SCENARIO` | ✅ 1.2 and 0.95 | ✅ 1 |
| Multipliers of 0 of the residual risk add-on | Article 495p and Article 325u(4a) | `RRAO-CATEGORIES` | ✅ 84,700 to 55,000 | Run in [#655](2026-12-25-validation-rrao.md) |
| Divisor of 99.1% of EU ETS carbon trading | Article 495r | `COM-ETS-TENORS` | ✅ | ✅ divisor 1 |
| Cash equity at any maturity | Article 495q(a) | `DRC-EQUITY-MATURITY` | ✅ | ✅ the six-month row rejected |

## 🧮 Readings of the analytical calculation

It read the text the way the methodology does, on each point:

- **Scenario selection** (Article 325h(3) and (4)): delta, vega and curvature
  are summed across all risk classes for each scenario, and the
  requirement is the largest of the three totals. The selection is made on
  the total, not on each risk class.
- **Ties**: the text is silent, since the amount is the same whichever
  scenario is named. It chose, on its own, to name the first in the order
  low, medium, high, the order of interpretation 5 of the
  [methodology](../methodology.md).
- **Sum** (Article 325c(2)): the SBM, the DRC and the RRAO are added without
  diversification.
- **SBM multiplier** (Article 495s(1)): 0.9 on the result of Article
  325h(4), so after the scenario selection, on the SBM alone, until
  December 31, 2029.
- **Bank-specific multiplier** (Article 495v(1) and (5)): optional, on the
  whole requirement, after the other transitional treatments.

## 🔎 Observation

`AGG-TRANSITIONAL` runs with a bank-specific multiplier of 1.2. Article
495v(5) calibrates the multiplier as the ratio of the requirement under the
earlier rules to the requirement under the current ones, and paragraph 1
allows it only where the current one is higher, so a calibrated value is
below 1. The analytical calculation applies 1.2 and warns. The workbook
accepts any value greater than zero and leaves the conditions of the article
to the institution, as the methodology states; the case uses 1.2 to make the
multiplier visible in the total. No change is made here.

## 🗺️ Coverage

- The SBM total by scenario, the largest and the tie, which only A and B
  covered in part, now have the analytical calculation. A, whose totals now
  match on the aggregation cases within its classes, moves to covered for
  the totals and the largest; B stays partial.
- The SBM multiplier, the total and the bank-specific multiplier, which no
  source covered, now have the analytical calculation.
- The divisor of EU ETS carbon trading, which A covered, now has the
  analytical calculation, on and off.

## ⚠️ Limitations

- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness. The aggregation takes its inputs from the six
  analytical modules, so it carries their readings, decision O3 among them.
- No external implementation checks the SBM multiplier, the bank-specific
  multiplier or the reported scenario on a tie: A and B run without the
  multipliers and their adapters name the scenario, and C gives no total.
- The multipliers are parameters: the workbook does not end them on their
  dates, and it does not check the conditions of Article 495v.
- The suite is synthetic: 54 cases, 9 of them on the aggregation.
