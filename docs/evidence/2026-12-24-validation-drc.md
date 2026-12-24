# 📐 Default risk validation, non-securitizations — December 24, 2026

This is the record of issue #653. I ran the default risk cases of the
synthetic suite (#649) through an independent analytical calculation written
from the CRR text and through the three external implementations of the
[benchmark](../benchmark.md), and compared each with my reference. The VBA
engine is reconciled with the reference on every case of the suite in CI.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `11abaa10b1be449b1803b4aafd1c265a561910f2`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The 10 cases of the suite with default risk rows for non-securitizations: `AGG-EMPTY-CLASSES`, `AGG-TRANSITIONAL`, `DRC-EQUITY-MATURITY`, `DRC-EVERY-WEIGHT`, `DRC-LGD-OVERRIDE`, `DRC-MATURITY`, `DRC-NETTING`, `DRC-SENIORITY`, `DRC-TWO-QUALITIES` and `REJECT-DRC`, 37 rows in all, the three buckets among them |
| Compared | The net long and net short JTD and the risk weight of each obligor; the net JTD, the hedge benefit ratio, the weighted sums and the charge of each bucket; the total `DRC_NONSEC`; at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_drc.py`, standard library only, written from the CRR text without reading the reference, the VBA, the methodology or the parameter tables of the workbook. 67 tests in `tests/test_analytical_drc.py` |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime (`--regime crr`). **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set (`--regime crr`), with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, in the full suite of this pull request. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | The analytical calculation matches the reference on all 10 cases, at every obligor and bucket. Every difference with A, B and C is classified; none of them is a bug on my side |

## ▶️ How it was run

Each implementation runs only in its own environment, outside the repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_drc.py SUITE/CASE ANALYTICAL/CASE.csv
MIT_ENV/bin/python tools/benchmark_python_mit.py SUITE/CASE IMPL_DIR OUT/mit --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py SUITE/CASE OUT/gpl --regime crr [--diagnostic]
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/IMPL/results.csv
```

A comparison script outside the repository kept the default risk rows of the
non-securitizations; a bucket without any obligor, which I report with zero
amounts and the others leave out, was not counted as a difference.

The adapters of B and C compute the gross JTD from the notional, the market
value and the LGD of each row, and the adapter of C its maturity weight too,
with my reading of Article 325w and 325x, before the implementation nets,
weighs and aggregates them. Their agreement is evidence for the netting, the
risk weights, the buckets and the hedge benefit ratio, not for the gross JTD
or the maturity scaling.

## 📋 Status by case

The statuses are those of #658. PASS needs both results within the
tolerance; EXPLAINED is a difference classified below with its article; NOT
COVERED is a treatment the source does not have. The codes in brackets are
the classifications of the next section.

| Case | Analytical | A | B | B, diagnostic | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- | --- |
| `AGG-EMPTY-CLASSES` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `AGG-TRANSITIONAL` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-EQUITY-MATURITY` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-EVERY-WEIGHT` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-LGD-OVERRIDE` | ✅ PASS | ➖ NOT COVERED (S1) | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-MATURITY` | ✅ PASS | ✅ PASS | 🟡 EXPLAINED (O1) | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-NETTING` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-SENIORITY` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `DRC-TWO-QUALITIES` | ✅ PASS | 🟡 EXPLAINED (X1) | 🟡 EXPLAINED (X1) | 🟡 EXPLAINED (X1) | 🟡 EXPLAINED (X1, X2) | 🟡 EXPLAINED (X1, X2) |
| `REJECT-DRC` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |

## 🔍 Classification of the differences

The classes are those of the [benchmark](../benchmark.md).

**Scope**

- **S1**, A: it has no LGD input and applies the LGD of the seniority to the
  two rows of `DRC-LGD-OVERRIDE` that carry their own, 40% and 90%: a net
  long JTD of 1,500,000 for my 800,000, and a bucket charge of 61,250 for my
  39,351.77. The row without an override matches.

**Interpretation**

- **X1**, A, B and C: an obligor whose rows carry two credit qualities, CQS2
  and CQS4 in `DRC-TWO-QUALITIES`, is weighted at 3%, its better quality,
  where I take the highest weight, 15%, with a warning (#142, decision #29
  item 4b): a bucket charge of 78,750 for my 213,750. Article 325y(1)
  weighs the net JTD of the obligor, and Article 325v(1)(f) defines the
  weight by the creditworthiness of the obligor, so there is one weight per
  obligor; the text does not say which of two qualities it is. The
  analytical calculation reads it as I do.
- **X2**, C: it does not net the short of the obligor against its long when
  the two carry different qualities, as if they were two obligors: a net
  long of 1,500,000 and a net short of 375,000 where Article 325x(1) nets
  them to 1,125,000.

**Other side**

- **O1**, B: its default run scales the gross JTD by the year fraction
  without the floor of three months and the cap of one year of Article
  325x(3): 75,000 for my 187,500 at 0.1 years and 3,000,000 for my 750,000
  at 4 years. With `--diagnostic`, which gives it the floored and capped
  maturity, it matches; as in #446 and #488.

## 🧮 The analytical calculation

It reads the case's `drc.csv`, the `settings` rows of `params.csv` and the
rejected rows of `manifest.json`, and types every rule from Articles 325v to
325y, Delegated Regulation (EU) 2022/2257 on the gross JTD and Article
495q(a) of Delegated Regulation (EU) 2026/1221. It was written without
reading `tests/frtb_reference.py`, `src/`, the methodology, the traceability
matrix or the expected results of the suite.

Its readings agree with mine on the suite:

- the gross JTD is the LGD times the notional plus the P&L, the market value
  less the notional, floored at zero for a long and capped at zero for a
  short (Article 325w(1), (2) and (5), Delegated Regulation (EU) 2022/2257,
  Article 1); an LGD typed on the row takes the place of that of the
  seniority;
- a short offsets a long of the same obligor only if its seniority is the
  same or lower (Article 325x(1)), with covered bonds above senior debt;
- every gross JTD is scaled by its maturity, floored at three months and
  capped at one year, before the netting; a row without a maturity counts
  one year (Article 325x(2) and (3));
- a cash equity takes three months or one year, and with
  `EQUITY_ANY_MATURITY` on, the maturity of the derivative it hedges
  (Article 325x(4) and Article 495q(a));
- the risk weights by credit quality of Article 325y, Table 2, with 0% for
  the exposures of Article 325y(2) and 100% for a defaulted obligor;
- the hedge benefit ratio on the unweighted net JTD, the 0% obligors
  included, the bucket charge floored at zero and the total as the sum of
  the bucket charges (Article 325y(3) to (5)).

Regulation (EU) 2024/1623 amends none of these rules; it adds Article
325v(3), the look-through of credit and equity derivatives, Article 325x(5)
and Article 325y(6), none of which the inputs of the suite reach.

## 🗺️ Coverage

- The gross JTD, the LGD, the LGD of a row, the maturity scaling, the blank
  maturity and the equity maturity, which A and B covered with the maturity
  my run assigns or not at all, now have the analytical calculation.
- The netting, the risk weights, the 0% weight, the buckets and the bucket
  charge have the analytical calculation and C.
- The obligor with two credit qualities stays my reading (X1): the
  analytical calculation agrees with it, A, B and C do not.

## ⚠️ Limitations

- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness. On the obligor with two credit qualities, the
  contract it was allowed to read for the meaning of the columns states the
  rule it reached, so its agreement there is not fully independent.
- The look-through of Article 325v(3) and the zero net JTD of Article
  325x(5) are not inputs of the workbook and are not validated.
- The suite is synthetic: 37 rows over 10 cases. It does not test size or
  the handling of the bank's inputs.
