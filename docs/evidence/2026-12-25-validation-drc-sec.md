# 📐 Default risk validation, securitizations — December 25, 2026

This is the record of issue #654. I ran the securitization default risk
cases of the synthetic suite (#649), not in the ACTP and in it, through an
independent analytical calculation written from the CRR text and through
the external implementations of the [benchmark](../benchmark.md) that have
this charge, and compared each with my reference. The VBA engine is
reconciled with the reference on every case of the suite in CI.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `ca39951ac3914df9cbd3af884f495db0e14a1130`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The 5 cases of the suite with securitization rows: `AGG-TRANSITIONAL`, `DRCSEC-ACTP`, `DRCSEC-GROUPS`, `DRCSEC-NOT-ACTP` and `REJECT-DRC-SEC`, 14 rows in all, 5 buckets not in the ACTP and 3 indices of the ACTP |
| Compared | The totals `DRC_SEC_NCTP` and `DRC_SEC_CTP` with every implementation. With the analytical calculation also the net long and net short JTD, the risk weight and the weighted amount of each tranche, and the net JTD, the hedge benefit ratio, the weighted sums and the charge of each bucket, taken from the reference's own detail; at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_drc_sec.py`, standard library only, written from the CRR text without reading the reference, the VBA, the methodology or the parameter tables of the workbook; it takes the credit quality weights of Article 325y from `tests/analytical_drc.py` (#653). 55 tests in `tests/test_analytical_drc_sec.py` |
| Implementations | **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic`. **A** (Python, MIT license) and **B** (Rust with Python bindings, GNU GPL v3) have no securitization default risk charge the adapters can map (#488) |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, in the full suite of this pull request. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | The analytical calculation matches the reference on all 5 cases, at every tranche and bucket. The one difference with C is classified; it is not a bug on my side |

## ▶️ How it was run

The implementation runs only in its own environment, outside the
repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_drc_sec.py SUITE/CASE ANALYTICAL/CASE.csv
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/agpl/results.csv
```

The suite reports only the two totals of the securitizations; a script
outside the repository wrote the tranches and buckets of
`tests/frtb_reference.py` for each case to compare them with the analytical
calculation.

The adapter of C gives it the market value of each position as its JTD and
8% of the tranche weight as its risk weight; C dates the maturity, nets,
weighs the indices by their credit quality and aggregates. Its agreement is
evidence for the netting, the maturity scaling, the buckets, the hedge
benefit ratio and the aggregation of the ACTP, not for the JTD or the 8%
factor.

## 📋 Status by case

The statuses are those of #658. PASS needs both results within the
tolerance; EXPLAINED is a difference classified below with its article;
NOT COVERED is a treatment the source does not have.

| Case | Analytical | A | B | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- |
| `AGG-TRANSITIONAL` | ✅ PASS | ➖ NOT COVERED | ➖ NOT COVERED | ✅ PASS | ✅ PASS |
| `DRCSEC-ACTP` | ✅ PASS | ➖ NOT COVERED | ➖ NOT COVERED | ✅ PASS | ✅ PASS |
| `DRCSEC-GROUPS` | ✅ PASS | ➖ NOT COVERED | ➖ NOT COVERED | 🟡 EXPLAINED (X1) | 🟡 EXPLAINED (X1) |
| `DRCSEC-NOT-ACTP` | ✅ PASS | ➖ NOT COVERED | ➖ NOT COVERED | ✅ PASS | ✅ PASS |
| `REJECT-DRC-SEC` | ✅ PASS | ➖ NOT COVERED | ➖ NOT COVERED | ✅ PASS | ✅ PASS |

## 🔍 Classification of the differences

The classes are those of the [benchmark](../benchmark.md).

**Interpretation**

- **X1**, C: a tranche entered with two risk weights, 20% and 40% in
  `DRCSEC-GROUPS`, is weighted row by row, where I take the highest weight
  with a warning (interpretation 9): `DRC_SEC_NCTP` of 32,000 for my 48,000.
  Article 325aa(1) weighs the net JTD of the tranche with the risk weight of
  the securitization exposure, one weight per tranche; the text does not
  say which of two it is. The analytical calculation reads it as I do.

## 🧮 The analytical calculation

It reads the case's `drc_sec.csv` and the rejected rows of `manifest.json`,
and types every rule from Articles 325z to 325ad. It was written without
reading `tests/frtb_reference.py`, `src/`, the methodology, the traceability
matrix or the expected results of the suite.

Its readings agree with mine on the suite:

- the JTD of a position is its market value, scaled by its maturity,
  floored at three months and capped at one year, before the netting
  (Articles 325z(1) and (5), 325ac(2) and (4)(a), with Article 325x);
- positions net within the same portfolio, pool, tranche and product
  (Articles 325z(2) and 325ac(4));
- the risk weight of a tranche is 8% of its weight in the non-trading book,
  given as input (Article 325aa(1)); in the ACTP, as Regulation (EU)
  2024/1623 replaced Article 325ad(1), a tranched product takes that weight
  and a non-tranched one the weight of its credit quality;
- the cap at fair value of Article 325aa(3) applies to a tranche whose
  positions are all cash, not in the ACTP;
- not in the ACTP, the 45 buckets of Article 325aa(4), the hedge benefit
  ratio per bucket, the bucket charge floored at zero and the total as their
  sum (Article 325aa(6) and (7));
- in the ACTP, one bucket per index, the hedge benefit ratio over the whole
  ACTP, the bucket charges not floored since Regulation (EU) 2024/1623
  replaced Article 325ad(3), and the total floored at zero with half of a
  negative bucket (Article 325ad(2) to (4)).

The 45 bucket codes it typed from Article 325aa(4) are those of
`DRC_SEC_BUCKETS`.

## 🗺️ Coverage

- The JTD, the risk weight, the grouping of a tranche and the total, which
  only my reading covered, now have the analytical calculation.
- The buckets and the charges not in the ACTP and in it have the analytical
  calculation and C.
- The cap of Article 325aa(3) has only the hand-worked tests of the
  analytical calculation: no case of the suite reaches it, since it binds
  only above a tranche weight of 1250%.
- A tranche with two risk weights stays my reading (X1): the analytical
  calculation agrees with it, C does not.

## ⚠️ Limitations

- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness. On a tranche with two risk weights, the contract
  it was allowed to read for the meaning of the columns states the rule it
  reached, so its agreement there is not fully independent.
- The tranche risk weight of the non-trading book is an input: neither the
  SEC-SA, the SEC-IRBA nor the SEC-ERBA is validated.
- The replication and decomposition of Articles 325z(3) and (4) and 325ac,
  and the index treatment of Article 495t of Delegated Regulation (EU)
  2026/1221, are not inputs of the workbook and are not validated.
- The suite is synthetic: 14 rows over 5 cases.
