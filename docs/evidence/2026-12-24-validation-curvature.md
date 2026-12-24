# 📐 Curvature validation — December 24, 2026

This is the record of issue #652. I ran the curvature cases of the synthetic
suite (#649) through an independent analytical calculation written from the
CRR text and through the three external implementations of the
[benchmark](../benchmark.md), and compared each with my reference. The VBA
engine is reconciled with the reference on every case of the suite in CI.

Only the aggregation of precomputed curvature risk positions is validated:
the up and down CVR are inputs of the workbook, and neither the repricing of
instruments nor the computation of the CVR is part of this record.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `db2cf22fecd249c2a4d332507a803e084a772cc6`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The 6 cases of the suite with curvature rows: `CTP-VEGA-CURVATURE`, `CURV-ACROSS-BUCKETS`, `CURV-FX-DIVISOR`, `CURV-WITHIN-BUCKET`, `REJECT-CURVATURE` and `SEC-VEGA-CURVATURE`, 23 curvature rows in all, every risk class among them |
| Compared | The curvature charge of each risk class and scenario, and `K_b` and `S_b` of each bucket, at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_curvature.py`, standard library only, written from the CRR text without reading the reference, the VBA, the methodology or the parameter tables of the workbook; it reuses the buckets and delta correlations of `tests/analytical_delta.py` (#650), checked against the text. 70 tests in `tests/test_analytical_curvature.py` |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime (`--regime crr`). **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set (`--regime crr`), with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, in the full suite of this pull request. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | The analytical calculation matches the reference on all 6 cases, at every level and scenario. Every difference with A, B and C is classified; none of them is a bug on my side |

## ▶️ How it was run

Each implementation runs only in its own environment, outside the repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_curvature.py SUITE/CASE ANALYTICAL/CASE.csv
MIT_ENV/bin/python tools/benchmark_python_mit.py SUITE/CASE IMPL_DIR OUT/mit --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py SUITE/CASE OUT/gpl --regime crr [--diagnostic]
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/IMPL/results.csv
```

A comparison script outside the repository kept the curvature rows of the
risk classes each case holds. Two variants of a case were run outside the
repository and are recorded as such:

- `CURV-FX-DIVISOR` for C with the CVR of the two rows that do not reference
  the reporting currency divided by 1.5 beforehand, since C has no divisor;
- `CURV-ACROSS-BUCKETS` for A without its equity bucket 11 row, on which A
  stops; only the risk classes the row does not reach were compared.

## 📋 Status by case

The statuses are those of #658. PASS needs both results within the
tolerance; EXPLAINED is a difference classified below with its article; NOT
COVERED is a treatment the source does not have. The codes in brackets are
the classifications of the next section.

| Case | Analytical | A | B | B, diagnostic | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- | --- |
| `CTP-VEGA-CURVATURE` | ✅ PASS | ➖ NOT COVERED (S1) | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CURV-ACROSS-BUCKETS` | ✅ PASS | ➖ NOT COVERED (S1, S2); GIRR and commodity PASS without the equity bucket 11 row | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CURV-FX-DIVISOR` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ➖ NOT COVERED (S3); PASS on the CVR divided beforehand | ➖ NOT COVERED (S3); PASS on the CVR divided beforehand |
| `CURV-WITHIN-BUCKET` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `REJECT-CURVATURE` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `SEC-VEGA-CURVATURE` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (X1) | 🟡 EXPLAINED (X1) | ✅ PASS | ✅ PASS |

## 🔍 Classification of the differences

The classes are those of the [benchmark](../benchmark.md).

**Scope**

- **S1**, A: the CSR rows of all three CSR classes are left out: its buckets
  are those of Basel MAR (#647).
- **S2**, A: it has no curvature treatment for equity bucket 11, the other
  sector, and stops on the case that holds one. Article 325g(5) of the
  delegated text takes the sum of the positive CVR for that bucket, as the
  analytical calculation and I do. Without the row, its GIRR and commodity
  charges match.
- **S3**, C: it has no FX curvature divisor (Article 325q(5)); with the CVR
  divided by 1.5 beforehand, its FX charge matches at every level and
  scenario.

**Interpretation**

- **X1**, B: bucket 25 of the securitizations not in the ACTP inside the
  square root across buckets: 4,000 for my 5,000 in every scenario on
  `SEC-VEGA-CURVATURE`, where I add its `K_b` outside it, decision S2 of
  [CRR3 differences](../crr3-differences.md) on Article 325ao(2); as X4 of
  the [delta validation](2026-12-23-validation-delta.md). Its `K_b` and
  `S_b` match.

## 🧮 The analytical calculation

It reads the case's `curvature.csv`, the `settings` rows of `params.csv` and
the rejected curvature rows of `manifest.json`, and types every rule from
Article 325g as replaced by Delegated Regulation (EU) 2021/424, Articles
325l(8) and (9), 325m(3) and (4), 325o(4), 325p(4), 325q(3), (5) and (6) and
325ay(5). Regulation (EU) 2024/1623 amends none of them; it reaches
curvature through the delta correlations it changes, which the calculation
squares. It was written without reading `tests/frtb_reference.py`, `src/`,
the methodology, the traceability matrix or the expected results of the
suite.

Its readings agree with mine on the suite:

- `K_b` is the larger of `K_b+` and `K_b-`, each with the squared terms
  floored at zero and ψ dropping the cross term of two negative CVR; on a
  tie, the upward side when its sum of CVR is the larger, otherwise the
  downward one, and `S_b` follows the side chosen (Article 325g(4));
- the correlations are the squares of the delta ones, within a bucket and
  across buckets, and the scenarios apply to the squared correlations
  (Article 325ay(5));
- a curvature risk factor is a whole curve: bonds and CDS of one issuer net,
  delivery locations of one commodity net, and GIRR and FX have one risk
  factor per bucket;
- the four other-sector buckets (CSR bucket 18, ACTP bucket 18, bucket 25
  and equity bucket 11) take the larger of the sums of the positive CVR
  (Article 325g(5)); commodity bucket 11 is not among them;
- the charge across buckets is floored at zero; curvature has no alternative
  `S_b` (Article 325g(6));
- the divisor of Article 325q(5) divides by 1.5 the CVR of every FX row that
  does not reference the reporting currency, row by row before netting.

On two points it follows my setting rather than an independent reading,
because the text leaves them open: bucket 25 outside the square root
(`OTHER_ADDED`, decision S2), where Article 325g(6) puts every bucket under
one square root and Article 325ao(2) adds bucket 25 outside, and
`FX_CURVATURE_DIVISOR_ALL`, read as dividing every FX row, which no case of
the suite sets.

## 🗺️ Coverage

- The curvature risk factors, `K_b`, the correlations, the scenarios, the
  aggregation across buckets and the other-sector buckets, which only A and
  B covered, now have the analytical calculation and C too.
- The FX curvature divisor, which A ran off and B only under MAR, is now
  covered on the CRR side by the analytical calculation, A and B, and by C
  on the CVR divided beforehand.
- The curvature of both securitization classes has the analytical
  calculation and C; B differs on bucket 25 by X1.

## ⚠️ Limitations

- Only the aggregation of precomputed CVR inputs is validated. The CVR are
  computed outside the workbook; no source here checks the repricing of
  instruments or the curvature risk weights of Article 325ax(6).
- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness. On bucket 25 and `FX_CURVATURE_DIVISOR_ALL` it
  follows my setting.
- The suite is synthetic: 23 curvature rows over 6 cases. It does not test
  size or the handling of the bank's inputs.
