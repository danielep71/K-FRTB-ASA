# 📐 Delta validation — December 23, 2026

This is the record of issue #650. I ran the delta cases of the synthetic suite
(#649) through an independent analytical calculation written from the CRR
text and through the three external implementations of the
[benchmark](../benchmark.md), and compared each with my reference. The VBA
engine is reconciled with the reference on every case of the suite in CI.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `922addf32706e78b951d8b1a1f0de02817509927`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The 30 cases of the suite with delta rows: families `AGG`, `CCY`, `COM`, `CSR`, `CTP`, `EQ`, `FX`, `GIRR`, `REJECT-DELTA` and `SEC`. The other 24 cases hold vega, curvature, DRC or RRAO rows only (#651 to #656) |
| Compared | The delta charge of each risk class and scenario, and `K_b` and `S_b` of each bucket, at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_delta.py`, standard library only, written from the CRR text without reading the reference, the VBA, the methodology or the parameter tables of the workbook; 25 hand-worked tests in `tests/test_analytical_delta.py` |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime (`--regime crr`). **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set (`--regime crr`), with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, green in the CI of #684 on the same suite. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | The analytical calculation matches the reference on 28 cases. On one case the difference is my documented reading of γ between buckets 1 and 19 (decision O3). On `GIRR-ERM2` it found a defect of mine: the GIRR weights of the Danish krone are not divided by √2 (Article 325bd(5a)), **#685** (P1). Every difference with A, B and C is classified; none of them is a bug on my side |

## ▶️ How it was run

Each implementation runs only in its own environment, outside the repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_delta.py SUITE/CASE ANALYTICAL/CASE.csv
MIT_ENV/bin/python tools/benchmark_python_mit.py SUITE/CASE IMPL_DIR OUT/mit --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py SUITE/CASE OUT/gpl --regime crr [--diagnostic]
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/IMPL/results.csv
```

A comparison script outside the repository kept the delta rows of both
files. The adapter of B stopped on a case with no DRC or RRAO row: the engine then
gives no value for any total, the SBM charges included. It now leaves such a
total out of its results (this pull request), so the comparison lists it as
mine only; the delta rows are not affected. The adapter of A cannot carry CSR rows: its CSR buckets are those
of Basel MAR (#647), so it leaves them out with a reason.

## 📋 Status by case

The statuses are those of #658. PASS needs both results within the
tolerance; EXPLAINED is a difference classified below with its article; NOT
COVERED is a treatment the source does not have; FAIL is a difference of mine
not yet fixed. The codes in brackets are the classifications of the next
section.

| Case | Analytical | A | B | B, diagnostic | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- | --- |
| `AGG-ALTERNATIVE-SB` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (O1) | 🟡 EXPLAINED (O1) | 🟡 EXPLAINED (O1) | 🟡 EXPLAINED (O1) |
| `AGG-HIGH-SCENARIO` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `AGG-LOW-SCENARIO` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `AGG-NETTING-TO-ZERO` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `AGG-SINGLE-FACTOR` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `AGG-TRANSITIONAL` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CCY-METAL-COMMODITY` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CCY-METAL-REJECTED` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CCY-OFFSHORE-YUAN` | ✅ PASS | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) |
| `COM-ETS-TENORS` | ✅ PASS | ✅ PASS | ➖ NOT COVERED (S3) | ➖ NOT COVERED (S3) | ➖ NOT COVERED (S4) | ➖ NOT COVERED (S4) |
| `COM-EVERY-BUCKET` | ✅ PASS | ➖ NOT COVERED (S5) | ➖ NOT COVERED (S5) | ➖ NOT COVERED (S5) | ➖ NOT COVERED (S5) | ➖ NOT COVERED (S5) |
| `COM-SPOT` | ✅ PASS | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) |
| `COM-WITHIN-BUCKET` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CSR-BUCKET-10` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P2) | 🟡 EXPLAINED (P2) | ✅ PASS | ✅ PASS |
| `CSR-EVERY-BUCKET` | 🟡 EXPLAINED (I1) | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P2 P3) | 🟡 EXPLAINED (P2) | 🟡 EXPLAINED (I1) | ✅ PASS |
| `CSR-OTHER-AND-INDEX` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P4 X1) | 🟡 EXPLAINED (P4 X1) | ✅ PASS | ✅ PASS |
| `CSR-WITHIN-BUCKET` | ✅ PASS | ➖ NOT COVERED (S1) | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `CTP-EVERY-BUCKET` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P3 P5 X1) | 🟡 EXPLAINED (X1) | ✅ PASS | ✅ PASS |
| `CTP-WITHIN-BUCKET` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P5) | ✅ PASS | ✅ PASS | ✅ PASS |
| `EQ-EVERY-BUCKET` | ✅ PASS | ✅ PASS | 🟡 EXPLAINED (O2) | 🟡 EXPLAINED (O2) | ✅ PASS | ✅ PASS |
| `EQ-WITHIN-BUCKET` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `FX-CURRENCIES` | ✅ PASS | 🟡 EXPLAINED (P6) | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `GIRR-ACROSS-CURRENCIES` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `GIRR-CURVES-INFLATION-BASIS` | ✅ PASS | ✅ PASS | 🟡 EXPLAINED (X2) | 🟡 EXPLAINED (X2) | ✅ PASS | ✅ PASS |
| `GIRR-ERM2` | ❌ FAIL (B1) | 🟡 EXPLAINED (P6) | 🟡 EXPLAINED (X3) | 🟡 EXPLAINED (X3) | ✅ PASS | ✅ PASS |
| `GIRR-INFLATION-AND-BASES` | ✅ PASS | 🟡 EXPLAINED (P7) | 🟡 EXPLAINED (X2) | 🟡 EXPLAINED (X2) | ✅ PASS | ✅ PASS |
| `GIRR-ONE-CURVE` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `REJECT-DELTA` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `SEC-EVERY-BUCKET` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P8 X4) | 🟡 EXPLAINED (P8 X4) | ✅ PASS | ✅ PASS |
| `SEC-WITHIN-BUCKET` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P9) | 🟡 EXPLAINED (P9) | ✅ PASS | ✅ PASS |

Summary: the analytical calculation gives 28 PASS, 1 EXPLAINED and 1 FAIL;
A 15 PASS, 4 EXPLAINED and 11 NOT COVERED (8 of them its CSR); B 14 PASS
(15 with `--diagnostic`), the rest EXPLAINED or NOT COVERED; C 24 PASS
(25 with `--diagnostic`), 3 NOT COVERED and the rest EXPLAINED.

## 🔍 Classification of the differences

The classes are those of the [benchmark](../benchmark.md). Parameter
differences are those of [#647](2026-12-23-benchmark-parameters.md).

**Bug on my side**

- **B1**, `GIRR-ERM2`, analytical: Article 325ae(3) divides by √2 the weights
  of "the currencies included in the most liquid currency sub-category as
  referred to in Article 325bd(7), point (b)". Regulation (EU) 2024/1623
  inserts Article 325bd(5a): "Currencies of Member States participating in
  ERM II shall be included in the most liquid currencies and domestic
  currency sub-category". `GIRR_SPECIFIED_CCY` holds the seven currencies of
  Delegated Regulation (EU) 2022/2058, Annex I, without the Danish krone.
  With the krone in the list the reference gives the analytical values,
  13,291.35 / 9,462.56 / 1,555.63 for 16,261.03 / 11,883.39 / 4,243.65 in the
  low, medium and high scenarios. The rule is a parameter (one row of
  `GIRR_SPECIFIED_CCY`); #685 fixes it with a regression test. A, B and C do
  not divide the krone weights either. The EBA portfolios of #657 with a
  krone GIRR sensitivity do not settle it: two move to the median with the
  krone in the list, one moves away from it.

**Interpretation**

- **I1**, `CSR-EVERY-BUCKET`, analytical and C: γ between bucket 1 and bucket
  19, 45% for my 22.5%. Article 325aj(c), as replaced by Regulation (EU)
  2024/1623, gives 1 "where bucket b or c is bucket 19 and the other bucket
  has credit quality step 1 to 3"; bucket 1 has no credit quality step, and
  only point (a) says it counts with steps 1 to 3 "for the purposes of that
  calculation". My decision O3 reads point (c) strictly; the analytical
  calculation extends point (a). C with `--diagnostic` passes my value and
  matches.

**Parameters**

- **P1**, `COM-SPOT`, A, B and C: a 0-year vertex for a spot sensitivity;
  Article 325p(2) has no such vertex, and with `COM_SPOT_TENOR = CRR` I map
  it to 0.25 years (decision O6). The analytical calculation agrees with me.
- **P2**, B: CSR bucket 10 as one bucket at 2.5%, for my 10A at 1.5% and 10B
  at 2.5%, and bucket 9 at 10% for my 1.0% (Article 325ah, Table 4).
- **P3**, B: its CSR γ and ACTP γ (Articles 325aj and 325al(2)); passed by
  `--diagnostic`.
- **P4**, B: the index name correlation of 35% for buckets 19 and 20, for my
  80% (Article 325ai(1)).
- **P5**, B: the ACTP basis correlation of 99.9%, for my 99% (Article
  325al(1)); passed by `--diagnostic`.
- **P6**, A: no ERM II treatment: γ 50% with the euro and an FX weight of 15%
  for the krone, for my 80% and 2.25% (Articles 325ag(2) and 325av(3)).
- **P7**, A: one inflation risk factor per curve, for my one per currency
  (Article 325l(5)).
- **P8**, B: bucket 9 of the securitizations not in the ACTP at 1.25%, for my
  1.125% (Article 325am(1), Table 7).
- **P9**, B: the tranche and basis correlations of the securitizations not in
  the ACTP (Article 325an).

**Scope**

- **S1**, A: the CSR rows of all three CSR classes are left out: its buckets
  are those of Basel MAR.
- **S2**, A, B and C: the offshore yuan is a currency of its own; with
  `OFFSHORE_CCY_MAP` on I read it as the yuan, so the GIRR curves stay two
  risk factors of one bucket and the FX positions net (#669).
- **S3**, B: no bucket 3a; it returns a commodity charge of 0 for the EU ETS
  rows without a message.
- **S4**, C: no EU ETS tenor divisor of 99.1% (Delegated Regulation (EU)
  2026/1221, Article 495r).
- **S5**, A, B and C: buckets 3, 3a and 3b are one bucket, not three
  buckets with γ of 20% (Article 325as, Table 9, as amended).

**Other side**

- **X1**, B: the other-sector buckets (CSR bucket 18 and the other-sector
  bucket of the ACTP) are aggregated with a name correlation, not as the sum
  of the absolute weighted sensitivities of Article 325ai(2), as in #488.
- **X2**, B: the √2 division only of the tenor weights; Article 325ae(3),
  point (b), divides the inflation and cross-currency basis weights too
  (#488).
- **X3**, B: the ERM II γ of 80% unchanged in the high and low scenarios,
  where Article 325h gives 100% and 60%; the medium scenario matches.
- **X4**, B: bucket 25 of the securitizations not in the ACTP inside the
  square root, where Article 325ao(2) adds it outside (#488).
- **O1**, B and C: in a bucket where Article 325f(8) replaces `S_b`, they
  report the sum before the replacement; the charge is equal.
- **O2**, B: equity bucket 11, aggregated as the sum of the absolute
  weighted sensitivities, reports that sum as `S_b` too, where I report the
  signed sum; the charge is equal.

## 🧮 The analytical calculation

It reads the case's `delta.csv`, the `settings` rows of `params.csv` and
the rejected rows of `manifest.json`, and types every weight, correlation and
list from the regulations themselves: Regulation (EU) 2019/876, Delegated
Regulation (EU) 2021/424, Regulation (EU) 2024/1623, Delegated Regulation (EU)
2022/2058, Annexes I and II, and Delegated Regulation (EU) 2026/1221. It was
written without reading `tests/frtb_reference.py`, `src/`, the methodology,
the traceability matrix or the expected results of the suite.

Only once the code was finished were its typed values compared with the
parameter tables the workbook delivers. Every risk weight, intra-bucket
correlation, γ matrix, the 210 pairs of Annex II and the ERM II entries
are equal, with two exceptions: γ between buckets 1 and 19 (I1) and the
krone in the list of the √2 division (B1).

Its other readings agree with mine on the suite: the alternative `S_b` only
when the sum under the square root is negative, the scenarios on the
correlations between factors and between buckets, bond and CDS as two risk
factors with the basis correlation, buckets 3a and 3b with the correlation
of 40% of bucket 3, and the 0.25-year vertex for a commodity spot
sensitivity.

## 🗺️ Coverage

- The CSR correlations as published, bucket 25 of the securitizations not in
  the ACTP, the other-sector bucket of the ACTP and the separate commodity
  buckets 3a and 3b, which #488 checked only with my reference, are now
  covered by the analytical calculation; C covers the CSR correlations, the
  ACTP and bucket 25, not 3a and 3b.
- The coverage matrix gives the analytical calculation and C their delta
  cells from this record.

## ⚠️ Limitations

- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness.
- The suite is synthetic: one or a few rows per provision. It does not test
  size or the handling of the bank's inputs.
- The krone defect stays in the delivered workbook until #685 is merged.
