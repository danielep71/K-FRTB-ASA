# 📐 Vega validation — December 24, 2026

This is the record of issue #651. I ran the vega cases of the synthetic suite
(#649) through an independent analytical calculation written from the CRR
text and through the three external implementations of the
[benchmark](../benchmark.md), and compared each with my reference. The VBA
engine is reconciled with the reference on every case of the suite in CI.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `e0666b6def2a8b175da46f34bcdb20b0bb54d8e4`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | The 6 cases of the suite with vega rows: `CCY-OFFSHORE-YUAN`, `CTP-VEGA-CURVATURE`, `REJECT-VEGA`, `SEC-VEGA-CURVATURE`, `VEGA-EVERY-CLASS` and `VEGA-GIRR`, 27 vega rows in all, every risk class among them |
| Compared | The vega charge of each risk class and scenario, and `K_b` and `S_b` of each bucket, at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative) |
| Analytical | `tests/analytical_vega.py`, standard library only, written from the CRR text without reading the reference, the VBA, the methodology or the parameter tables of the workbook; it reuses the bucket definitions and delta correlations of `tests/analytical_delta.py` (#650), checked against the text. 52 tests in `tests/test_analytical_vega.py`, one of them on every cell of the delivered vega risk weight table |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime (`--regime crr`). **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set (`--regime crr`), with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| VBA engine | `tests/test_benchmark_suite.py::test_the_vba_engine_reconciles_on_each_case` in LibreOffice, in the full suite of this pull request. Not run in desktop Excel: the Excel check was not dispatched for this record |
| Result | The analytical calculation matches the reference on all 6 cases, at every level and scenario. Every cell of the vega risk weight table matches Article 325ax(2), Table 1. Every difference with A, B and C is classified; none of them is a bug on my side |

## ▶️ How it was run

Each implementation runs only in its own environment, outside the repository:

```
python tools/export_benchmark_case.py --suite SUITE
python tests/analytical_vega.py SUITE/CASE ANALYTICAL/CASE.csv
MIT_ENV/bin/python tools/benchmark_python_mit.py SUITE/CASE IMPL_DIR OUT/mit --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py SUITE/CASE OUT/gpl --regime crr [--diagnostic]
AGPL_ENV/bin/python -s -E tools/benchmark_python_agpl.py SUITE/CASE FRTB OUT/agpl [--diagnostic]
python tools/compare_benchmark.py SUITE/CASE OUT/IMPL/results.csv
```

A comparison script outside the repository kept the vega rows of the risk
classes each case holds. The adapter of A cannot carry CSR rows: its CSR
buckets are those of Basel MAR (#647), so it leaves them out with a reason.

## 📋 Status by case

The statuses are those of #658. PASS needs both results within the
tolerance; EXPLAINED is a difference classified below with its article; NOT
COVERED is a treatment the source does not have. The codes in brackets are
the classifications of the next section.

| Case | Analytical | A | B | B, diagnostic | C | C, diagnostic |
| --- | --- | --- | --- | --- | --- | --- |
| `CCY-OFFSHORE-YUAN` | ✅ PASS | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) | ➖ NOT COVERED (S2) |
| `CTP-VEGA-CURVATURE` | ✅ PASS | ➖ NOT COVERED (S1) | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |
| `REJECT-VEGA` | ✅ PASS | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) |
| `SEC-VEGA-CURVATURE` | ✅ PASS | ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P2) | 🟡 EXPLAINED (P2) | ✅ PASS | ✅ PASS |
| `VEGA-EVERY-CLASS` | ✅ PASS (O1) | 🟡 EXPLAINED (P1), ➖ NOT COVERED (S1) | 🟡 EXPLAINED (P1, O2) | 🟡 EXPLAINED (P1, O2) | 🟡 EXPLAINED (P1) | 🟡 EXPLAINED (P1) |
| `VEGA-GIRR` | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS | ✅ PASS |

`CCY-OFFSHORE-YUAN` holds one FX vega row in the offshore yuan: the charge
matches in every source, but A, B and C report the bucket as `CNH`, where I
map it to the yuan; with a single row the netting the map exists for is not
exercised.

## 🔍 Classification of the differences

The classes are those of the [benchmark](../benchmark.md). Parameter
differences are those of [#647](2026-12-23-benchmark-parameters.md).

**Parameters**

- **P1**, A, B and C: the vega risk weight of equity large cap and indices
  (buckets 1 to 8, 12 and 13) at 55% × √(20/10) = 77.7817%, for my 77.78%.
  Regulation (EU) 2024/1623 replaces Article 325ax(1) and (2) with Table 1,
  which gives 77.78%, and deletes paragraph 3, the liquidity-horizon formula
  the three implementations still apply. The difference is 2.2 × 10⁻⁵
  relative, above the tolerance on these amounts. The analytical calculation
  agrees with me.
- **P2**, B: a correlation of 100% between two tranches of the same bucket
  of the securitizations not in the ACTP, where Article 325ay(2) takes the
  delta correlation of Article 325an, 40%, times the option-maturity
  correlation; as P9 of the [delta validation](2026-12-23-validation-delta.md).

**Scope**

- **S1**, A: the CSR rows of all three CSR classes are left out: its buckets
  are those of Basel MAR.
- **S2**, A, B and C: the offshore yuan is a currency of its own; with
  `OFFSHORE_CCY_MAP` on I read it as the yuan (#669).

**Other side**

- **O1**, analytical: CSR bucket 10 labelled `10B` as typed in the row,
  where I report it as `10`. Both read the sub-buckets 10A and 10B as one
  vega bucket, since they split only the delta risk weight (Article
  325ax(1)); the values are equal.
- **O2**, B: CSR bucket 18, the other-sector bucket, aggregated as the sum
  of the absolute weighted sensitivities, reports that sum as `S_b` too,
  where I report the signed sum; the charge is equal, as O2 of the delta
  validation.

## 🧮 The analytical calculation

It reads the case's `vega.csv`, the `settings` rows of `params.csv` and the
rejected vega rows of `manifest.json`, and types every weight and correlation
from the regulations: Regulation (EU) 2019/876, Delegated Regulation (EU)
2021/424 and Regulation (EU) 2024/1623. It was written without reading
`tests/frtb_reference.py`, `src/`, the methodology, the traceability matrix
or the expected results of the suite.

Its vega risk weight table is that of Article 325ax(2), Table 1: 100% for
GIRR, the three CSR classes, commodity and FX; 77.78% for equity large cap
and indices; 100% for equity small cap and the other sector. A test reads
the `VEGA_RW` table of the delivered template and finds every one of its 10
rows, and every bucket the `*` rows stand for, equal to the table typed from
the text.

Its other readings agree with mine on the suite:

- the correlation within a bucket is the option-maturity correlation, with
  α of 1%, times the delta correlation of the underlying risk factors,
  capped at 100% (Article 325ay(2)); for GIRR, times the correlation of the
  residual maturities of the underlyings at the expiry of the options
  (Article 325ay(1));
- the GIRR inflation and cross-currency basis vega take the delta
  correlation of Article 325af times the option-maturity correlation, my
  decision O2 for two sub-types the CRR defines for delta only;
- the γ between buckets are the delta ones (Article 325ay(3));
- the other-sector buckets are the sum of the absolute weighted
  sensitivities, and bucket 25 of the securitizations not in the ACTP is
  added outside the square root (Article 325ao(2));
- the scenarios apply to the whole correlation, the alternative `S_b` only
  when the sum under the square root is negative;
- neither the √2 division of GIRR (Article 325ae(3)) nor that of FX (Article
  325av(4)) applies to vega.

The underlying maturity of a GIRR vega row is read as the residual maturity
of the underlying at the expiry of the option, the reading of the
methodology. The other reading, the maturity of the underlying from today,
gives 184,421.03 / 191,507.01 / 198,339.99 for my 134,200.40 / 138,338.33 /
142,356.04 on `VEGA-GIRR` in the low, medium and high scenarios; A, B and C
match mine.

## 🗺️ Coverage

- The vega risk weights, which #488 checked to the last digit only with my
  reference, are now checked cell by cell against the text by the
  analytical calculation.
- The other-sector vega buckets, the GIRR inflation and cross-currency basis
  vega and the vega of both securitization classes now have independent
  sources: the analytical calculation and C on all of them, A and B where
  their scope reaches.
- The coverage matrix gives the analytical calculation and C their vega
  cells from this record, and updates those of A and B that the run adds to.

## ⚠️ Limitations

- The analytical calculation and the reference were written from the same
  regulations; agreement is evidence that two readings agree, not a proof of
  regulatory correctness.
- The suite is synthetic: 27 vega rows over 6 cases. It does not test size
  or the handling of the bank's inputs.
- The caption of the underlying maturity in `In_Vega` does not say that it
  is the residual maturity; the methodology does. #689 changes the caption
  and the contract.
