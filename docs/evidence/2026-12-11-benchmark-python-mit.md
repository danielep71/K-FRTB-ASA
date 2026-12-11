# 🧭 Benchmark against an independent Python implementation — December 11, 2026

This is the record of issue #445: the first run of the
[benchmark](../benchmark.md) against an FRTB SA implementation written by
other people. The method, the levels, the tolerance and the classes are those
of `docs/benchmark.md`. Agreement shows that two readings match; it certifies
neither side.

| | |
| --- | --- |
| Implementation | Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47` (one commit, no release) |
| Its environment | Python 3.13.18, numpy 2.5.5, pandas 3.1.2, in its own virtual environment; not a dependency of this repository, and none of its code is copied here |
| Its own tests | `pytest tests/test_sbm.py tests/test_drc_rrao.py` at that commit: 39 passed |
| Case | `tools/export_benchmark_case.py` on `bf3c89e675b659e84897b1a9b1b2cc3c5c0b91f8` (`release/v0.4.0`): the sample, and the `invalid-rows` variant |
| Adapter | [`tools/benchmark_python_mit.py`](../../tools/benchmark_python_mit.py) |
| Comparer | [`tools/compare_benchmark.py`](../../tools/compare_benchmark.py) |
| Result | 13 differences on the sample and 17 on the variant, from two causes: one bug on my side (#458) and one interpretation. After the fix of #458: none on the sample, and only the interpretation on the variant |

## 🔭 Scope

The implementation covers the sensitivities-based method for the seven risk
classes (delta, vega and curvature, three correlation scenarios), DRC for
non-securitizations, securitizations and the correlation trading portfolio,
and RRAO. It follows the Basel MAR21-MAR23 text in force from 1 January 2023,
with a switch for the EU CRR3 parameters. I ran it with its BCBS parameter set.

The overlap is my whole scope: GIRR, CSR non-securitization, equity, commodity
and FX (delta, vega and curvature), DRC non-securitization and RRAO. The case
has no securitization or correlation-trading rows.

The adapter carries the discretions of the case's `params.csv` into the
implementation's regime:

| Case setting | Implementation | Value in both runs |
| --- | --- | --- |
| `reporting_ccy` | `reporting_ccy` | `EUR` |
| `girr_specified_on` (MAR21.44) | `girr_sqrt2` | off |
| `fx_specified_on` (MAR21.88) | `fx_sqrt2` | off |
| `fx_curv_divisor_on` (MAR21.98) | `fx_curvature_scalar` | off |
| `fx_curv_divisor_all_on` | none: it divides only options that do not reference the reporting currency | off, so nothing is lost |

The case has no LGD override on any DRC row; the adapter would list such a row
as not carried, since the implementation has no LGD input. The implementation's
input validation returned no message in either run. Both sides produced the
same set of rows at every level: no row was only on one side.

## ⚙️ Commands

```text
# the case
python3 tools/export_benchmark_case.py CASE/sample
python3 tools/export_benchmark_case.py CASE/variant --variant invalid-rows

# the implementation, in its own environment, at the pinned commit
git -C IMPL checkout 4abda9a2563d786096b9a0ae1ac336667fa69e47
IMPL_VENV/bin/python tools/benchmark_python_mit.py CASE/sample IMPL OUT/sample
IMPL_VENV/bin/python tools/benchmark_python_mit.py CASE/variant IMPL OUT/variant

# the comparison
python3 tools/compare_benchmark.py CASE/sample OUT/sample/results.csv --out diff-sample.csv
python3 tools/compare_benchmark.py CASE/variant OUT/variant/results.csv --out diff-variant.csv
```

`OUT/*/run.json` holds the implementation's commit, the regime, the package
versions, the validation messages, the binding scenario and the case's commit
and variant.

## 📊 Comparison

| Level | Sample: compared | Matched | Different | Variant: compared | Matched | Different |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| `risk_class` | 45 | 39 | 6 | 45 | 39 | 6 |
| `bucket` | 315 | 313 | 2 | 324 | 322 | 2 |
| `drc_obligor` | 24 | 24 | 0 | 21 | 20 | 1 |
| `drc_bucket` | 18 | 18 | 0 | 18 | 16 | 2 |
| `summary` | 8 | 3 | 5 | 8 | 2 | 6 |

Every GIRR, commodity and FX value matches, as do all vega and curvature
charges, every DRC value of the sample and RRAO. The binding scenario is LOW on
both sides.

### Differences on the sample

The gap is theirs minus mine.

| Level | Key | Mine | Theirs | Gap | Class |
| --- | --- | ---: | ---: | ---: | --- |
| `risk_class` | CSR_NS DELTA LOW | 62,844.49 | 46,888.09 | -15,956.40 | Bug on my side (#458) |
| `risk_class` | CSR_NS DELTA MEDIUM | 48,260.89 | 42,464.09 | -5,796.80 | Bug on my side (#458) |
| `risk_class` | CSR_NS DELTA HIGH | 60,572.00 (`ALT_SB`) | 37,522.06 | -23,049.95 | Bug on my side (#458) |
| `risk_class` | EQ DELTA LOW | 1,156,963.13 | 1,089,214.78 | -67,748.35 | Bug on my side (#458) |
| `risk_class` | EQ DELTA MEDIUM | 1,109,540.41 | 1,041,894.55 | -67,645.85 | Bug on my side (#458) |
| `risk_class` | EQ DELTA HIGH | 1,059,848.32 | 992,320.36 | -67,527.96 | Bug on my side (#458) |
| `bucket` | CSR_NS DELTA HIGH 1 `S_b` | 27,584.50 (`ALT_SB`) | 32,500.00 | 4,915.50 | Consequence of #458 |
| `bucket` | CSR_NS DELTA HIGH 2 `S_b` | -30,475.40 (`ALT_SB`) | -38,000.00 | -7,524.60 | Consequence of #458 |
| `summary` | `SBM_LOW` | 3,163,703.42 | 3,079,998.67 | -83,704.75 | Consequence of #458 |
| `summary` | `SBM_MEDIUM` | 3,039,394.38 | 2,965,951.72 | -73,442.66 | Consequence of #458 |
| `summary` | `SBM_HIGH` | 2,932,555.62 | 2,841,977.71 | -90,577.91 | Consequence of #458 |
| `summary` | `SBM` | 3,163,703.42 | 3,079,998.67 | -83,704.75 | Consequence of #458 |
| `summary` | `TOTAL` | 3,877,792.81 | 3,794,088.06 | -83,704.75 | Consequence of #458 |

### Further differences on the variant

The variant has the same SBM differences, with the same gaps: its rejected
rows change no CSR or equity delta. Its SBM charge is 3,019,799.73 for me and
2,936,094.98 for the implementation. The variant adds a fourth BANK_A position
(`K4`, BBB, notional 100) to the three of the sample (A), which gives four more
differences:

| Level | Key | Mine | Theirs | Gap | Class |
| --- | --- | ---: | ---: | ---: | --- |
| `drc_obligor` | CORP BANK_A `risk_weight` | 0.06 (BBB) | 0.03 | -0.03 | Interpretation |
| `drc_bucket` | CORP `weighted_long` | 364,404.50 | 246,952.25 | -117,452.25 | Consequence of the interpretation |
| `drc_bucket` | CORP `charge` | 364,404.50 | 246,952.25 | -117,452.25 | Consequence of the interpretation |
| `summary` | `DRC_NONSEC` | 820,001.36 | 702,549.11 | -117,452.25 | Consequence of the interpretation |

`TOTAL` differs by both causes together: 3,917,301.09 for me, 3,716,144.09 for
the implementation (-201,157.00).

## 🔎 Classification

### Other-sector buckets: bug on my side (#458)

My engine and my reference add the other-sector buckets (CSR non-securitization
bucket 16, equity bucket 11) to the risk-class charge outside the square root,
without diversification. The implementation keeps them inside the square root
of MAR21.4(5), where γ is 0 with every other bucket.

I traced the difference before classifying it. Running the implementation
without the bucket-16 and bucket-11 rows, and adding their `K_b` outside the
root (42,000 for CSR, 70,000 for equity), gives my six capitals with a gap of
0.00, on the sample and on the variant. So the bucket-level values agree, and
the whole gap is the aggregation across buckets.

The MAR text supports the implementation:
- MAR21.4(5) applies the across-bucket formula to every bucket of the risk
  class.
- MAR21.56(1)(2) and MAR21.79(1)(2) make `K_b` of the other-sector bucket the
  simple sum of the absolute net weighted sensitivities (delta and vega), and
  the larger of the two sums of positive CVRs (curvature). Both rules are within
  the bucket.
- MAR21.57, Table 5 applies γ "across buckets 1 to 18", with 0% between bucket
  16 and every other bucket. MAR21.80(2) gives "0% if either of bucket b and
  bucket c is bucket 11", within buckets 1 to 13.
- The only rule that adds a bucket outside the root is MAR21.71, for bucket 25
  of non-CTP securitizations, which MAR21.70 leaves out of its γ ("across
  buckets 1 to 24"). No paragraph says this for bucket 16 or 11.
- Vega takes the delta γ (MAR21.95) and curvature squares it (MAR21.5(4),
  MAR21.101), so γ = 0 stays 0 in every component and in the three scenarios of
  MAR21.6.

My rule overstates the charge whenever the other-sector bucket and another
bucket of the same risk class both hold risk factors. It was not a decision of
#29: `docs/methodology.md` cited MAR21.56 and MAR21.79 for it, which do not say
it. The fix is #458 (P1). In CSR HIGH, the bucket-16 term inside the root makes
the radicand positive, so the alternative `S_b` of MAR21.4(5)(b) is no longer
needed; this is why the two `S_b` of buckets 1 and 2 differ.

### BANK_A credit quality: interpretation

When an obligor's positions carry different credit qualities, I apply the
worst one, with the highest risk weight, and warn (MAR22.24; #142, decision #29
item 4b). The implementation takes the credit quality of the obligor's first
row. In the variant, BANK_A has three A positions and one BBB position, so I
apply 6% and the implementation 3%. I keep my decision: it is the conservative
reading, and the methodology records it.

## 🔁 Run after the fix of #458

I repeated the run on the branch of the fix, at
`4dd8940ca931ab4d79660c62491cd788b6ad0be5` (the fix of #458 with this record
merged in), with the same commands, the same implementation commit and the
same environment. The implementation's validation again returned no message,
and the binding scenario is LOW on both sides.

| Level | Sample: compared | Matched | Different | Variant: compared | Matched | Different |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| `risk_class` | 45 | 45 | 0 | 45 | 45 | 0 |
| `bucket` | 315 | 315 | 0 | 324 | 324 | 0 |
| `drc_obligor` | 24 | 24 | 0 | 21 | 20 | 1 |
| `drc_bucket` | 18 | 18 | 0 | 18 | 16 | 2 |
| `summary` | 8 | 8 | 0 | 8 | 6 | 2 |

Every value of the sample matches; its total is now 3,794,088.06 on both sides.
On the variant, every SBM value matches, and the five differences left are
those of the BANK_A interpretation: the risk weight, the CORP `weighted_long`
and `charge`, `DRC_NONSEC` and `TOTAL` (3,833,596.34 for me, 3,716,144.09 for
the implementation, -117,452.25).
