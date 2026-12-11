# 🧭 Benchmark against an independent Rust engine — December 11, 2026

This is the record of issue #446: the second run of the
[benchmark](../benchmark.md) against an FRTB SA implementation written by
other people. The method, the levels, the tolerance and the classes are those
of `docs/benchmark.md`. Agreement shows that two readings match; it certifies
neither side.

| | |
| --- | --- |
| Implementation | Rust engine with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0 from PyPI |
| Its environment | Python 3.13.18 with the pins of [`tools/benchmark_rust_gpl_requirements.txt`](../../tools/benchmark_rust_gpl_requirements.txt) (the engine 0.7.0, polars 0.20.27, pyarrow 26.0.1), in its own virtual environment; not a dependency of this repository, and none of its code is copied here |
| Its own tests | Not run: they are Rust tests of its source tree, and I ran the published wheel |
| Case | `tools/export_benchmark_case.py` on `795540fe37e5e3d578b249c97dac2c4c0981b8a2` (`release/v0.4.0`): the sample, and the `invalid-rows` variant |
| Adapter | [`tools/benchmark_rust_gpl.py`](../../tools/benchmark_rust_gpl.py) |
| Comparer | [`tools/compare_benchmark.py`](../../tools/compare_benchmark.py) |
| Result | 35 differences on the sample and 47 on the variant, from five causes: three on the other side, two interpretations, none a bug on my side. With my CSR correlations and the floored and capped DRC maturity given to the engine, the sample matches at every level but one reported `S_b` |

## 🔭 Scope

I read the scope from the engine's data model and measures, because its
documentation does not list it.
- **SBM:** delta, vega and curvature for GIRR, CSR non-securitization, CSR
  securitization (correlation trading and non-correlation trading), equity,
  commodity and FX, with the three correlation scenarios.
- **DRC:** non-securitization and non-correlation-trading securitization; no
  correlation trading portfolio.
- **RRAO:** exotic and other residual risks.
- **Parameter sets:** BCBS (the default) and EU CRR2. I ran it with BCBS.
- **Inputs:** a single risk table with one row per sensitivity and one
  column per tenor. Curvature comes from each row's up and down P&L, and DRC
  from a gross JTD with a maturity date.

The overlap is my whole scope: GIRR, CSR non-securitization, equity, commodity
and FX (delta, vega and curvature), DRC non-securitization and RRAO. The case
has no securitization or correlation-trading rows.

The adapter carries the discretions of the case's `params.csv` into the
engine:

| Case setting | Engine | Sample | Variant |
| --- | --- | --- | --- |
| `reporting_ccy` | `reporting_ccy` | `EUR` | `EUR` |
| `girr_specified_on` (MAR21.44) | `girr_sqrt2_div` | off | on |
| `fx_specified_on` (MAR21.88) | `fx_sqrt2_div` | off | on |
| `fx_curv_divisor_on` (MAR21.98) | `apply_fx_curv_div`, with `FxCurvDivEligibility` on options that do not reference the reporting currency | off | on |
| `fx_curv_divisor_all_on` | `FxCurvDivEligibility` on every FX row | off | off |

Three translations do not copy a value one to one:
- **Curvature:** each curvature row carries `PnL_Up = -cvr_up` and
  `PnL_Down = -cvr_down` with zero sensitivities. The engine's CVR,
  `-(PnL - RW x delta)`, then equals the case's.
- **DRC:** the engine takes the gross JTD as input. The adapter computes it
  from the notional, the market value and the LGD of the seniority
  (MAR22.11-MAR22.13). The maturity becomes a date in days of an Act/360 year
  from a fixed close-of-business date, so the engine's year fraction equals
  the case's maturity. When the maturity is not a whole number of days,
  the gross JTD makes up the rounding, so the scaled JTD is the case's.
- **FX:** the engine names a bucket by the currency followed by the reporting
  currency (`USDEUR`); the adapter maps it back.

The engine's validation returned no message in any run. It does not report the
number of risk factors of a bucket, so the case's `risk_factors` rows (105 on
the sample, 108 on the variant) are only on my side. The adapter reads back
only the buckets the case has inputs for, because the engine also reports
every empty bucket.

## ⚙️ Commands

```text
# the case
python3 tools/export_benchmark_case.py CASE/sample
python3 tools/export_benchmark_case.py CASE/variant --variant invalid-rows

# the engine, in its own environment
python3.13 -m venv BENCH_ENV
BENCH_ENV/bin/pip install -r tools/benchmark_rust_gpl_requirements.txt
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py CASE/sample OUT/sample
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py CASE/variant OUT/variant
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py CASE/sample OUT/sample-diag --diagnostic
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py CASE/variant OUT/variant-diag --diagnostic

# the comparison
python3 tools/compare_benchmark.py CASE/sample OUT/sample/results.csv --out diff-sample.csv
python3 tools/compare_benchmark.py CASE/variant OUT/variant/results.csv --out diff-variant.csv
```

`--diagnostic` gives the engine two of my parameters where its own differ, so
that the run checks the rest of the chain:
- my CSR cross-bucket correlations (MAR21.57), as the three scenario
  matrices the engine accepts as calculation parameters;
- the DRC maturity, already floored at three months and capped at one year
  (MAR22.15-18).

`OUT/*/run.json` holds the package versions, the engine settings, the
validation messages and the case's commit and variant. I ran the four runs
twice. The inputs were byte-identical, and the results had the same rows,
with values equal to within one part in 10^15: the engine sums in parallel,
so the last digit can change from run to run.

## 📊 Comparison

The engine as published:

| Level | Sample: compared | Matched | Different | Variant: compared | Matched | Different |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| `risk_class` | 45 | 42 | 3 | 45 | 39 | 6 |
| `bucket` | 210 | 207 | 3 | 216 | 201 | 15 |
| `drc_obligor` | 24 | 16 | 8 | 21 | 13 | 8 |
| `drc_bucket` | 18 | 3 | 15 | 18 | 6 | 12 |
| `summary` | 8 | 2 | 6 | 8 | 2 | 6 |

With `--diagnostic`:

| Level | Sample: compared | Matched | Different | Variant: compared | Matched | Different |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| `risk_class` | 45 | 45 | 0 | 45 | 42 | 3 |
| `bucket` | 210 | 207 | 3 | 216 | 201 | 15 |
| `drc_obligor` | 24 | 24 | 0 | 21 | 20 | 1 |
| `drc_bucket` | 18 | 18 | 0 | 18 | 16 | 2 |
| `summary` | 8 | 8 | 0 | 8 | 2 | 6 |

Every GIRR, equity, commodity and FX value of the sample matches, as do all
vega and curvature charges, every DRC risk weight and RRAO (77,500 on both
sides). The binding scenario is LOW on both sides in every run. With
`--diagnostic`, the sample's total is 3,794,088.06 on both sides.

### Differences on the sample

The gap is theirs minus mine.

| Level | Key | Mine | Theirs | Gap | Class |
| --- | --- | ---: | ---: | ---: | --- |
| `risk_class` | CSR_NS DELTA LOW | 46,888.09 | 44,486.43 | -2,401.65 | Other side: CSR γ table |
| `risk_class` | CSR_NS DELTA MEDIUM | 42,464.09 | 38,866.42 | -3,597.67 | Other side: CSR γ table |
| `risk_class` | CSR_NS DELTA HIGH | 37,522.06 | 32,282.42 | -5,239.64 | Other side: CSR γ table |
| `bucket` | CSR_NS DELTA 16 `S_b` (each scenario) | 6,000.00 | 42,000.00 | 36,000.00 | Other side: other-sector `S_b` |
| `drc_obligor` | one net JTD of each of the eight obligors | | | | Other side: DRC maturity |
| `drc_bucket` | 15 values of the three buckets | | | | Other side: DRC maturity |
| `summary` | `SBM_LOW`, `SBM_MEDIUM`, `SBM_HIGH`, `SBM` | | | -2,401.65 to -5,239.64 | Other side: CSR γ table |
| `summary` | `DRC_NONSEC` | 636,589.40 | 2,572,013.04 | 1,935,423.64 | Other side: DRC maturity |
| `summary` | `TOTAL` | 3,794,088.06 | 5,727,110.05 | 1,933,021.99 | Both |

### Further differences on the variant

The variant has the same CSR and DRC differences. It turns the GIRR and FX
discretions on and adds a fourth BANK_A position (`K4`, BBB, notional 100),
which gives two more causes:

| Level | Key | Mine | Theirs | Gap | Class |
| --- | --- | ---: | ---: | ---: | --- |
| `bucket` | GIRR DELTA EUR `S_b` (each scenario) | 41,648.59 | 43,523.11 | 1,874.52 | Interpretation: MAR21.44 scope |
| `bucket` | GIRR DELTA USD `S_b` (each scenario) | -6,010.41 | -1,324.12 | 4,686.29 | Interpretation: MAR21.44 scope |
| `bucket` | GIRR DELTA EUR and USD `K_b` (each scenario) | | | 865.47 to 2,891.12 | Interpretation: MAR21.44 scope |
| `risk_class` | GIRR DELTA LOW | 42,725.87 | 46,478.53 | 3,752.66 | Interpretation: MAR21.44 scope |
| `risk_class` | GIRR DELTA MEDIUM | 40,291.11 | 44,946.85 | 4,655.74 | Interpretation: MAR21.44 scope |
| `risk_class` | GIRR DELTA HIGH | 37,699.43 | 43,361.09 | 5,661.66 | Interpretation: MAR21.44 scope |
| `drc_obligor` | CORP BANK_A `risk_weight` | 0.06 (BBB) | 0.03 | -0.03 | Interpretation: BANK_A credit quality |
| `drc_bucket` | CORP `weighted_long`, `charge` (diagnostic run) | 364,404.50 | 246,952.25 | -117,452.25 | Interpretation: BANK_A credit quality |

With `--diagnostic`, the variant's `DRC_NONSEC` is 820,001.36 for me and
702,549.11 for the engine, and `TOTAL` is 3,833,596.34 and 3,719,896.76. FX,
with the specified-pair divisor and the curvature divisor on, matches
everywhere, including the added JPY option.

## 🔎 Classification

### CSR γ table: other side

The engine's sector correlation table for CSR non-securitization does not
match MAR21.57, Table 5. Rows 1, 2, 9, 10 and 16 to 18 match. In rows 3 to 8
and 11 to 15, the values are shifted by one or more columns, so 64 of the 306
entries off the diagonal differ from Table 5, and the table is no longer
symmetric. For example, γ is 5% from bucket 2 to bucket 3 and 75% from bucket
3 to bucket 2. Table 5 is symmetric, and γ multiplies each pair `S_b S_c` of
MAR21.4(5) in both orders.

The diagnostic run passes my table, built from the case's `params.csv`, as
the engine's three scenario matrices. With it, the three CSR delta charges and
every SBM total match. So the bucket values, the scenarios and the formula
agree, and the whole gap is the table.

### Other-sector `S_b`: other side, no effect on the charge

For bucket 16, the engine reports `S_b` equal to `K_b`, the sum of the
absolute weighted sensitivities: 42,000. MAR21.56 changes only `K_b` of the
other-sector bucket. `S_b` stays the sum of the weighted sensitivities of
MAR21.4(5)(a), 6,000 here. γ is 0 between bucket 16 and every other bucket,
on both sides, so this `S_b` does not enter the charge.

### DRC maturity: other side

The engine scales each gross JTD by its year fraction to maturity, with no
floor and no cap: 5 for a five-year bond, 0.1 for a position of 36 days.
MAR22.15-18 floor the scaling at three months and cap it at one year. Every
DRC value differs where a maturity is outside that range.

The diagnostic run gives the engine maturities already floored and capped.
With them, the obligors' net JTDs and risk weights, the hedge benefit ratios,
the weighted positions and the bucket charges all match on the sample. That
includes BANK_A, whose senior short is netted against its senior long.

### MAR21.44 scope: interpretation

With the specified-currency discretion on, I divide the inflation and
cross-currency basis weights of MAR21.43 by √2 as well as the tenor weights
of MAR21.42. The engine divides only the tenor weights. Each gap is the √2
share of one of those weights:
- EUR: 400,000 × 1.6% = 6,400 against 6,400/√2 = 4,525.48, a gap of
  1,874.52;
- USD: 1,000,000 × 1.6% = 16,000 against 11,313.71, a gap of 4,686.29.

MAR21.44 divides "the above risk weights", which come after MAR21.43. I
decided this reading on October 27, 2026 (#29, item 1) and implemented it in
#136. `docs/methodology.md` lists it among the interpretations. I keep it. The
first benchmark (#445) applies the same reading.

### BANK_A credit quality: interpretation

This is the difference of the first benchmark (#445). When an obligor's
positions carry different credit qualities, I apply the worst one and warn
(MAR22.24; #142, decision #29 item 4b). The engine takes, for each seniority
of an obligor, the risk weight of its first row: A for BANK_A's senior
positions. I keep my decision.

## 📝 Notes

- No difference is a bug on my side, so no issue was opened.
- The sample has no GIRR inflation or cross-currency basis vega, no DRC
  position without a maturity, and no equity, FX, inflation or
  cross-currency basis delta with a tenor (the run ignores it), its DRC
  maturities are whole numbers of days, and its tenors are exact (the run
  matches a vertex within 1e-6). I checked those translations on the sample
  with three such vega rows, four such delta rows, one position without a
  maturity, two with maturities of 0.501 and 0.7777 years, and three rows
  with tenors such as 4.999999999999999 added: with `--diagnostic`, every value but the CSR bucket 16 `S_b`
  matches, the GIRR, equity and FX charges and the obligors' net JTDs
  included.
- The three differences on the other side are recorded here; they are not
  reported to the engine's authors yet. This repository does not change the
  engine.
