# 🧭 Benchmark of the CRR3 profile — December 15, 2026

This is the record of issue #488: the first run of the
[benchmark](../benchmark.md) on the EU CRR3 engine, against the two
implementations of #445 and #446, each run with the CRR parameters it offers.
The method, the levels, the tolerance and the classes are those of
`docs/benchmark.md`. Agreement shows that two readings match; it certifies
neither side.

| | |
| --- | --- |
| Implementations | A Python implementation under the MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, run with its EU regime (numpy 2.5.5, pandas 3.1.2); a Rust engine with Python bindings under the GNU GPL v3 (or a proprietary license), version 0.7.0 from PyPI, run with its CRR2 jurisdiction (polars 0.20.27, pyarrow 26.0.1). Both on Python 3.13.18, each in its own virtual environment; neither is a dependency of this repository, and none of their code is copied here |
| Case | `tools/export_benchmark_case.py` on `70c7fe723bd14001b8a8203d3d7759422a6513af` (`test/488-benchmark-crr3`): the sample, the `invalid-rows` variant of the acceptance checks and the `crr3-coverage` variant |
| Adapters | [`tools/benchmark_python_mit.py`](../../tools/benchmark_python_mit.py) and [`tools/benchmark_rust_gpl.py`](../../tools/benchmark_rust_gpl.py), both with `--regime crr` |
| Comparer | [`tools/compare_benchmark.py`](../../tools/compare_benchmark.py) |
| Result | No bug on my side. Every difference has a cause on the other side, a parameter set older than CRR3, a treatment one side does not have, or one of my recorded interpretations. With my correlations and the floored and capped DRC maturity given to the Rust engine, the CRR3 areas it covers match but for the causes listed below |

## 🔭 Scope under CRR3 parameters

Neither implementation has a CRR3 parameter set:
- **The Python implementation** has a BCBS regime and an EU regime. The EU
  regime adds the EU provisions to the BCBS parameters: the EU ETS risk
  weight of 40% and the tenor divisor of 99.1% for carbon trading in bucket
  3, the 0% DRC weight for flagged exposures, the RRAO exemptions, the DRC
  maturity reliefs and the two multipliers of Delegated Regulation (EU)
  2026/1221. Its other tables are those of MAR.
- **The Rust engine** has a BCBS jurisdiction and a CRR2 jurisdiction. The CRR2
  set has 20 CSR buckets, the CRR DRC weights and the ERM II treatment; its
  other tables are those of MAR.

So I ran each with the set closest to CRR3, and read its coverage area by
area from its parameters, from the runs below and, where the case had no
row for a provision, from the crr3-coverage variant. The IDs are those of the
[CRR3 differences](../crr3-differences.md).

| Area | Provision | Python, EU regime | Rust, CRR2 |
| --- | --- | --- | --- |
| CSR non-securitization buckets | 20 buckets, sub-buckets 10A and 10B (C1, C2; Article 325ah) | Not compared: 18 buckets of MAR21.51. The adapter leaves the rows out | Compared. The 20 buckets with the weights of Table 4, except bucket 9 (10% for 1.0%) and bucket 10, one bucket at 2.5% for 10A (1.5%) and 10B (2.5%) |
| CSR rating correlation | γ(rating) of Article 325aj with decision O3 (C5) | Not compared | Compared. Differs for an index bucket and a named bucket of the same credit quality category, and for buckets 4 and 13; matches with my γ |
| GIRR √2 | Seven currencies and the domestic currency (G1; Article 325ae(3)) | Compared: matches, inflation and cross-currency basis weights included | Compared: tenor weights only (interpretation below) |
| FX √2 | The 202 pairs of Delegated Regulation (EU) 2022/2058 (F1; Article 325av(4)) | Compared: matches, with a pair outside the list | Compared: matches |
| GIRR inflation | One risk factor per currency (G3; Article 325l(5)) | Compared: one factor per curve, at 99.9% | Compared: one factor per currency; matches |
| GIRR cross-currency basis | Bases over the euro and the US dollar (G4; Article 325l(6)) | Compared: matches | Compared: matches but for the √2 above |
| ERM II | γ 80% with the euro (G2; Article 325ag(2)); risk weight 5% or the narrower band, 2.25% for DKK (F2; Article 325av(2) and (3)) | Compared: has neither (50% and 15%) | Compared: both match |
| Commodity buckets 3a and 3b | EU ETS 40%, non-EU ETS 60%, and the ETS tenor divisor (M1, M4; Article 325as, Delegated Regulation (EU) 2026/1221 Article 495r) | Compared: the weights match; 3a and 3b are one bucket with bucket 3 | Compared: no bucket 3a; both go to bucket 3 at 60% |
| Vega risk weights | Table of 100% and 77.78% (V1; Article 325ax(2)) | Compared: the liquidity horizon formula, 77.7817% | Compared: the same formula |
| DRC weights | Credit quality steps, unrated, defaulted (D1; Article 325y(1)) | Compared: matches | Compared: matches |
| DRC zero weight | 0% (D2; Article 325y(2)) | Compared: matches | Compared: matches (below) |
| RRAO | Multiplier of 0 (R1; Delegated Regulation (EU) 2026/1221 Article 495p) | Compared: matches, through its exemption flag | Not compared independently: the engine has no such multiplier, so the adapter leaves those positions out |
| CSR securitization not in the ACTP | Table 7, γ 0%, bucket 25 added outside the square root (S1, S2; Articles 325am to 325ao) | Not compared: no securitization | Compared. Differs in the correlations within a bucket, γ and bucket 25 |
| CSR securitization in the ACTP | Table 6 and its correlations (T1-T3; Articles 325ak and 325al) | Not compared | Compared. Differs in the bond/CDS basis correlation and the other-sector bucket 18 |
| DRC securitization | Articles 325aa to 325ad | Not compared | Not compared: the engine derives the weight from a rating table; the case gives the weight of the tranche. The adapter does not map it |
| Multipliers | SBM × 0.9 (A1; Article 495s(1)) and the bank-specific multiplier (O9; Article 495v) | Run with both at 1 | The engine has neither |

The multipliers enter after the comparison: both implementations report the
SBM and the total without them, and the case's `summary` gives my
`TOTAL_WITHOUT_MULTIPLIERS`, the SBM before its multiplier plus the DRC and
RRAO. `SBM_AFTER_MULTIPLIER`, `TOTAL_BEFORE_MULTIPLIER` and `TOTAL` stay only
on my side.

## 🧪 The crr3-coverage variant

The sample has no row for several CRR3 provisions. `--variant crr3-coverage`
adds 22 rows to the sample (`CRR3_COVERAGE_ROWS` in the export tool), and my
run accepts all of them:
- GIRR: a DKK curve (ERM II), a PLN curve (not specified), a second EUR
  inflation curve, and a GBP curve with a basis over the US dollar;
- FX: DKK (ERM II) and PLN (not a listed pair);
- CSR non-securitization: buckets 2, 9, 10A, 10B, 11 and 20;
- commodity: two EU ETS tenors in bucket 3a and one non-EU ETS row in 3b;
- equity: small-cap vega in bucket 9;
- DRC: credit quality step 5 and a defaulted obligor;
- RRAO: the categories `BERMUDAN`, `REALIZED_VOL` and `EXOTIC_HEDGE`, whose
  multiplier is 0.

## ⚙️ Commands

```text
# the cases
python3 tools/export_benchmark_case.py CASE/sample
python3 tools/export_benchmark_case.py CASE/variant --variant invalid-rows
python3 tools/export_benchmark_case.py CASE/coverage --variant crr3-coverage

# the Python implementation, in its own environment (MIT_ENV), on each case
MIT_ENV/bin/python tools/benchmark_python_mit.py CASE/sample IMPL_DIR OUT/mit-sample --regime crr

# the Rust engine, in its own environment (BENCH_ENV), on each case
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py CASE/sample OUT/rust-sample --regime crr
BENCH_ENV/bin/python tools/benchmark_rust_gpl.py CASE/sample OUT/rust-sample-diag --regime crr --diagnostic

# the comparison, for each output
python3 tools/compare_benchmark.py CASE/sample OUT/rust-sample/results.csv --out diff.csv
```

With `--regime crr` and `--diagnostic`, the Rust engine receives my
parameters where its own differ: the DRC maturity already floored at three
months and capped at one year (Article 325x), my CSR non-securitization γ
(Article 325aj, decision O3), my ACTP γ and its bond/CDS basis correlation of
99% (Article 325al), and a γ of 0% across the other securitization buckets
(Article 325ao(1)). I ran every Rust run twice: the inputs were
byte-identical, and the results equal to within 8 × 10⁻¹⁶ relative (the
engine sums in parallel). Neither implementation returned a validation
message. The Python implementation's `run.json` lists the CSR
non-securitization and securitization rows under `not_carried`: 30 on the
sample and the invalid-rows variant, 36 on the coverage variant. The Rust
engine's lists the three RRAO positions of the coverage variant whose
multiplier is 0.

## 📊 Comparison

Compared, matched and different values per level:

| Run | `risk_class` | `bucket` | `drc_obligor` | `drc_bucket` | `summary` |
| --- | --- | --- | --- | --- | --- |
| Python, sample | 36 / 33 / 3 | 243 / 231 / 12 | 24 / 24 / 0 | 18 / 18 / 0 | 8 / 3 / 5 |
| Python, invalid-rows | 36 / 33 / 3 | 252 / 240 / 12 | 21 / 20 / 1 | 18 / 16 / 2 | 8 / 2 / 6 |
| Python, crr3-coverage | 36 / 24 / 12 | 297 / 265 / 32 | 30 / 30 / 0 | 18 / 18 / 0 | 8 / 3 / 5 |
| Rust, sample | 63 / 48 / 15 | 276 / 240 / 36 | 24 / 16 / 8 | 18 / 6 / 12 | 8 / 2 / 6 |
| Rust, sample, diagnostic | 63 / 51 / 12 | 276 / 243 / 33 | 24 / 24 / 0 | 18 / 18 / 0 | 8 / 3 / 5 |
| Rust, invalid-rows | 63 / 48 / 15 | 282 / 246 / 36 | 21 / 13 / 8 | 18 / 9 / 9 | 8 / 2 / 6 |
| Rust, invalid-rows, diagnostic | 63 / 51 / 12 | 282 / 249 / 33 | 21 / 20 / 1 | 18 / 16 / 2 | 8 / 2 / 6 |
| Rust, crr3-coverage | 63 / 45 / 18 | 336 / 288 / 48 | 30 / 21 / 9 | 18 / 6 / 12 | 8 / 2 / 6 |
| Rust, crr3-coverage, diagnostic | 63 / 45 / 18 | 336 / 291 / 45 | 30 / 30 / 0 | 18 / 18 / 0 | 8 / 3 / 5 |

Values only on my side are not differences: the classes and buckets an
implementation does not carry, the `risk_factors` count the Rust engine does
not report, the DRC securitization and the summary measures after the
multipliers.

On the sample, the Python implementation matches every GIRR, equity,
commodity and FX value but the equity vega weight, every DRC value with the
0% sovereigns, and RRAO (77,500). The Rust engine, with `--diagnostic`,
matches every CSR non-securitization charge, every commodity, FX, curvature
and DRC value, and RRAO. The binding scenario is LOW for both on every case.

### Differences

The values are those of the MEDIUM scenario; the other two have the same
causes. The gap is theirs minus mine.

| Run | Level | Key | Mine | Theirs | Class |
| --- | --- | --- | ---: | ---: | --- |
| Both, every case | `bucket`, `risk_class` | EQ VEGA bucket 12 `K_b`; EQ VEGA capital | 388,900.00; 348,361.51 | 388,908.73; 348,369.33 | Parameters: vega weight |
| Rust, every case | `bucket`, `risk_class` | GIRR DELTA EUR `S_b`, USD `S_b`; GIRR DELTA capital (sample) | 41,648.59; -6,010.41; 40,291.11 | 43,523.11; -1,324.12; 44,946.85 | Interpretation: scope of the √2 |
| Rust, coverage | `bucket` | GIRR DELTA GBP `S_b` | 1,272.79 | 1,413.38 | Interpretation: scope of the √2 |
| Rust, every case | `bucket` | CSR_NS DELTA 18 `S_b` | 6,000.00 | 42,000.00 | Other side: other-sector `S_b` (#446) |
| Rust, default runs | `risk_class` | CSR_NS DELTA capital (sample) | 45,205.07 | 42,840.39 | Parameters: CSR γ of the CRR2 set |
| Rust, coverage | `bucket`, `risk_class` | CSR_NS DELTA 9 `K_b`; CSR_NS DELTA capital (diagnostic) | 700.00; 44,992.72 | 7,000.00; 45,526.90 | Parameters: CSR weights of the CRR2 set |
| Rust, every case | `bucket` | CSR_SEC_NCTP DELTA 1 `K_b` | 4,076.12 | 4,073.81 | Other side: correlations within a non-ACTP bucket |
| Rust, every case | `risk_class` | CSR_SEC_NCTP DELTA capital (sample, default; diagnostic) | 9,835.27 | 7,321.78; 6,969.11 | Other side: γ and bucket 25 |
| Rust, every case | `bucket`, `risk_class` | CSR_SEC_CTP DELTA 18 `K_b`; capital (sample, diagnostic) | 10,400.00; 21,410.13 | 6,776.85; 19,903.75 | Other side: ACTP other-sector bucket |
| Rust, default runs | `bucket` | CSR_SEC_CTP DELTA 4 `K_b` | 16,131.76 | 15,891.36 | Other side: ACTP basis correlation |
| Rust, default runs | `drc_obligor`, `drc_bucket`, `summary` | `DRC_NONSEC` (sample) | 188,542.54 | 385,096.37 | Other side: DRC maturity (#446) |
| Rust, coverage | `risk_class` | COM DELTA capital | 394,624.12 | 366,440.32 | Parameters: no bucket 3a in the CRR2 set |
| Python, coverage | `bucket`, `risk_class` | COM DELTA 3 `K_b`; COM DELTA capital | 120,000.00; 394,624.12 | 164,298.76; 399,990.74 | Scope: buckets 3a and 3b |
| Python, coverage | `bucket`, `risk_class` | FX DELTA DKK `K_b`; FX DELTA capital | 22,500.00; 268,346.99 | 150,000.00; 340,084.18 | Scope: ERM II risk weight |
| Python, coverage | `risk_class` | GIRR DELTA capital | 41,937.15 | 41,267.38 | Scope: ERM II correlation |
| Python, coverage | `bucket` | GIRR DELTA EUR `K_b`, `risk_factors` | 36,140.14; 6 | 36,140.07; 7 | Scope: one inflation factor per currency |
| Both, invalid-rows | `drc_obligor`, `drc_bucket` | CORP BANK_A `risk_weight` | 0.06 | 0.03 | Interpretation: BANK_A credit quality (#445) |
| Both, every case | `summary` | `SBM`, `TOTAL_WITHOUT_MULTIPLIERS` | | | The sum of the causes above and the classes not carried |

The summary gaps add up. On the sample, the Rust engine's `SBM` with
`--diagnostic` is 3,048,210.37 against my 3,048,780.97, the sum of the GIRR,
equity vega and securitization gaps at the binding scenario. Its
`TOTAL_WITHOUT_MULTIPLIERS`, 3,314,252.90 against my 3,613,366.88, adds my
DRC securitization of 298,543.37, which it does not have. The Python
implementation's `SBM` of 2,824,206.89 lacks the CSR non-securitization and
securitization charges, and its total, 3,090,249.43, the DRC securitization
as well.

## 🔎 Classification

### Vega weight: parameters

Article 325ax(2) gives a table: 77.78% for large-cap equity and indices. Both
implementations compute MAR21.92, min(55% × √(LH / 10), 100%), which is
77.7817% for a liquidity horizon of 20 days. The relative gap, 2.2 × 10⁻⁵, is
above the tolerance. The register records it (V1). The small-cap bucket of
the coverage variant, at 100%, matches on both sides.

### Scope of the √2: interpretation

As in #446, the Rust engine divides only the tenor weights of the specified
currencies by √2, not the inflation and cross-currency basis weights. Article
325ae(3) divides the weights of the most liquid currencies without a
distinction, and I keep that reading ([methodology](../methodology.md#interpretations-and-simplifications-to-review),
item 1). The Python implementation applies the same reading as mine and
matches. Each gap is the √2 share of a 1.6% weight: for the EUR inflation
sensitivity of 400,000, 6,400 against 4,525.48; on the coverage variant,
the GBP basis over the US dollar adds 30,000 × 1.6% × (1 − 1/√2) = 140.59.

### CSR γ of the CRR2 set: parameters

I measured the engine's γ between every pair of the named and index CSR
buckets of the cases, from the charge of two single sensitivities. It differs from mine in two ways:
- between an index bucket and a named bucket of the same credit quality
  category, the engine applies the rating factor of 50%: 22.5% for bucket 19
  with buckets 2, 3, 4, 9 and 10, and for bucket 20 with buckets 11 and 13,
  where I have 45%. Article 325aj sets the rating factor at 50% only between
  an index bucket and a bucket of the other category (C5);
- between buckets 4 and 13, both financials, steps 1 to 3 and 4 to 6, the
  engine has 25%; I have 50%, the rating factor times a sector correlation
  of 100%.

With my γ (`--diagnostic`), the three CSR charges of the sample match, and
the gap on the coverage variant is only the bucket weights below. The engine
calls this set CRR2, which CRR3 amended; I class it as parameters and did not
check it against the 2019 text.

### CSR weights of the CRR2 set: parameters

The engine weighs bucket 9 at 10%. Table 4 of Article 325ah gives 1.0% for
Member State covered bonds. Its bucket 10 is a single bucket at 2.5%, where
Table 4 gives 1.5% for credit quality step 1 and 2.5% for steps 2 and 3 (C2).
The adapter sends 10A and 10B to the engine's bucket 10, so their bucket
values are only on my side. Every other CSR weight of Table 4 matches, from
the engine's own weights.

### Other-sector `S_b` and DRC maturity: other side

These are the departures of #446, unchanged under CRR2:
- the engine reports `S_b` of the other-sector bucket as the sum of absolute
  values, with no effect on the charge;
- it scales the gross JTD by the year fraction without the floor and the cap
  of Article 325x.

With `--diagnostic`, every obligor and bucket of the DRC matches on the
sample and the coverage variant, the 0% sovereigns, step 5 and the defaulted
obligor included, and on the invalid-rows variant but for BANK_A (below). The
engine knows no `ZERO_RW` rating and weighs it at 0, which is the 0% of
Article 325y(2). The JTD still counts in the hedge benefit ratio, as mine
does.

### Securitizations: other side

The case has had securitization rows since #538 and #539. The engine has both
classes, and its weights match Tables 6 and 7 on the case's buckets. Four
departures remain:
- **Correlations within a non-ACTP bucket.** I measured the engine's
  correlation from pairs of single sensitivities. Between a bond and a CDS
  of the same tranche and tenor it has 100%, and between two tranches of the
  same tenor and type 39.92%. Article 325an(1) gives the bond/CDS basis
  correlation of 99.90% and a tranche correlation of 40%. The gap on bucket
  1 of the sample is 2.31.
- **γ and bucket 25, not in the ACTP.** With γ = 0% given to it, the engine
  still adds bucket 25 inside the square root: √(4,073.81² + 2,100² +
  5,250²) = 6,969.11. Article 325ao(1) sets γ at 0%, and Article 325ao(2)
  adds the charge of bucket 25 outside the square root: 4,585.27 + 5,250 =
  9,835.27 for me. With its own γ the engine gives 7,321.78, which is a γ of
  80% between the three buckets.
- **ACTP basis correlation.** The engine has 99.9% between a bond and a CDS of
  the same name; Article 325al(1) gives 99%, as MAR21.60 does. With 99%
  (`--diagnostic`), bucket 4 matches.
- **ACTP other-sector bucket.** The engine aggregates bucket 18 of the ACTP
  with the name correlation of 35%. Article 325al(1) applies Article 325ai,
  whose paragraph 2 makes `K_b` of the other-sector bucket the sum of
  absolute values. The CTP charge of the sample then follows: the gap is the
  `K_b` of bucket 18 alone.

A probe outside the case also found the engine's weight for bucket 9 of the
non-ACTP securitizations at 1.25%. Table 7 of Article 325am(1) gives
1.125%, as MAR21.65 does. The case has no row in that bucket.

### Commodity buckets 3a and 3b

- **Rust, parameters.** The CRR2 set has no bucket 3a. The adapter sends 3A
  and 3B to bucket 3, where the EU ETS rows take 60% instead of 40% and the
  tenor divisor of Article 495r is not applied.
- **Python, scope.** The EU regime gives EU ETS carbon trading its 40% inside
  bucket 3, and non-EU ETS carbon trading the 60% of bucket 3. The weights
  agree with mine: the engine's bucket 3 `S_b` of 200,000 is the sum of my
  three buckets 3, 3a and 3b (120,000 + 20,000 + 60,000). Table 9 of Article
  325as makes 3a and 3b buckets of their own, so the gap is the
  intra-bucket correlation in place of γ.

### ERM II and inflation: scope (Python)

The EU regime has neither the ERM II treatment nor one inflation risk factor
per currency:
- it weighs DKK at 15% where Article 325av(3) gives 2.25%;
- it correlates the DKK and EUR GIRR buckets at 50% where Article 325ag(2)
  gives 80%. With its bucket values and γ = 80%, its GIRR charge would be
  41,937.08 against my 41,937.15;
- it keeps the two EUR inflation curves as two risk factors at 99.9%, where
  Article 325l(5) nets them into one. The gap is 0.07 on the EUR `K_b`.

The Rust engine has all three. I checked its 80% the same way and its netting
with two inflation curves of opposite sign, which give a `K_b` of 0.

### BANK_A credit quality: interpretation

This is the difference of #445 and #446, on the invalid-rows variant. When an
obligor's positions carry different credit qualities, I apply the worst one
and warn. Both implementations take the weight of the first row. I keep my
decision.

## 📝 Notes

- No difference is a bug on my side, so no issue was opened.
- The departures and parameter differences on the other side are recorded
  here; they are not reported to the authors yet.
- The RRAO of the Rust engine matches because the adapter applies Article
  495p for it. That comparison checks the weights, not the exemption.
- What no implementation I can run covers under CRR3 parameters stays
  checked only by my reference and the hand-calculated tests:
  - the CSR non-securitization correlations as published (the Rust engine
    matched them only with my γ);
  - bucket 25 of the non-ACTP securitizations and the ACTP other-sector
    bucket;
  - the DRC securitization;
  - the separate commodity buckets 3a and 3b;
  - the vega table to the last digit.
