# 🧮 Parameters of the three benchmark implementations — December 23, 2026

This is the record of issue #647. I compared, parameter by parameter, the
values the workbook delivers under CRR3 with those of the three external
implementations of the [benchmark](../benchmark.md). Then a later difference
can be put in the Parameters class, or ruled out of it, before anyone
analyses it. No portfolio was run; #650 to #656 do that.

| | |
| --- | --- |
| Implementations | **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime. **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 jurisdiction. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration (qualified in [#646](2026-12-23-benchmark-agpl-qualification.md)) |
| My parameters | `params.csv` of `tools/export_benchmark_case.py --variant crr3-coverage` on `d37fb07455bac977f56374e8ee42510d146bad1a`: 1,361 values from the `P_*` sheets of the template |
| How I read theirs | A: its parameter module, imported in its own environment, and its EU regime object. B: the numbers in the engine's Rust source of version 0.7.0, parsed from the source. C: its EU-EBA configuration file, read as data. None of their files is copied here |
| Comparison | A script outside the repository compared 784 to 793 values per implementation, element by element, at 10⁻⁹ (5 × 10⁻⁵ for the vega weights: my 77.78% against their 0.55 × √2) |
| Result | No parameter of mine is wrong against the CRR. C differs on seven parameters and has no RRAO or SBM multiplier; B differs on 40 values and lacks 9, most of them configurable; A differs mostly by structure, the MAR buckets of CSR |

## 📏 Classes

Each value is one of:
- **Equal**: the same value for the same element.
- **Different**: both values are given, with the CRR source of mine.
- **Absent**: the implementation has no such parameter.
- **Not comparable**: the implementation has another structure (another set
  of buckets), so the elements do not correspond.

For a difference I say whether a run can use my value without changing the
implementation's code:
- **Configurable**: through its own configuration, as B's calculation and
  build parameters or C's configuration file;
- **At run time**: A's parameters are module constants, which an adapter can
  set before a run without editing a file of A;
- **By the adapter**: the adapter can give the input already transformed, as
  it does today for B's DRC;
- **No**: only a code change would do it.

## 🧮 Reconciliation by parameter

Counts are elements; my values are the CRR3 defaults of the template, read on
2026-12-12 (`tests/regulatory_defaults.py`).

### General interest rate risk

| Parameter (my source) | A | B | C |
| --- | --- | --- | --- |
| Delta risk weights, 10 tenors (Article 325ae(1), Table 3) | Equal (10) | Equal (10) | Equal (10) |
| Inflation and cross-currency basis weights, 1.6% (Article 325ae(2)) | Equal (2) | Equal (2) | Equal (2) |
| Specified currencies, √2: EUR, USD, GBP, JPY, AUD, SEK, CAD and the reporting currency (Article 325ae(3); Delegated Regulation (EU) 2022/2058, Annex I) | Equal | Equal list; it divides only the tenor weights (#488) | Equal |
| θ 3%, floor 40%, different curves 99.9%, inflation 40%, basis 0%, γ 50% (Articles 325af and 325ag(1)) | Equal (6) | Equal (6) | Equal (5; the floor is inside its tenor matrix) |
| Tenor correlation, 45 pairs (Article 325af(2)) | Equal (45) | Equal (45) | Equal (45) |
| One inflation risk factor per currency (Article 325l(5)) | Different: one per curve. By the adapter: one curve per currency | Equal | Different: one per curve. By the adapter |
| ERM II γ of 80% with the euro: DKK (Article 325ag(2); decision O8, DKK is the only ERM II currency on 2026-12-12) | Absent: 50%. No | Different: DKK, BGN and HRK. Configurable (`erm2_ccys`) | Different: DKK and BGN. Configurable (`ERMIICcys`) |

### Credit spread risk, non-securitization

| Parameter (my source) | A | B | C |
| --- | --- | --- | --- |
| Risk weights, buckets 1 to 20 with 10A and 10B (Article 325ah, Table 4) | Not comparable: the 18 buckets of MAR21.51. No | Different (2 of 21): bucket 9 has 10% for my 1.0% (configurable, `csr_non_sec_weights_crr2`); 10A has its single bucket 10 at 2.5% for my 1.5% (no) | Equal (21) |
| Name 35%, index name 80%, tenor 65%, basis 99.9% (Article 325ai(1)) | Equal (4) | Different: index name 35% for buckets 19 and 20. Configurable (`csr_nonsec_delta_diff_name_rho_per_bucket_base`) | Equal (4) |
| γ = γ(rating) × γ(sector), 209 pairs (Article 325aj, Table 5; decision O3) | Not comparable: MAR21.57. No | Different (23): 22.5% for my 45% between an index bucket and a named bucket of the same credit quality (17 pairs); 25% for my 50% between 3 and 12, 4 and 13, 5 and 14, 6 and 15, 7 and 16, 8 and 17. Configurable (`csr_nonsec_delta_gamma_*`) | Different (1): buckets 1 and 19, 45% for my 22.5%. Configurable (its γ matrix) |
| Other-sector bucket 18: the sum of the absolute weighted sensitivities (Article 325ai(2)) | Equal rule | Different: a name correlation of 35%. No | Equal rule |

### Credit spread risk, securitization

| Parameter (my source) | A | B | C |
| --- | --- | --- | --- |
| ACTP risk weights, 18 buckets (Article 325ak, Table 6) | Not comparable: the 16 buckets of MAR21.59. No | Equal (18) | Equal (18) |
| ACTP name 35%, tenor 65%, basis 99% (Article 325al(1)) | Equal (3) | Different: basis 99.9%. Configurable (`csr_ctp_diff_basis_rho_base`) | Equal (3) |
| ACTP γ, 153 pairs (Article 325al(2)) | Not comparable: MAR21.61. No | Different (6): the same six pairs as above, 25% for my 50%. Configurable (`csr_ctp_delta_gamma_*`) | Equal (153) |
| Non-ACTP risk weights, 25 buckets (Article 325am(1), Table 7) | Equal (25) | Different (1): bucket 9 has 1.25% for my 1.125%. Configurable (`csr_sec_nonctp_weights`) | Equal (25) |
| Non-ACTP tranche 40%, tenor 80%, basis 99.9%, γ 0% with bucket 25 added outside the square root (Articles 325an and 325ao) | Equal (4) | Different: no basis correlation, its 99.9% multiplies the correlation of two tranches; γ 100% with bucket 25, inside the square root. Configurable but for bucket 25 (`csr_sec_nonctp_delta_*`) | Equal (4) |

### Equity, commodity and FX

| Parameter (my source) | A | B | C |
| --- | --- | --- | --- |
| Equity spot and repo weights, 13 buckets (Article 325ap, Table 8) | Equal (26) | Equal (26) | Equal (26) |
| Equity name correlations and spot/repo 99.9% (Article 325aq) | Equal (14; none for bucket 11, which needs none) | Equal (14) | Equal (14) |
| Equity γ, 78 pairs (Article 325ar) | Equal (78) | Equal (78) | Equal (78) |
| Commodity weights, buckets 1 to 11 with 3a at 40% and 3b at 60% (Article 325as, Table 9) | Equal (13; 3a through its EU ETS weight) | Different: no bucket 3a; 60% for my 40%. No | Equal (13) |
| Commodity correlations by bucket, tenor 99%, basis 99.9% (Article 325at) | Equal (15) | Equal (15) | Equal (15) |
| EU ETS tenor divisor 99.1% (Delegated Regulation (EU) 2026/1221, Article 495r) | Equal | Absent. No | Absent. No |
| Commodity γ, 78 pairs (Article 325au) | Equal (75). Not comparable (3): 3a and 3b are inside its bucket 3, so 3, 3a and 3b are aggregated as one bucket, not with my γ of 20% (#488). No | Equal (75). Not comparable (3): no bucket 3a or 3b, all three go to bucket 3. No | Equal (75). Not comparable (3): 3a and 3b are sub-buckets of its bucket 3, which has one row in its γ matrix. No |
| Commodity vertices without 0 years (Article 325p(2); decision O6) | Different: a 0-year vertex. No effect: my rows have no 0-year tenor | Not compared: one spot column | Different: a 0-year vertex. Configurable (`DeltaTenors`); no effect |
| FX risk weight 15%, γ 60%, curvature divisor 1.5 (Articles 325av(1), 325aw and 325q(5) and (6)) | Equal (3) | Equal (3) | Different: no curvature divisor. No |
| FX ERM II weight, DKK 2.25% (Article 325av(2) and (3)) | Absent: 15%. No | Equal; BGN and HRK at 5% too. Configurable (`fx_special_delta_weights_full`) | Equal; BGN at 5% too. Configurable (`ERMIICcys`) |
| FX √2, the 202 pairs (Article 325av(4); Delegated Regulation (EU) 2022/2058, Annex II) | Different: a pair is divided when both currencies are in a list of 20, which gives 190 of my pairs; the 12 with BGN, DKK or HRK are not divided. No | Equal on the 19 pairs with the euro, the reporting currency (#488) | Different: as A. The list is configurable (`BaselCcys`), the rule is not |

### Vega and scenarios

| Parameter (my source) | A | B | C |
| --- | --- | --- | --- |
| Vega risk weights: 100%, and 77.78% for equity large cap and indices (Article 325ax(2), Table 1) | Equal (10; the liquidity horizon formula) | Equal (10; the same formula) | Equal (10) |
| Option maturity correlation, α 1% (Article 325ay(1) and (2)) | Equal | Equal | Equal (α and the 10 pairs) |
| High and low scenarios, 125% and 75% (Article 325h(2)) | Equal (2) | Equal (2) | Equal (2; in its code) |

### DRC, RRAO and multipliers

| Parameter (my source) | A | B | C |
| --- | --- | --- | --- |
| DRC weights by credit quality step, unrated, defaulted (Article 325y(1), Table 2) | Equal (8) but step 1: it has AA at 2%, where the CRR puts AA in step 1 at 0.5%. By the adapter, which maps step 1 to AAA | Equal (8) | Equal (8) |
| DRC weight 0% (Article 325y(2)) | Equal, through its zero-weight flag | Equal in effect: a rating it does not know weighs 0 (#488) | Equal |
| LGD: equity and non-senior 100%, senior 75%, covered 25% (Article 325w(3) and (6)) | Equal (4) | Absent: it takes the gross JTD. By the adapter, with my LGD | Equal in its configuration, but unused: it takes the gross JTD. By the adapter |
| DRC maturity floor 3 months, cap 1 year (Article 325x(2) and (3)) | Equal | Absent. By the adapter (#488) | Equal; in its code |
| RRAO weights 1.0% and 0.1% (Article 325u(3)) | Equal (7) | Equal (7) | Equal (7) |
| RRAO multiplier 0 for five categories (Delegated Regulation (EU) 2026/1221, Article 495p; Article 325u(4a)) | Equal in effect: its exemption flag per position. At run time | Absent. By the adapter: it leaves those positions out | Absent. By the adapter |
| SBM multiplier 0.9 and bank multiplier 1 (Delegated Regulation (EU) 2026/1221, Articles 495s(1) and 495v) | Equal (2) | Absent. The comparison uses my total without multipliers | Absent. As B |

## ⚙️ What a run can neutralize

- **A**: nothing in CSR: its 18, 16 and 16 buckets are the MAR structure, so
  the adapter leaves those rows out, as it does today. ERM II and one
  inflation factor per currency would need code; the inflation one can be
  done by the adapter. The rest is equal.
- **B**: by configuration, the CSR bucket 9 weights, the index name
  correlation, every γ of CSR (its own γ matrix is not symmetric for six pairs,
  and its charge uses the mean), the ACTP basis correlation, the non-ACTP
  correlations and the ERM II lists. The adapter's `--diagnostic` already
  passes my CSR γ and the ACTP basis. Not by configuration: buckets 10A and
  3a, which it does not have, the EU ETS divisor, its other-sector buckets and
  bucket 25 of the non-ACTP securitization. One caution: version 0.7.0 reads
  the override of its CRR2 CSR weights under one key for both the
  non-securitization and the ACTP tables.
- **C**: by configuration, the γ of buckets 1 and 19, the ERM II list and the
  commodity vertices. Not by configuration: the FX curvature divisor, the EU
  ETS divisor and the √2 rule by pair. Its inflation factor per curve can be
  handled by the adapter.

## ✅ Outcome

- No value of mine differs from the CRR text; no issue is opened for a
  parameter of mine. The one difference that is a reading is the γ between
  bucket 1 and the index buckets, my decision O3.
- No value of mine is changed to match an external one.
- In #650 to #656, a value listed here as different is a Parameters
  difference. The other rows keep the classes of the
  [benchmark](../benchmark.md): a treatment an implementation does not have
  (the FX curvature divisor of C, the EU ETS divisor, the RRAO and SBM
  multipliers, buckets 3a and 3b as separate buckets) is Scope; the γ between
  bucket 1 and the index buckets is my Interpretation (decision O3); a rule
  that departs from the text, as B's other-sector buckets and its bucket 25,
  keeps the class #488 gave it.
- Where a parameter difference is configurable, a run can pass my value and
  look past it; the adapters do it in a separate pull request, as #647 says.
