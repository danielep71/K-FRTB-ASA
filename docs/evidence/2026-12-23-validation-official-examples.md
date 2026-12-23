# 🏛️ Official examples and EBA benchmarking portfolios — December 23, 2026

This is the record of issue #657. I looked for official material that can tie
a result of the workbook to the regulator rather than to another
implementation. I read the reuse terms of each source and ran the usable one,
the SBM validation portfolios of the EBA benchmarking ITS, through the
workbook. Then I compared each result with the distribution of the banks'
results that the EBA published for the 2025 exercise.

A benchmarking distribution is what a few banks submitted. It is not a
regulatory expected value, so no status below is a pass. A result at the
median agrees with the banks' central value at the published rounding; a
result off the median is investigated, not a failure in itself.

| | |
| --- | --- |
| Usable source | Annex X of the EBA ITS on supervisory benchmarking, "SBM Validation Portfolios": 536 instrument rows given as sensitivities and curvature risk positions, with their risk factor and bucket, and 387 portfolios built from them |
| Results compared | EBA/REP/2026/14 (June 2026), section 2.7 and its appendix: the distribution of the SBM own funds requirement per portfolio, risk class and component, high correlation scenario, from the 10 institutions that submitted these portfolios in the 2025 exercise |
| Tool | `tools/eba_validation_portfolios.py` reads local copies of the annex and of the report, translates every portfolio into the input sheets, runs it and writes the comparison; its offline tests use synthetic data in the same layout |
| Run | The reference of the delivered template and the VBA engine in LibreOffice, at `release/v0.5.0` `922addf`; the engine agrees with the reference on all 397 results |
| Result | 397 portfolio results: 363 at the median, 12 between the quartiles, 6 within the range, 12 incomplete (FX only), 4 not published, with the Bulgarian lev at its weight at the date of the exercise. No result is outside the published range |

## 📚 The candidate sources

Read on 2026-12-23.

| Source | Version | What it publishes | Reuse terms | Decision |
| --- | --- | --- | --- | --- |
| CRR (Regulation (EU) No 575/2013 as amended), Delegated Regulations (EU) 2022/2058 and 2026/1221 | In force on 2026-12-23 | The rules and parameters; no numeric worked example of the sensitivities-based method, the DRC or the RRAO | EU legal acts, free reuse | Not usable: nothing to run. The parameters are already checked against them (#647, `tests/regulatory_defaults.py`) |
| Basel Framework, MAR20 to MAR23 and their FAQs | As published by the BIS | The rules; no numeric worked example with inputs and results | BIS terms | Not usable: nothing to run |
| EBA ITS on supervisory benchmarking, Annex X, SBM validation portfolios | For the 2025 exercise (ITS package of August 2024) and for the 2026 exercise (amending ITS, EBA/ITS/2025/07, package of August 2025) | Instruments as sensitivities and curvature risk positions with risk factor, bucket and identifiers; portfolios as lists of instruments | EBA legal notice: "Reproduction of all EBA material on this site is authorised, provided the source is acknowledged, save where otherwise stated." | **Usable as inputs.** The translation needs no pricing |
| EBA ITS on supervisory benchmarking, Annex V, instructions, section 7 | For the 2026 exercise | The assumptions of Annex X: the amounts are in the reporting currency; a curvature instrument has its upward and downward positions in two rows under one instrument number | As above | Used for the translation |
| EBA ITS on supervisory benchmarking, the market risk instruments and hypothetical portfolios of Annex V | 2025 and 2026 exercises | Instruments defined by their terms (bonds, swaps, options) | As above | Not usable: they need pricing, which #657 excludes |
| EBA/REP/2026/14, Results from the 2025 Market Risk Benchmarking Exercise, Part 2, FRTB ASA | June 2026 | For each validation portfolio, risk class and component: minimum, maximum, average, deviations, number of banks and the 5th to 95th percentiles, at the high correlation scenario only | EBA legal notice, as above | **Usable as a range**, never as an expected value |
| EBA report on the same exercise for the internal model approach | June 2026 | Results of the internal models | EBA legal notice | Not applicable: the workbook is the alternative standardized approach |
| EBA consultation paper on the ITS for the 2027 market risk exercise | July 2026, a draft | Proposed changes to the templates | EBA legal notice | Not used: a draft, with no results |
| Worked examples of a commercial implementation (#466) | — | A portfolio and its results | — | Not usable: the inputs are not published in full (#466) |

The documents are at these addresses:

- [the ITS package page](https://www.eba.europa.eu/activities/single-rulebook/regulatory-activities/supervisory-benchmarking-exercises/its-package-benchmarking-exercises),
  with [Annex X for 2025](https://www.eba.europa.eu/sites/default/files/2024-08/6e884e3f-8c36-4e0a-8fc3-3ce9f43ed852/%28Annex%205_ITS_2025%29_rep_Annex_10.xlsx)
  and [Annex X for 2026](https://www.eba.europa.eu/sites/default/files/2025-08/8463e62a-c2aa-496d-915d-968c2d6fe5f3/Annex%205_ITS_2026_rep_Annex%2010.xlsx);
- [the ASA report](https://www.eba.europa.eu/sites/default/files/2026-06/15f27c99-5c42-429b-bbac-d64cce671672/EBA%20Report%20results%20from%20the%202025%20Market%20Risk%20Benchmarking%20Exercise%20-%20ASA.pdf);
- [the legal notice](https://www.eba.europa.eu/find-out-about-us/legal-notice).

The files I read have these SHA-256 hashes:

| File | SHA-256 |
| --- | --- |
| Annex X, 2025 exercise | `c6c267e5e29bb4e95e1f3ae67a85e5500d744a4a1d114676bf7283ab0588f495` |
| Annex X, 2026 exercise | `1a5097bdbeb2f3c9556b357fa054b76ce7889219ce057cc781fef34d997b37e4` |
| EBA/REP/2026/14 | `8bb96a31214a2848f186a08c59480e933bdf813562f80c1939ac306d09935924` |

### What is committed

The terms allow reproduction with the source acknowledged, but I commit none
of the EBA data: no instrument, portfolio, translated input or distribution.
The tool reads local copies and knows the annex files by their hashes, and
its tests use synthetic data of mine. This record quotes a published figure
only where a finding needs it, with the source. Then the repository does not
carry a second copy of material whose authoritative version is the EBA's.

## 🔁 The translation

The annex is a table of risk factors in the EBA's naming; the translation
writes the input sheets of the workbook:

| Annex | Input row |
| --- | --- |
| Risk classes `GIRR`, `CSR_NON_SEC`, `EQ`, `CM`, `FX` | `GIRR`, `CSR_NS`, `EQ`, `COM`, `FX` |
| `GIRR_D_<tenor>` with the curve in the identifier | `In_Delta`, sub-type `YIELD`, qualifier the curve |
| `GIRR_D_INF`, `GIRR_D_CRO_<ccy>` | sub-type `INFLATION` (qualifier the index), `XCCY` (qualifier the other currency) |
| `GIRR_V_<option>_<underlying>`, `_INF`, `_CRO_<ccy>` | `In_Vega`, with the two maturities, or the inflation and basis forms |
| `CSR_NON_SEC_D_<tenor>_CDS` or `_DEBT` | sub-type `CDS` or `BOND`; bucket 10 with credit quality step 1 is `10A`, steps 2 and 3 are `10B` |
| `EQ_D_SPOT`, `EQ_D_REPO`, `CM_D_<tenor>` with the delivery location | `SPOT`, `REPO`; the commodity, its location and tenor |
| `FX_D` with the currency as bucket | `FX`, bucket and qualifier the currency |
| `FX_V_<tenor>` with a pair as bucket | `FX` vega of the currency of the pair that is not the reporting currency; a pair without the reporting currency is left out |
| `..._CU` and `..._CD` rows of one instrument | one `In_Curvature` row with both positions |

A portfolio of component `ALL` is run once and read for delta, vega and
curvature. Every row left out is listed with the reason in `left_out.csv`.

## 📊 Results

Statuses by risk class, with the Bulgarian lev at 5% against the euro
(`--fx-rw-pair BGN=0.05`, the first finding below); as delivered, the two FX
results with the lev are within the range instead of at the median.

| Risk class | At the median | Between the quartiles | Within the range | Incomplete | Not published |
| --- | --- | --- | --- | --- | --- |
| GIRR | 56 | 2 | 0 | 0 | 1 |
| CSR non-securitization | 96 | 8 | 6 | 0 | 0 |
| Equity | 116 | 0 | 0 | 0 | 3 |
| Commodity | 81 | 2 | 0 | 0 | 0 |
| FX | 14 | 0 | 0 | 12 | 0 |
| **Total** | **363** | **12** | **6** | **12** | **4** |

The four not published are three results of one equity portfolio and the
curvature of one GIRR portfolio, which the report does not list. The 2025
annex gives the same results but for one FX portfolio, which names an
instrument the annex does not define; the 2026 annex drops it.

### Findings

1. **The Bulgarian lev is an ERM II currency at the date of the exercise.**
   A delta of 1,000 on the lev alone gives 150 in the workbook and a median
   of 50 in the report: the weight of an ERM II currency against the euro,
   15% divided by 3 (CRR Article 325av(2)). Bulgaria adopted the euro on
   January 1, 2026, and the workbook delivers the Danish krone as the only
   ERM II currency (decision O8 of [CRR3 differences](../crr3-differences.md#open-points)).
   The weight is a row of `FX_RW_PAIRS`, so a run at the date of the exercise
   is a parameter, not a change; with it, both lev portfolios are at the
   median.
2. **FX vega of a pair without the reporting currency.** The annex gives
   vega positions on CHF/VND and AUD/JPY options. CRR Article 325q(2) takes
   the implied volatility of options on a currency pair as the risk factor;
   the workbook takes one FX vega risk factor per currency against the
   reporting currency. These rows are left out, so four FX vega results are
   incomplete, and so is the portfolio of every FX instrument, with finding 3.
   The workbook cannot express them today.
3. **FX curvature with the euro as bucket.** Six FX curvature results hold
   curvature positions with the euro as bucket. The workbook rejects an FX
   risk factor in the reporting currency, while the banks report a non-zero
   requirement: for the portfolio that holds the euro alone, the median is the
   upward position. With the ITS assumption that every amount is in the
   reporting currency, I see no risk factor there, so these results stay
   incomplete; I record the difference without changing the input rule.
4. **Credit spread risk.** Fourteen CSR results are off the median: three
   delta results of portfolios across named buckets, the other-sector bucket
   18 and the index buckets 19 and 20, five vega and six curvature results.
   Seven of them equal a published percentile (six the 25th, one the 75th),
   so some of the banks get my value. Changing the rating factor of decision O3 for the
   index buckets reproduces none of the medians. Two benchmark
   implementations also differ from me on CSR correlations
   ([parameters](2026-12-23-benchmark-parameters.md)), so these portfolios
   go to the analytical calculations of #650 rather than to a change here.
5. **GIRR.** Two GIRR delta results on the same instruments equal the 25th
   percentile. The instruments mix two curves, inflation, cross-currency
   bases, the euro and the Danish krone. Without the ERM II correlation of
   80% the result comes within 2 of the lower median but not to it, so the
   cause is open.
6. **Commodity curvature.** Two commodity curvature results on the same
   instruments equal the 25th percentile.
7. **FX curvature divisor.** The four FX curvature results that are complete
   agree with the banks with the divisor of CRR Article 325q(5) off, as
   delivered.

None of these findings changes a rule of the workbook. Finding 2 is a
limitation of the FX vega input; I keep it in this record, not in the code.

## 🧭 Coverage

The source "Official examples and EBA portfolios" of the
[validation coverage matrix](../validation-coverage.md) now has this record.
A requirement is partly covered when at least one portfolio result that
exercises it is at the median; the cell gives how many of them are. Nothing
is shown as covered, since a distribution is a range. The validation
portfolios hold no securitization, correlation trading, DRC or RRAO, report
no total and publish the high correlation scenario only, so those rows stay
not covered.

## 🖥️ The VBA engine

I ran the 387 portfolios through the VBA engine in LibreOffice with `--vba`,
as delivered (without the weight of the lev), on `922addf` with this tool.
The engine and the reference give the same capital, within 10⁻⁶ relative,
for all 397 results: `run.json` lists no disagreement. The statuses above
therefore hold for the engine as well as for the reference.
