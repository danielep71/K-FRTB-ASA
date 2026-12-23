# 🧭 Qualification of an AGPL-licensed Python implementation — December 23, 2026

This is the record of issue #646. It decides whether a third FRTB SA
implementation, written by other people, can serve as an independent
[benchmark](../benchmark.md) of the CRR3 profile, on which provisions and under
which licensing conditions. I read its source code and ran its own tests. I
did not write an adapter (#648), reconcile its parameters with the CRR3 (#647)
or run the benchmark case. In the [validation coverage matrix](../validation-coverage.md)
it is implementation C.

| | |
| --- | --- |
| Implementation | Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1` of February 1, 2026, the head of its default branch on December 23, 2026; no release and no tag |
| Its environment | Python 3.13.18 with its own pins (numpy 2.1.3, pandas 2.2.3, openpyxl 3.1.5), in its own virtual environment outside this repository; not a dependency of this repository, and none of its code, configuration or data is copied here |
| Its own tests | Its unit-test script: all 22,799 tests passed in 9 min 40 s. Its configuration converter test: fails (below) |
| Independence | No shared code, data or authorship with implementation A (#445) or implementation B (#446), nor with this repository (below) |
| Decision | **Go**, on the overlap below, as an external tool in its own environment. Its results are evidence only after the parameter reconciliation of #647 |

## 🔍 How I read it

I read the calculators, the configuration layer, the EU configuration, the
input-format documentation and the unit tests at the pinned commit, and ran
the commands below. Every capability in this record points to the file and
function that implements it. What only its documentation says is marked
unverified.

```bash
git clone <its repository> FRTB      # the configuration path needs this folder name
git -C FRTB checkout bdce773dc01868f61d8fdd65476c52193a2321e1
python3.13 -m venv venv
venv/bin/pip install -r FRTB/requirements.txt
cd FRTB/Examples && ../../venv/bin/python -I RunUnitTests.py    # All 22799 tests passed
cd .. && ../venv/bin/python -s -E FRTBConfigConverter_test.py    # fails, see below
```

The first review of December 20, 2026 listed seven findings. Six are
confirmed. Two need a correction: the CRR texts it cites are linked from its
README, not from the EU configuration; and the alternative `S_b` exists for
delta and vega, only curvature lacks it.

## 🧮 Capabilities

The calculators register by risk class; each takes the rows of one risk class
and returns the capital of each correlation scenario.

| Area | What the code does | Where |
| --- | --- | --- |
| Risk classes | Delta, vega and curvature of GIRR, CSR non-securitization, CSR securitization not in the ACTP, CSR of the ACTP, equity, commodity and FX | `SA_SBM_Calc.py`: `MS_IR_`, `MS_CR_`, `MS_CS_`, `MS_CC_`, `MS_EQ_`, `MS_CM_`, `MS_FX_SA_SBM_Calc` |
| Weighted sensitivities and `K_b` | `K_b = sqrt(max(WS' ρ WS, 0))` per bucket, after netting the rows of one risk factor | `SA_SBM_Calc.calcDeltaVegaBucket`, `collectRiskFactors` |
| Across buckets | `sqrt(S' γ S + Σ K_b²)`; when that is negative, the alternative `S_b = max(min(S_b, K_b), -K_b)` | `SA_SBM_Calc.calcDeltaVega` |
| Correlation scenarios | Medium; high `min(1.25 x, 1)`; low `max(2 x - 1, 0.75 x)`, on ρ and γ | `SA_SBM_Calc.scaleCorrelation` |
| Other-sector buckets | `K_b = Σ |WS|`. CSR non-securitization, the ACTP and equity keep it inside the square root with γ = 0; the securitizations not in the ACTP add it outside the square root | `calcDeltaVegaOtherBucket`; `MS_CS_SA_SBM_Calc.calcDeltaVega`; the γ tables of the EU configuration |
| Curvature | Takes CVR+ and CVR- as inputs. `K_b` per side with ψ, the larger side kept (the larger `S_b` on a tie), ρ and γ squared before the scenario; across buckets `sqrt(max(S' (ψ γ²) S + Σ K_b², 0))`, with no alternative `S_b` | `calcCurvatureBucket`, `calcCurvatureOtherBucket`, `calcCurvature` |
| FX curvature divisor | None: no 1.5 divisor, for any FX option | `MS_FX_SA_SBM_Calc` has no curvature override |
| GIRR | Tenor, inflation and cross-currency basis weights; `/√2` for the listed currencies and the reporting currency, all three curve types; γ 80% between EUR and an ERM II currency (EU only) | `MS_IR_SA_SBM_Calc.getRiskWeights`, `getRho`, `getGamma` |
| FX | 15%; `/√2` when the currency is in a list of 20 currencies, not by pair; EU: the ERM II weight of the currency when below its band, else 15% / 3, and 15% / 2 for a currency pegged to the euro | `MS_FX_SA_SBM_Calc.getRiskWeights` |
| Vega | Weights from the liquidity horizon, `min(σ √LH / √10, 1)` with σ = 55%; option-maturity correlations, times the underlying-maturity correlation for GIRR | `FRTBConfig._computeVegaRiskWeights`, `_computeRho` |
| DRC non-securitization | Takes the gross JTD as input. Maturity scaling `min(max(days / 365, 0.25), 1)` from a maturity date; netting by obligor through the seniorities `EQUITY` < `NON-SENIOR` < `SENIOR` < `COVERED`, a short offsetting a long of the same or higher seniority; weights by credit quality; `max(WtS_long − HBR × |WtS_short|, 0)` per bucket, summed | `SA_DRC_Calc.scaleMaturities`, `MD_CR_SA_DRC._netByObligor`, `applyRiskWeights`, `calcBucketDRC`, `aggregateDRC` |
| DRC securitization not in the ACTP | Risk weight given in the input row; maturity scaling only when a maturity date is given; netting by tranche; the bucket charge floored at zero, summed | `MD_CS_SA_DRC` |
| DRC of the ACTP | HBR over the whole portfolio; per bucket `max(x, 0) + 0.5 min(x, 0)`, summed. The total has no floor at zero | `MD_CC_SA_DRC.aggregateDRC` |
| RRAO | Exotic 1%, other 0.1% of the notional; a row with an exemption class is left out (CRR Article 325u(4)) | `SA_RRAO_Calc.MR_RR_SA_RRAO.prepareData`, `applyRiskWeights` |
| Total | None: no sum of SBM, DRC and RRAO, and no largest-scenario selection across risk classes. Its test script sums risk classes per test only | `FRTBCalculator.py`; `Examples/RunUnitTests.py` |
| Also present, out of scope | SA-CVA and BA-CVA; a CRIF converter; an SQLite and JSON form of its input format | `BA_CVA_Calc.py`, `CS_*` classes, `CRIF.py`, `FNetF*.py` |

The LGD values of the EU configuration (`MD_CR`) are not read by any
calculator: the gross JTD must already include them.

## ⚙️ Configurations

Its configurations are one file per jurisdiction, in JSON with an Excel twin:
BCBS, EU-EBA, UK-PRA, SG-MAS and SA-SARB. `FRTBConfig.readConfig` loads them
from `<parent of the code>/FRTB/Configs`, so the checkout must sit in a folder
named `FRTB`.

**Configurable** (a value in the file): risk weights by bucket, tenor or
credit quality; the GIRR and FX lists of currencies for `/√2`; the ERM II
currencies with their weights and band; the pegged currencies; ρ and γ
tables or scalars, including the GIRR tenor θ and the vega α; the
other-sector bucket of each class; the index buckets; σ and the liquidity
horizons of vega; the DRC weights by credit quality; the RRAO weights; the
reporting currency.

**Hard-coded**: the scenario formulas; squaring ρ and γ for curvature; the
DRC maturity floor of 0.25, cap of 1 and the 365-day year; the seniority
order of the netting; the 0.5 factor of the ACTP; the other-sector
treatment of each class; the ERM II rule (`ERMIIBand`, then 15% / 3); the
absence of any multiplier.

The **EU configuration** has, from its file: the 20 CSR buckets with 10a and
10b as sub-buckets of bucket 10 (1.5% and 2.5%, one `K_b`); the commodity
buckets 3a (40%) and 3b (60%) next to bucket 3; the ERM II currencies DKK
(2.25%) and BGN (15%, so 5%); the DRC weights of CQS 1 to 6, unrated,
defaulted and a 0% class; the 25 securitization buckets with bucket 25 as
other sector. Its README links the consolidated CRR of July 9, 2024 and the
Council compromise text of the CRR3 (document 15883/23); the file itself
cites neither. Its ERM II list predates the euro changeover of Bulgaria on
January 1, 2026, and its list of pegged currencies holds a placeholder, not
a currency. Whether each value equals the CRR3 is the work of #647.

## 📜 Transitional rules of Delegated Regulation (EU) 2026/1221

| Rule | Coverage | From the code |
| --- | --- | --- |
| SBM multiplier, Article 495s | Not covered | No multiplier in any calculator; the only multiplier in the configuration is SA-CVA's |
| RRAO multipliers, including the zero multiplier, Article 495p | Not covered | `MR_RR_SA_RRAO` applies the two weights; only the exemption of Article 325u(4) is read |
| EU ETS tenor correlation, Article 495r | Not covered | `MS_CM_SA_SBM_Calc.getRho` uses one tenor correlation, 99%, for every bucket, 3a included |
| Optional reliefs (Articles 495o, 495q, 495t to 495v) | Not covered | No switch or parameter for any of them |

## 🧪 Its own tests

- **What they check:** 22,799 test portfolios of one or a few rows, each
  with the expected capital per scenario, `S_b`, the alternative `S_b` and
  their sums, for every SBM, DRC and RRAO class and the CVA classes. Its
  script compares within 0.01, and the alternative `S_b` exactly.
- **Against what:** the BCBS configuration only (`Regulator` `BCBS`,
  reporting currency USD). Its README says that the workbook "was
  generated using the same calculators". They are regression tests, not
  independent evidence, and they test no EU parameter.
- **Result:** all 22,799 passed. Its configuration converter test fails on
  its own Excel round trip of the BCBS file (`DeltaTenorRho`: 11 values
  for 10 tenors); the loader reads the JSON first, so the calculators are
  not affected.

## 🔗 Independence

| Check | Implementation A (MIT) | Implementation B (GPL v3) | This repository |
| --- | --- | --- | --- |
| Authors | One author, not among its authors | One author, not among its authors | — |
| Identical files (SHA-256 of code, data and configuration) | None | None | — |
| Shared code lines (30 characters or more, license text, imports and comments left out) | 0 of its 2,833 | 0 | 3, all generic `isinstance` guards |
| References to the other projects | None either way | None either way | None |
| Structure | A package with a schema, an engine and a parameter module, three CSV inputs | A Rust engine over a single risk table | — |

I compared implementation A at the commit of #445 and #488 and
implementation B's source distribution 0.7.0. Its authorship is three Git
identities over 60 commits, from October 23, 2024 to February 1, 2026, one of
them the company named in its copyright notices.

## 🛠️ Activity and maintenance

60 commits from October 2024 to February 2026, the last on February 1, 2026,
with no commit since; no release and no tag. Its public tracker, read
without signing in, lists no issue and no open pull request, and 10 closed
pull requests. So no open defect is reported in the overlap; the departures I found by reading are
listed under Risks.

## ⚖️ Licensing

The project is under the GNU AGPL v3 or later, and every code, configuration
and test file carries its notice.

- **I may:** clone it and run it unmodified in its own environment, outside
  this repository, as I did here. Running it privately, without conveying it
  or offering a modified version over a network, puts no obligation on this
  repository.
- **May enter this repository:** my own adapter, written from its documented
  input format and from reading its interfaces, without its code; the case
  I give it; the numbers it returns on my case and my comparison of them;
  this record. Its output on my input is not a copy of its code.
- **May not enter this repository:** its code, in whole or adapted; its
  configuration files, as files or as copied tables; its unit-test workbook
  and the expected results in it; its documentation text. A parameter I need
  comes from the regulation, as for the other implementations.
- **Needs a further decision, in #648:** whether the adapter imports its
  modules or drives it only through files and its own scripts. Importing
  is what the adapter of implementation B does with that engine, and the
  adapter is never conveyed with the implementation; driving it through
  files keeps the two apart without that question. Its name and address
  stay out of every published record.

## ✅ Decision

**Go.** It is independent of both implementations and of this repository,
and it covers provisions that neither covers today. It is usable, after
#647, on this overlap:

- SBM delta and vega of the seven risk classes under its EU configuration,
  with the 20 CSR buckets, 10a and 10b, and the commodity buckets 3a and 3b;
- the other-sector buckets of CSR, the securitizations not in the ACTP
  (bucket 25, outside the square root), the ACTP and equity;
- curvature, given the CVR of the case, except for an FX option with the
  divisor of Article 325q(5) and (6);
- DRC non-securitization, given the gross JTD the adapter computes from the
  case and a maturity date, as for implementation B;
- DRC securitization not in the ACTP, given the weight of the case;
- DRC of the ACTP per bucket, and its total where it is not negative;
- RRAO before its multipliers, with the exemptions.

It is not usable for: the transitional rules of Delegated Regulation (EU)
2026/1221; the FX curvature divisor; the total; the FX `/√2` of the 202 pairs
of Delegated Regulation (EU) 2022/2058, since it lists currencies; a pegged
currency; the ERM II weight of the Bulgarian lev.

## ⚠️ Risks

- **Parameters:** its EU file is a reading of the CRR3 text before
  publication, with no transitional rule. Every value is to be reconciled in
  #647 before a difference can be classified.
- **Inputs that fail silently:** its documentation names curve types
  `Inflation` and `XCcyBasis` and a seniority `SUBORDINATED`; the code
  accepts `INFL`, `XCCY` and `EQUITY` / `NON-SENIOR` / `SENIOR` / `COVERED`.
  A row with another value gets no weight or drops out of the netting
  without an error, so the adapter must write exactly the accepted values
  and check the row counts it gets back.
- **Departures to classify in a run:** no floor at zero on the ACTP total;
  maturities in days over 365; no FX curvature divisor; FX `/√2` by
  currency.
- **Maintenance:** no release and no commit since February 2026, so I pin
  the commit. Its own tests only regress against itself.
