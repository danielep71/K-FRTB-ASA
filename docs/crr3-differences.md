# 🇪🇺 CRR3 differences

This register lists, provision by provision, where the EU CRR3 profile
differs from Basel MAR21-MAR23, on my v1.0 scope: GIRR, CSR
non-securitization, equity, commodity and FX; delta, vega and curvature; the
non-securitization DRC; and the RRAO (#472, steps 1 and 2). The securitizations
joined the scope in #537, and each step adds its area: CSR securitization not
in the ACTP (#538) and in the ACTP (#539), and the default risk of
securitizations (#540). Before #472 the
engine followed Basel MAR21-MAR23 (the parameter sheets `P_*`, the settings
on `Control` and the methodology of the tag `basel-mar-final`), and the
column "Engine before #472" describes that engine. Every difference is now
implemented or recorded as not applicable: [Progress](#progress) lists the
areas, and the engine, its parameters and the documents cite the CRR
articles.

## Sources and version

- The CRR, Part Three, Title IV, Chapter 1a (Articles 325c to 325ay), read
  in the consolidated text of
  [January 1, 2027](https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX:02013R0575-20270101).
  That date is the day the market risk rules apply (Article 520a). The text
  includes every amendment up to Regulation (EU) 2024/1623, among them the
  calibration of Delegated Regulation (EU) 2021/424.
- Delegated Regulation (EU) 2022/2058, Annexes I and II and Article 7: the
  most liquid currencies, the most liquid currency pairs, and large and
  small market capitalization.
- Delegated Regulation (EU) 2026/1221, Articles 495o to 495v: the
  transitional rules from January 1, 2027 to December 31, 2029.
- For the engine before #472: MAR21-MAR23 as the parameter sheets of the tag
  `basel-mar-final` cite them, checked against the BIS text in force.

I retrieved the texts on December 12, 2026. The register of the acts, with
their dates, is in [scope](SCOPE.md#crr3-sources). A consolidated text has no
legal effect, so each implementation step cites the article.

## Classes

| Class | Meaning |
| --- | --- |
| Parameter | A value or a list on a parameter sheet changes; the engine code does not. |
| Rule | The engine and the reference (`tests/frtb_reference.py`) change. |
| Discretion | A choice the CRR leaves to the institution, often subject to permission; it becomes a setting or an input choice. |
| Input | The CRR changes how a position is assigned or prepared before it reaches the workbook; the engine does not change. |
| Not applicable | Outside my v1.0 scope or outside the workbook's calculation. |

## Progress

#472 step 3 moved one area per pull request, with its parameters, the VBA
engine, the reference, the expected values and the documents. A last pull
request moved the remaining citations of the code, the workbook and the
documents from the MAR paragraphs to the CRR articles, with no change of
behavior; a MAR paragraph stays where a reading comes from a Basel FAQ.

| Area | IDs | Status |
| --- | --- | --- |
| CSR securitization not in the ACTP | S1-S2 | Implemented in #538, all as parameters and inputs on `P_CSR_SEC`: `CSR_SEC_NCTP_BUCKETS` holds the 25 buckets and risk weights of Table 7, `CSR_SEC_NCTP_PARAMS` the correlations and `OTHER_ADDED`, which adds bucket 25 outside the square root. S1 stays an input. |
| CSR securitization in the ACTP | T1-T3 | Implemented in #539, all as parameters and inputs on `P_CSR_SEC`: `CSR_SEC_CTP_BUCKETS` holds the 18 buckets and risk weights of Table 6 with a rating group and a sector group each, `CSR_SEC_CTP_PARAMS` the correlations within a bucket and `CSR_SEC_CTP_GAMMA_RATING` the rating factor; the sector factor is `CSR_GAMMA_SECTOR` on `P_CSR`. The bucket stays an input. |
| Default risk, securitization | E1-E3 | Implemented in #540, as parameters and inputs: `DRC_SEC_PARAMS` on `P_DRC` holds `RW_FACTOR` (8%) and `ACTP_NEGATIVE_FACTOR` (0.5), `DRC_SEC_BUCKETS` the 45 buckets of Article 325aa(4). E1 stays an input: the risk weight of the tranche in the non-trading book, per position on `In_DRC_SEC`. E2 is interpretation 9. |
| CSR non-securitization | C1-C6 | Implemented: 20 buckets, the sub-buckets `10A` and `10B` for the two risk weights of bucket 10, γ(rating) of Article 325aj with decision O3 as a parameter matrix by rating group (`CSR_GAMMA_RATING`), so no CRR3 rule is written in the engine code, bucket 18 as the other sector. C3 and C4 stay inputs. |
| GIRR and FX | G1-G4, F1-F3 | Implemented, all as parameters. G1 and F1: the two sqrt(2) settings are on by default, `GIRR_SPECIFIED_CCY` holds Annex I and the ERM II currencies (Article 325bd(5a), decision O8; #685) and `FX_SPECIFIED_PAIRS` the 202 pairs of Annex II; the first-order crosses are a key, `FIRST_ORDER_CROSSES`, off. G2: `GIRR_GAMMA_PAIRS`, a correlation per pair of currencies. G3: `INFLATION_RISK_FACTOR` = `CURRENCY`. G4: `GIRR_XCCY_BASES` (EUR, USD); a row with another basis is rejected and logged. F2 and F3: `FX_RW_PAIRS`, a weight or a divisor per pair; no pair with the permission of F3 is entered. |
| Commodity | M1-M4 | Implemented, all as parameters on `P_COM` and `P_General`. M1 and M2: `COM_BUCKETS` and `COM_GAMMA` hold the buckets by label, with `3A` and `3B`, and decision O5. M3: `COM_TENORS` starts at 0.25 years, and `SPOT_VERTEX` = 0.25 names the vertex of a sensitivity with a tenor of 0 (decision O6); the log records each such row as a warning. `COM_SPOT_TENOR` on `Control`, `CRR` by default, can keep such a sensitivity at 0 instead, as MAR21.13 does (`MAR`, #669). M4: the column `RHO_TENOR_DIVISOR` of `COM_BUCKETS`, 99.1% for `3A` and 100% elsewhere. |
| Vega and curvature | V1 | Implemented as a parameter table: `VEGA_RW` on `P_General` holds the vega risk weight of each risk class and bucket, in place of `RW_SIGMA` and the liquidity horizons of `VEGA_LH`. The vega, curvature and equity parameters, unchanged in value, now cite their CRR articles, and the FX curvature divisors Article 325q(5) and (6). |
| DRC and RRAO | D1-D3, R1-R3 | Implemented, all as parameters on `P_DRC` and `P_RRAO`. D1: `DRC_RW` holds the credit quality steps `CQS1` to `CQS6`, with `UNRATED` and `DEFAULTED`. D2: its row `ZERO_RW`, 0%. D3 stays an input; `EQUITY_ANY_MATURITY`, FALSE, lets a cash equity take the maturity of Article 495q(a) (decision O9). R1 and R2: the column `Multiplier` of `RRAO_RW`, 0 for the categories `REALIZED_VOL`, `BERMUDAN`, `CMS_SPREAD`, `EXOTIC_HEDGE` and `OTHER_HEDGE`; the summary shows the add-on before the multipliers (`RRAO_BEFORE_MULTIPLIER`). R3 stays an input. |
| Aggregation | A1 | Implemented as parameters. A1: `SBM_MULTIPLIER` = 0.9 in the table `AGGREGATION` on `P_General`; the summary shows the SBM before and after it (`SBM`, `SBM_AFTER_MULTIPLIER`). The bank-specific multiplier of Article 495v (decision O9) is the setting `MARKET_RISK_MULTIPLIER` on `Control`, 1 by default, applied to the sum of the three components (`TOTAL_BEFORE_MULTIPLIER`, `TOTAL`). |

## Differences

### GIRR

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| G1 | Specified currencies | The risk weights of the most liquid currencies (EUR, USD, GBP, JPY, AUD, SEK, CAD; 2022/2058 Annex I) and of the institution's domestic currency **shall** be divided by √2, for the yield, inflation and cross-currency basis weights (Article 325ae(3)). | A discretion (`GIRR_SPECIFIED_CCY_DISCRETION`, off by default, MAR21.44 "may"), applied to the same seven currencies and the reporting currency. The CRR adds the ERM II currencies to the same sub-category (Article 325bd(5a)). | Rule |
| G2 | Correlation across buckets | γ = 80% between the euro and a currency of Article 325av(3), that is an ERM II currency with a band narrower than ±15% (Article 325ag(2)); 50% otherwise. | 50% for every pair of currencies (MAR21.50). | Rule |
| G3 | Inflation | One risk factor per currency: all inflation sensitivities in a bucket are offset into a single net sensitivity (Article 325l(5)). | One risk factor per inflation curve, with 99.90% between two curves of a currency (MAR21.47 FAQ1). | Rule |
| G4 | Cross-currency basis | At most two risk factors per currency: basis over the euro and basis over the US dollar; other bases are re-expressed over one of them (Article 325l(6)). | Any qualifier is a separate risk factor, at 0% to every other (MAR21.49). | Rule |

Unchanged: the tenors, the risk weights of Table 3 (Article 325ae(1)), 1.6%
for inflation and cross-currency basis (Article 325ae(2)), θ = 3% and the 40%
floor, 99.90% between curves, 40% between yield and inflation, 0% for
cross-currency basis (Article 325af).

### CSR non-securitization

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| C1 | Buckets | 20 buckets (Article 325ah(1), Table 4). Bucket 1: central governments and central banks of Member States, any credit quality, 0.5%. Buckets 2-10: credit quality steps 1 to 3, with third-country sovereigns, multilateral development banks and international organisations in bucket 2 (0.5%), Member State covered bonds in bucket 9 (1.0%) and third-country covered bonds in bucket 10. Buckets 11-17: steps 4 to 6 and unrated, with covered bonds in the financials bucket 13 (12%). Bucket 18: other sector (12%). Buckets 19-20: indices (1.5%, 5%). | 18 buckets (MAR21.51-53): 1-8 IG, 9-15 HY or unrated, 16 other sector, 17-18 indices. IG covered bonds 2.5%, Member State sovereigns rated HY 2%. | Rule and Parameter |
| C2 | Bucket 10 risk weight | 1.5% for credit quality step 1 and 2.5% for steps 2 to 3, in the same bucket (Table 4). | One risk weight per bucket; the 1.5% of MAR21.53 footnote 17 is not modeled. | Rule |
| C3 | Credit quality | The credit quality step of the standardized approach for credit risk (Article 325ah(1), last subparagraph). | IG or HY/NR. | Input |
| C4 | Unrated covered bonds | May go to bucket 4 when the issuing institution has credit quality step 1 to 3 (Article 325ah(3)). | No such option. | Discretion (input) |
| C5 | Rating correlation across buckets | γ(rating) = 50% between buckets 1-17 of different credit quality categories, with bucket 1 counted as steps 1 to 3; also between index bucket 19 or 20 and a bucket of the other category; 1 for bucket 18 (Article 325aj). | 50% only between two named buckets 1-15 of different rating categories; 1 for the indices and the other sector (MAR21.57). | Rule |
| C6 | Other-sector bucket | Bucket 18: sum of absolute values for delta and vega (Article 325ai(2)), the curvature formula of Article 325g(5). | Bucket 16, same formulas. | Parameter |

Unchanged: the sector correlations of Table 5 (Article 325aj), ρ(name) 35%
for buckets 1-18 and 80% for the indices, ρ(tenor) 65%, ρ(basis) 99.90%
(Article 325ai), the tenors.

### CSR securitization not in the ACTP

The engine had no securitization before #538: a `CSR_SEC_NCTP` row was
rejected with `SBM-CLASS-NOT-IMPLEMENTED`. The column "Engine before #472"
holds the Basel text instead.

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| S1 | Credit quality of the buckets | Senior with credit quality steps 1 to 10, non-senior with steps 1 to 10, steps 11 to 17 and unrated (Article 325am(1), Table 7); the step is the credit quality category of the External Ratings Based Approach (Article 325am(3)). | Senior investment grade, non-senior investment grade, high yield and non-rated (MAR21.62). | Input |
| S2 | Bucket 25 for vega and curvature | Article 325an(2) gives the sum of absolute values for delta, and Article 325ao(2) adds the requirement of bucket 25 to the risk class requirement; vega and curvature take the delta buckets and correlations (Article 325ay). | MAR21.69 names the delta, vega and curvature formulas within bucket 25; MAR21.71 adds it for delta. | Parameter (`OTHER_ADDED`) |

Unchanged: the 24 sector buckets and bucket 25, the risk weights (Table 7
gives the values of MAR21.64 to MAR21.67), ρ(tranche) 40%, ρ(tenor) 80%,
ρ(basis) 99.90% (Article 325an(1), MAR21.68), γ = 0% (Article 325ao(1),
MAR21.70), the tenors of non-securitizations (Article 325n(5)(a)).

### CSR securitization in the ACTP

The engine had no securitization before #538: a `CSR_SEC_CTP` row was
rejected with `SBM-CLASS-NOT-IMPLEMENTED` until #539. The column "Engine
before #472" holds the Basel text instead.

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| T1 | Buckets and risk weights | 18 buckets by credit quality steps 1 to 10 and 11 to 17 and by sector, with the central governments of Member States in bucket 1 at any credit quality, covered bonds of Member States and of third countries in buckets 9 and 10, and bucket 18 the other sector; risk weights 2% to 16% (Article 325ak, Table 6). Article 325n(2) names the buckets of the non-securitizations for the delta risk factors; I follow Table 6, the table of risk weights. | The 16 buckets of the non-securitizations without the index buckets, investment grade and high yield (MAR21.58 and MAR21.59, Table 6). | Parameter and Input |
| T2 | Rating factor across buckets | Article 325al(2) applies Article 325aj: 50% between two different credit quality categories. I take the categories of Table 6, steps 1 to 10 (buckets 1 to 10) and steps 11 to 17 (buckets 11 to 17), and 100% with bucket 18. | Investment grade and high yield (MAR21.61, MAR21.57). | Parameter (`CSR_SEC_CTP_GAMMA_RATING`) |
| T3 | Name correlation | Article 325al(1) applies Article 325ai, whose 35% is set for buckets 1 to 18 of Table 4; I apply it to the 18 buckets of Table 6, which have no index bucket. | 35% (MAR21.60, MAR21.54). | Parameter (`RHO_NAME`) |

Unchanged: ρ(tenor) 65%, ρ(basis) 99% (Article 325al(1), MAR21.60), the
sector factor of Table 5 (MAR21.57), the other-sector bucket inside the
square root with γ = 0%, the vega risk weight of 100% (Article 325ax(2)), no
vega for a tranche without an implied volatility (Article 325s, MAR21.26),
and the tenors of non-securitizations (Article 325n(5)(a)).

### Equity

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| E1 | Repo correlation in the index buckets | Between two repo sensitivities in a bucket, the correlations of Article 325aq(2) points (a) to (d) apply; point (e), the 80% of buckets 12 and 13, is not referenced (Article 325aq(3)). | 80% in buckets 12 and 13 (MAR21.78(3) refers to (a) to (e)). | Decided (O4): unchanged at 80% |
| E2 | Bucket assignment | Large market capitalization means above EUR 1.75 billion or a member of a main index (2022/2058 Article 7); emerging and advanced economies follow Delegated Regulation (EU) 2022/1622. | Not specified. | Input |

Unchanged: the 13 buckets, the spot and repo risk weights (Article 325ap
Table 8), the correlations (Articles 325aq and 325ar).

### Commodity

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| M1 | Buckets | Bucket 3 is electricity (60%); EU ETS carbon trading is bucket 3a (40%) and non-EU ETS carbon trading bucket 3b (60%) (Article 325as, Table 9). | Bucket 3, electricity and carbon trading, 60% (MAR21.82). | Rule and Parameter |
| M2 | Correlations of 3a and 3b | Table 10 (Article 325at(3)) keeps a single row for bucket 3, "electricity and carbon trading", 40%; Article 325au sets γ by bucket number. | n/a | Parameter (decided in O5) |
| M3 | Delta tenors | 0.25 to 30 years (Article 325p(2)); there is no 0-year vertex. | 0 to 30 years (MAR21.13). | Rule |
| M4 | EU ETS tenor correlation | Until December 31, 2029, the tenor correlation (99%) is divided by 99.1% for EU ETS carbon trading delta risk (Delegated Regulation (EU) 2026/1221, Article 495r, mandatory). | 99% for every bucket. | Rule |

Unchanged: the other risk weights, ρ(commodity) for the other buckets,
ρ(basis) 99.90%, γ 20% and 0% for bucket 11.

### FX

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| F1 | Specified pairs | The risk weight of the most liquid currency pairs **shall** be divided by √2 (Article 325av(4)). The pairs are the 202 pairs listed in 2022/2058 Annex II, among 23 currencies; there is no first-order cross rule. With EUR as the reporting currency the qualifying currencies are the same 19 as today; with another reporting currency they differ. | A discretion (`FX_SPECIFIED_PAIR_DISCRETION`, off by default, MAR21.88 "may"): 23 listed pairs and their first-order crosses. | Rule and Parameter |
| F2 | ERM II currencies | Against the euro, 15% / 3 = 5%, or the narrower agreed fluctuation band where there is one (Article 325av(2) and (3)). | 15%. | Rule and Parameter |
| F3 | Constant euro pegs | With permission, 15% / 2 for a euro pair with a constant rate and zero bid/ask spread over three years (Article 325av(5)). | No such option. | Discretion |

Unchanged: 15% (Article 325av(1)), γ 60% (Article 325aw), the FX curvature
divisor of 1.5 (Article 325q(5), a discretion) and its general form with
permission (Article 325q(6)), both settings.

`CURRENCY_MAP` on `P_General` reads an offshore code, such as `CNH`, as its
currency, `CNY`, in GIRR and FX (#640). It is no CRR3 change: MAR21.14(4)
asks no distinction between the onshore and offshore variants of a currency
for the FX risk factors, while MAR21.8(1)(c) keeps an onshore and an offshore
curve apart in GIRR, which the curve of a GIRR row does. `OFFSHORE_CCY_MAP` on
`Control`, `TRUE` by default, can turn the currency rows of the map off, so an
offshore code is a currency of its own (#669).

### Vega and curvature

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| V1 | Vega risk weights | A table: 100% for every risk class, 77.78% for equity large cap and indices (Article 325ax(2)). There is no liquidity horizon formula. | min(55% × √(LH / 10), 100%) with liquidity horizons (MAR21.92): 77.7817% for equity large cap and indices, a relative difference of 2.2 × 10⁻⁵ from the table. | Parameter |

Unchanged: the vega maturities, α = 1% and the maturity correlations, the
use of the delta correlations (Article 325ay(1)-(3)), no diversification
between delta and vega (Article 325ay(4)); the curvature risk weights, the
squared correlations and the other-sector formula (Articles 325g, 325ax(5)
and (6), 325ay(5)).

### Aggregation

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| A1 | Phase-in multiplier | Until December 31, 2029, the result of the sensitivities-based method (Article 325h(4)) is multiplied by 0.9 (Delegated Regulation (EU) 2026/1221, Article 495s(1), mandatory). | No multiplier. | Rule |

Unchanged: the three correlation scenarios (Article 325h(2)), the
alternative specification of S_b (Article 325f(8)), the total as SBM plus
DRC plus RRAO (Article 325c(2)).

### Default risk, non-securitization

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| D1 | Risk weights | By credit quality step (Article 325y(1), Table 2): step 1 0.5%, step 2 3%, step 3 6%, step 4 15%, step 5 30%, step 6 50%, unrated 15%, defaulted 100%. Step 1 covers AAA to AA-, so an AA exposure moves from 2% to 0.5%. | By rating band (MAR22.24): AAA 0.5%, AA 2%, A 3%, BBB 6%, BB 15%, B 30%, CCC 50%, unrated 15%, defaulted 100%. | Rule and Parameter |
| D2 | Zero risk weight | An exposure that would get 0% under the standardized approach for credit risk **shall** get a 0% default risk weight (Article 325y(2)). | No such treatment; MAR22.7 leaves it to national discretion. | Rule |
| D3 | Cash equity maturity | One year or three months at the institution's choice (Article 325x(4)). | The maturity entered on `In_DRC`. | Input |

Unchanged: the LGDs (Article 325w(3) and (6)), offsetting by seniority and
maturity scaling with the three-month floor (Article 325x(1)-(3)), the zero
net JTD of a hedge closed out at the first expiry (Article 325x(5), MAR22.18
FAQ1), the three buckets, the hedge benefit ratio and the sum across
buckets (Article 325y(3)-(5)).

### Default risk, securitization

The engine had no securitization DRC before #540: `In_DRC` could not
identify one. The column "Engine before #472" holds the Basel text instead.

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| E1 | Risk weight of a tranche | 8% of the risk weight in the non-trading book, STS securitizations included, by the hierarchy of approaches of Part Three, Title II, Chapter 5, Section 3 (Article 325aa(1)); a maturity of one year where the SEC-IRBA or the SEC-ERBA gives the weight (Article 325aa(2)). The ACTP takes the same weight for a tranched product (Article 325ad(1)(b)). | The banking book weights of CRE40 to CRE44 with the maturity component set to zero, a one-year maturity (MAR22.34, MAR22.42). | Input |
| E2 | Cap of a cash position | The risk-weighted JTD of an individual cash securitization exposure **shall** be capped at the fair value of the position (Article 325aa(3)). | The requirement of an individual cash position under the standardized approach **can** be capped at the fair value of the transaction (MAR22.34). | Rule |
| E3 | Buckets | One bucket for all corporates, regardless of the region, and 44 buckets of 11 asset classes and four regions; an exposure the institution cannot assign goes to the asset class other retail or other wholesale, or to the region rest of the world (Article 325aa(4) and (5)). | Corporates, excluding small and medium-sized enterprises, and the same 44 buckets; an exposure that cannot be assigned goes to the "other bucket" (MAR22.31, MAR22.32). | Parameter and Input |

Unchanged: the gross JTD at market value (Articles 325z(1) and 325ac(2),
MAR22.27 and MAR22.36-22.37), the offsetting within one pool and tranche,
or one index, series and tranche in the ACTP, with the maturity scaling of
the non-securitizations (Articles 325z(2) and (5) and 325ac(4), MAR22.29,
MAR22.30 and MAR22.39), the hedge benefit ratio and the formula per bucket
(Article 325aa(6), MAR22.33), the simple sum across buckets (Article
325aa(7), MAR22.35), the index buckets of the ACTP (Article 325ad(2),
MAR22.40), the weights of a non-tranched product (Article 325ad(1)(a),
MAR22.43), the ratio across the whole ACTP, the bucket requirement not
floored and the 0.5 of a negative bucket (Article 325ad(3) and (4),
MAR22.44-22.45). The decomposition and the replication of Articles 325z(3)
and (4) and 325ac(4), and the attachment and detachment points of an
nth-to-default product (Article 325ac(3)), are input steps: the bank enters
the positions they give.

### Residual risk add-on

| ID | Provision | CRR3 | Engine before #472 | Class |
| --- | --- | --- | --- | --- |
| R1 | Zero multiplier | Until December 31, 2029, a multiplier of 0 for instruments that reference future realized volatility, options exercisable on a finite set of dates, and options on the spread between two constant maturity swap rates in one currency, each when nothing else makes them subject to the add-on (Delegated Regulation (EU) 2026/1221, Article 495p, mandatory). | Every row is weighted by its category. | Rule |
| R2 | Hedge exemption | With permission and until December 31, 2032, hedges of positions with residual risks are exempt (Article 325u(4a)); the criteria are an EBA final draft, not yet adopted. | No such option. | Discretion (input) |
| R3 | Scope | Exotic underlyings and instruments with residual risks follow Delegated Regulation (EU) 2022/2328. | The category entered on `In_RRAO`. | Input |

Unchanged: 1.0% and 0.1% (Article 325u(3)), the exemption of listed,
centrally clearable and back-to-back instruments (Article 325u(4), MAR23.7).

### Optional transitional reliefs

Delegated Regulation (EU) 2026/1221 also lets institutions choose, until
December 31, 2029: the look-through of collective investment undertakings
(Article 495o), the maturity of equity hedges in the DRC (Article 495q), the
index treatment for correlation trading positions (Article 495t), the
derogation for small trading books (Article 495u) and a bank-specific
multiplier (Article 495v). Class: Discretion. The engine offers Articles
495q and 495v ([decision O9](#open-points)); Article 495t concerns
correlation trading positions, which #539 brought, and is not offered for
them either.

### Not applicable

- Index and multi-underlying instruments (Article 325i), collective
  investment undertakings (Article 325j) and underwriting positions
  (Article 325k): the positions are prepared before they reach the workbook.
- The institution's own debt instruments (Article 325c(3)).
- The curvature treatment of instruments without optionality (Article
  325e(3)): it changes which curvature inputs are entered, not the
  calculation.
- The base currency (Article 325q(7)): not implemented, and it stays out of
  v1.0.
- The sensitivity definitions (Articles 325r-325t): the workbook takes
  sensitivities as inputs. Its input notes describe the shifts as
  MAR21.19-MAR21.25 do, for example a 1% relative shift divided by 0.01 for
  equity spot and vega; the consolidated text shows the formulas of Articles
  325r and 325s as images, and I did not compare them one by one.
- The residual risk of the ACTP (Article 325u(2)(b)(ii)): it is entered on
  `In_RRAO` under `OTHER`.

<a id="open-points"></a>

## Decisions

I decided the open points on December 12, 2026. The implementation steps
follow these decisions, and each one is recorded as an interpretation where
the text leaves room.

| ID | Question | Decision |
| --- | --- | --- |
| O1 | Article 325ae(3) names the institution's domestic currency, not the reporting currency. | The domestic currency is the reporting currency (`REPORTING_CCY`); no new setting. |
| O2 | Article 325l(7) defines GIRR vega risk factors on risk-free rates only; the engine also takes inflation and cross-currency basis vega sub-types (MAR21.8 FAQ4). | They stay as before #472. The CRR does not name these risk factors, so their treatment is a recorded interpretation that keeps their volatility risk in the charge. |
| O3 | Article 325aj, read literally, gives γ(rating) = 50% between the index buckets 19 and 20, and counts bucket 1 as credit quality steps 1 to 3 only in point (a). | The literal reading: γ(rating) = 50% between buckets 19 and 20 (γ = 75% × 50%), and between bucket 1 and each index bucket, since points (c) and (d) do not count bucket 1 in either category. |
| O4 | Article 325aq(3) sets no repo correlation in the index buckets 12 and 13 (E1). | 80%, as for spot in those buckets (Article 325aq(2)(e)) and as before #472. |
| O5 | Which ρ(commodity) applies in buckets 3a and 3b, and are they inside "buckets 1 to 10" of Article 325au (M2)? | 40%, the single row of Table 10 for electricity and carbon trading, for buckets 3, 3a and 3b; all three are inside buckets 1 to 10, so γ = 20% to the other buckets 1 to 10. |
| O6 | Without a 0-year commodity vertex (M3), where does a spot sensitivity go? | To the 0.25-year vertex, the shortest one, with a note in the log. `COM_SPOT_TENOR` = `MAR` on `Control` keeps it at 0, as MAR21.13 does, to compare with a Basel-based calculation (#669). |
| O7 | The optional LGD override on `In_DRC` has no basis in Article 325w beyond the alternative methodologies of Article 325w(7). | It stays, documented as reserved for the cases of Article 325w(7) and Delegated Regulation (EU) 2022/2257. |
| O8 | Which ERM II currencies and bands apply (F2, G2)? | The ERM II currencies are rows of three parameter tables, each with its source: `GIRR_GAMMA_PAIRS` on `P_GIRR` for G2, `FX_RW_PAIRS` on `P_FX` for F2 and `GIRR_SPECIFIED_CCY` on `P_GIRR` for G1. Article 325bd(5a) includes the ERM II currencies in the most liquid currencies sub-category of Table 2 of Article 325bd, and Article 325ae(3) divides by √2 the weights of the currencies of that sub-category, so I read the krone as divided (#685). An institution that reads Article 325bd(5a) as a rule on liquidity horizons only removes the row. On December 12, 2026 they hold the Danish krone with its ±2.25% band, so 80% and 2.25% against the euro: the [Commission](https://economy-finance.ec.europa.eu/euro/eu-countries-and-euro/denmark-and-euro_en) states the band, and the [ECB](https://www.ecb.europa.eu/press/pr/date/2020/html/ecb.pr200713~a93cfb85a9.en.html) rates (upper 7.62824, central 7.46038, lower 7.29252) match it. Bulgaria adopted the euro in 2026 and is not in the table. |
| O9 | Which optional transitional reliefs the engine offers. | The maturity of equity hedges in the DRC (Article 495q) and the bank-specific multiplier (Article 495v), as a setting whose value is calculated outside the workbook. The others are not offered. The three-month maturity of equity derivatives (Article 495q(b)) is an input choice. The maturity of a cash equity that hedges a derivative (Article 495q(a)) needs a parameter, `EQUITY_ANY_MATURITY` on `P_DRC`, FALSE by default: without it the engine rejects a cash equity between three months and one year (Article 325x(4)). I first recorded Article 495q as needing no engine change; the DRC area corrected that. |

The mandatory transitional rules (A1, M4, R1) are on in the CRR3 profile:
they apply to every calculation date up to December 31, 2029. Each one is a
parameter (`SBM_MULTIPLIER`, `RHO_TENOR_DIVISOR`, the column `Multiplier` of
`RRAO_RW`), so from 2030 the profile changes those values and not the engine.

## Effect on the sample

These sample rows are touched; each point says by how much the result
changes.

- GIRR: the EUR and USD weights are divided by √2 (G1), and the basis row
  D010 names the euro as its base (G4). The sample has one inflation curve
  per currency and no krone, so G2 and G3 do not move it. The delta capital
  falls from 56,980.23 to 40,291.11 in the medium scenario, that is by √2.
- CSR: the buckets are renumbered (2 to 3, 3 to 4, 11 to 13, 16 to 18, 17 to
  19), and the rating correlation now applies between the index bucket 19
  and buckets 1 and 13 (C1, C5, O3). The delta capital rises from 42,464.09
  to 45,205.07 in the medium scenario, and the SBM from 3,079,998.67 to
  3,081,882.68 (low scenario).
- Commodity: the spot gold row D031 had a 0-year tenor; the sample now enters
  it at 0.25 years, the vertex O6 assigns it to (M3). It is the only risk
  factor of its bucket, and the sample has no carbon trading row, so no
  commodity result changes.
- FX: the USD, GBP, JPY and CHF weights are divided by √2 (F1). The delta
  capital falls from 396,465.64 to 280,343.54 in the medium scenario. With
  GIRR, the SBM falls from 3,081,882.68 to 2,937,978.99 (low scenario).
- Vega: the equity large-cap and index weight becomes 77.78%, from 77.7817%
  (V1). The equity vega capital falls from 348,369.33 to 348,361.51 in the
  medium scenario, and the SBM from 2,937,978.99 to 2,937,970.73 (low
  scenario).
- DRC: the sample enters credit quality steps, `CQS1` to `CQS6`, in place of
  the rating bands. The regional bond J008, AA before, is step 1 and moves
  from 2% to 0.5% (D1). The DRC falls from 636,589.40 to 613,939.40 and the
  total from 3,652,060.13 to 3,629,410.13.
- RRAO: no sample row has a category with a multiplier of 0 (R1, R2), so the
  add-on stays 77,500.00, before and after the multipliers.
- SBM: the result of the sensitivities-based method, 2,937,970.73 (low
  scenario), is multiplied by 0.9 (A1) and enters the total as 2,644,173.66.
  The total falls from 3,629,410.13 to 3,335,613.06. The multiplier of the
  total (Article 495v) is 1.
- DRC, sovereigns: J001 (Italy) and J002 (Germany) are central governments
  of Member States in their domestic currency, 0% under the standardized
  approach for credit risk (Article 114(4)), so they enter as `ZERO_RW`
  (D2, #497); they were steps 3 and 1 before. Their bucket, 425,396.86
  before, is 0. The DRC falls from 613,939.40 to 188,542.54 and the total
  from 3,335,613.06 to 2,910,216.20.
