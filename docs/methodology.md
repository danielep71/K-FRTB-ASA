# 📐 Methodology

[![Framework: EU CRR3](https://img.shields.io/badge/framework-EU%20CRR3-1f3a5f)](#scope)
[![Parameters: checked against the CRR](https://img.shields.io/badge/parameters-checked%20against%20the%20CRR-2ea44f)](crr3-differences.md#sources-and-version)
[![Status: prototype](https://img.shields.io/badge/status-prototype-D93F0B)](#interpretations-and-simplifications-to-review)

This document is authoritative for **what K-FRTB-ASA calculates**: the
formulas, the default parameters and the interpretations I decided (#29). It
follows the alternative standardized approach of the CRR (Regulation (EU) No
575/2013, Articles 325c to 325ay) as it applies from January 1, 2027: the
sensitivities-based method, the own funds requirement for default risk and
the residual risk add-on, with Delegated Regulations (EU) 2022/2058 and
2026/1221. An article cited below without the name of an act is an article
of the CRR. A MAR paragraph is cited where a reading comes from the Basel
text or its FAQs, which the CRR does not have.

> [!NOTE]
> v1.0 will certify the EU CRR3 profile, not Basel MAR
> ([scope decisions](SCOPE.md#v1-scope-decisions), #471). #472 moved the
> engine, its parameters and this document from the Basel MAR21-MAR23
> prototype to the CRR, area by area; the
> [CRR3 differences](crr3-differences.md) list what changed. The tag
> `basel-mar-final` holds the last Basel state.

The [traceability matrix](traceability.md) lists every requirement described
here with its article, its formula, its parameters, the VBA procedure, the
reference function and the tests that cover it (#473). The
[input and output contracts](contracts.md) say what the run reads from each
input column, each setting and each parameter table and writes to each
output, which rule rejects a row and which rule stops the run (#474).

> [!IMPORTANT]
> Parameters are editable defaults on the `P_*` sheets. They were checked
> against the CRR texts on 2026-12-12
> ([sources](crr3-differences.md#sources-and-version)); verify them against
> the regulation that applies to you before relying on any figure.

```text
Total = (SBM x SBM_MULTIPLIER + DRC + RRAO) x MARKET_RISK_MULTIPLIER
SBM   = max over {low, medium, high} correlation scenarios of
        sum over risk classes of (delta + vega + curvature)      (CRR Article 325h(3) and (4))
DRC   = DRC non-securitizations + DRC securitizations not in the ACTP
        + DRC of the ACTP                                         (CRR Articles 325v(2) and 325ab(1))
```

The total is the sum of the three components (CRR Article 325c(2)), with two
multipliers of Delegated Regulation (EU) 2026/1221, both parameters:

- `SBM_MULTIPLIER`, in the table `AGGREGATION` on `P_General`, is 0.9: until
  December 31, 2029 institutions multiply the result of the
  sensitivities-based method by it (Article 495s(1)). From 2030 the value is 1.
- `MARKET_RISK_MULTIPLIER`, a setting on `Control`, is 1. An institution that
  applies the optional multiplier of Article 495v enters its own value: the
  ratio between its requirements under the earlier and the current rules,
  which it calibrates every three months outside the workbook. The workbook
  does not check the conditions of that article.

`Out_Summary` and `Results` keep each step: `SBM` is the largest scenario
total, `SBM_AFTER_MULTIPLIER` that figure times `SBM_MULTIPLIER`,
`DRC` the sum of its three parts, `DRC_NONSEC`, `DRC_SEC_NCTP` and `DRC_SEC_CTP`,
`TOTAL_BEFORE_MULTIPLIER` the sum of the three components, and `TOTAL` that sum
times `MARKET_RISK_MULTIPLIER`. A run stops when a multiplier is missing, not
a number, zero or negative.

<a id="scope"></a>

## 🧭 Scope

| Component | Implemented | Not implemented |
| --- | --- | --- |
| SBM risk classes | GIRR, CSR non-securitization, CSR securitization not in and in the ACTP, equity, commodity, FX | — |
| SBM measures | Delta, vega, curvature | Computation of sensitivities and CVRs from pricing models |
| DRC | Non-securitizations; securitizations not in the ACTP; the ACTP | — |
| RRAO | Exotic and other residual risks | Automatic identification of RRAO instruments |

Rows for unsupported risk classes are rejected and logged as errors, so a
missing component is never silently counted as zero. The securitization
components are in the v1.0 scope since #537. #538 brought the credit spread
risk of securitizations not in the alternative correlation trading portfolio
(ACTP), the risk class `CSR_SEC_NCTP`; #539 the ACTP, the risk class
`CSR_SEC_CTP`; #540 the default risk charge of securitizations, outside
and inside the ACTP, added to the DRC of non-securitizations with no
diversification (CRR Article 325ab(1)).

## 📥 Inputs

Sensitivities are supplied in the reporting currency on `In_Delta`,
`In_Vega` and `In_Curvature`; rows with the same risk factor are netted
first (Article 325f(5)). The workbook does not compute sensitivities: they
must follow Articles 325r and 325s (for example, GIRR delta is the PV change
for a 1 bp shift divided by 0.0001; equity delta is the PV change for a 1%
relative shift divided by 0.01). Vega inputs are vega times implied volatility
(Article 325s). Curvature inputs are CVR+ and CVR- (Article 325g(2)), net
across instruments for each risk factor.

This section says which risk factor a row stands for and why. The columns of
each input sheet, their types, units, signs, accepted values and defaults,
and the rule and the `Log` code of every row the run rejects, are in the
[input contracts](contracts.md#inputs); the codes named below are rules of
those contracts.

| Risk class | Bucket | Qualifier | Delta sub-type | Tenor / maturity |
| --- | --- | --- | --- | --- |
| GIRR | Currency | `YIELD`: curve name. `INFLATION`: not used. `XCCY`: `EUR` or `USD`, the currency the basis is over | `YIELD`, `INFLATION`, `XCCY` | Yield tenors 0.25-30y |
| CSR_NS | 1-20; delta in bucket 10: `10A` or `10B` | Issuer or index | `BOND`, `CDS` | 0.5, 1, 3, 5, 10y |
| CSR_SEC_NCTP | 1-25 | Tranche | `BOND`, `CDS` | 0.5, 1, 3, 5, 10y |
| CSR_SEC_CTP | 1-18 | Issuer of an underlying exposure | `BOND`, `CDS` | 0.5, 1, 3, 5, 10y |
| EQ | 1-13 | Issuer or index | `SPOT`, `REPO` | n/a |
| COM | 1-11, with `3A` and `3B` | Commodity | Delivery location | 0.25-30y; 0 (spot) goes to 0.25y |
| FX | Currency | (= bucket) | n/a | n/a |

A `CSR_SEC_NCTP` row stands for one tranche: its qualifier names the
tranche, and two rows with the same qualifier are the same tranche. The CRR
treats two positions as the same tranche when they overlap by more than 80%
in notional terms (Article 325an(1)); that test is yours when you fill the
qualifier. The risk factors are the tranche credit spread curves, bond or
CDS, at the vertices of `CSR_TENORS` (CRR Articles 325m(2) and 325n(5)(a)).
The bucket is an input: the bank assigns it from the credit quality category
and the sector of the tranche (Article 325am(3) and Table 7), and a tranche
that fits no sector goes to bucket 25, the other sector. The buckets of
`CSR_SEC_NCTP_BUCKETS` on `P_CSR_SEC` carry the credit quality and the
sector as text; the run reads only the type and the risk weight.

A `CSR_SEC_CTP` row stands for the credit spread of one underlying name of
a position in the ACTP: the risk factors are the credit spread curves of the
issuers of the underlying exposures, bond or CDS, at the vertices of
`CSR_TENORS` (CRR Article 325n(3)(a) and (5)(a)), so the qualifier names the
issuer, and the bond and CDS rows of one issuer at one vertex net into one
risk factor. The bucket is an input: the bank assigns it from the credit
quality and the sector of the issuer (Article 325ak and Table 6), and an
issuer that fits no sector goes to bucket 18, the other sector. The buckets
of `CSR_SEC_CTP_BUCKETS` on `P_CSR_SEC` carry a rating group and a sector
group for the correlation across buckets, a type and a risk weight. The
positions of the ACTP also bear a residual risk (Article 325u(2)(b)(ii)):
enter it on `In_RRAO` under `OTHER`; the run does not derive it from the
`CSR_SEC_CTP` rows.

The FX bucket is the currency's ISO code. Onshore and offshore, and
deliverable and non-deliverable variants of a currency are one risk factor
(Article 325q(4) for onshore and offshore; MAR21.14(4) and its FAQ for the
deliverable variants): enter KRW, not KRO, for every Korean won sensitivity.

A GIRR or FX bucket is a currency of the table `CURRENCIES` on `P_General`
(#532). The table holds the active currencies of ISO 4217 (List One
published on 2026-09-17), without fund codes, precious metals, units of
account and test codes, and `BGN` and `HRK`, which Annex II of Delegated
Regulation (EU) 2022/2058 still names among the most liquid pairs. A row
whose bucket is not in the table, such as a mistyped `EUT`, is rejected and
logged (`SBM-BUCKET-INVALID`) in delta, vega and curvature instead of
becoming a bucket of its own. A code the run must accept and ISO 4217 does
not assign is added as a row, and becomes a bucket of its own. The reporting
currency and every currency of `GIRR_SPECIFIED_CCY`, `GIRR_XCCY_BASES`,
`GIRR_GAMMA_PAIRS`, `FX_RW_PAIRS` and `FX_SPECIFIED_PAIRS` must be in the
table, or the run stops, since a parameter about a currency the run rejects
would never apply.

The codes of a bank's systems that are not currencies of the table go to
`CURRENCY_MAP` on `P_General` (#640), each with a regulatory currency or a
commodity bucket, never both:

- An offshore code is read as its onshore currency, which the paragraph
  above makes one risk factor: the default reads `CNH` as `CNY`. A GIRR or FX
  row that names it is read on `CNY` before any other check, so the risk
  weight, the specified currencies and the currency pairs are those of
  `CNY`, and the FX rows of `CNH` and `CNY` net. A GIRR row keeps its curve as
  qualifier, so a `CNH` curve and a `CNY` curve stay two risk factors of the
  bucket. The log says once per code how many rows it read that way
  (`SBM-CCY-MAPPED`, `INFO`).
- Gold, silver, platinum and palladium are commodities of bucket 7 (CRR
  Article 325as, Table 9), not currencies: the default gives `XAU`, `XAG`,
  `XPT` and `XPD` to bucket 7. A GIRR or FX row that names one of them is
  skipped (`SBM-METAL-INVALID`) and counts as rejected. The run does not move
  it to the commodity risk class: the price sensitivity of the metal is a
  `COM` row of bucket 7, which the run accepts.

  Table 9 makes no distinction between physical and financial gold, or
  between physical and cash settlement: a gold account, allocated or not, a
  spot, forward, future or swap and an option on gold all have their
  sensitivity to the gold price in bucket 7, as delta, vega and curvature. A
  system that books gold under the code `XAU` in its FX module does not change
  that class, and the workbook makes no exception for financial gold. The
  other risk factors of such an instrument keep their own class: for an option
  on gold quoted in USD and held by a bank that reports in EUR, the EUR/USD
  rate is FX and the USD discount curve is GIRR. EBA Q&A 2026_7993
  (Article 325p, submitted on 2026-09-16) asked whether the gold sensitivities
  of instruments on unallocated gold belong to commodity or FX risk. The EBA
  rejected it on 2026-09-22 because guidance was not needed, so it gives no
  answer; the reading above rests on the text of Table 9.

The currency of a row must be in `CURRENCIES` and the bucket in
`COM_BUCKETS`, or the run stops. A code on both `CURRENCY_MAP` and
`CURRENCIES` is read as the map says, with a warning
(`PARAM-CURRENCY-MAPPED`).

`OFFSHORE_CCY_MAP` on `Control`, `TRUE` by default, turns the currency rows
of the map on or off (#669). With `FALSE` an offshore code is a currency of
its own: a row of `CNH` is read on `CNH`, and is skipped as an invalid bucket
(`SBM-BUCKET-INVALID`) unless `CURRENCIES` lists `CNH`. Then `CNH` and `CNY`
are two GIRR buckets and two FX risk factors, correlated by the cross-bucket
parameters instead of netting. The commodity rows of the map stay on: a metal
is still skipped (`SBM-METAL-INVALID`). The Basel text keeps an onshore and an
offshore curve of a currency apart in GIRR (MAR21.8(1)(c)), which the
qualifier of a GIRR row already does with the map on, and asks no distinction
between the two variants for the FX risk factors (MAR21.14(4)): the switch is
a choice to see the effect, not a Basel treatment.

GIRR inflation is one risk factor per currency (CRR Article 325l(5)): the
run does not read the qualifier of an `INFLATION` row, and all inflation
sensitivities of a currency net into one. `INFLATION_RISK_FACTOR` on `P_GIRR`
holds this choice: `CURRENCY`, or `CURVE` for one risk factor per inflation
curve (MAR21.47 and its FAQ). GIRR cross-currency basis is at most two risk
factors per currency, the basis over the euro and the basis over the US
dollar (Article 325l(6)): the qualifier of an `XCCY` row is one of the
currencies of the table `GIRR_XCCY_BASES`. A basis over another currency has
to be re-expressed before it reaches the workbook, so a row with another
qualifier is rejected and logged (`SBM-GIRR-XCCY-BASE`); a table without rows
accepts every qualifier. A basis of a currency over itself (`EUR` over `EUR`,
`USD` over `USD`) has no meaning and is most likely a mapping error: such a
row is rejected and logged (`SBM-GIRR-XCCY-OWN`), whatever the table holds.
This is a fixed input check, not a parameter. The rules apply to the delta
rows and to the vega sub-types below.

The commodity buckets are those of CRR Article 325as, Table 9: 1 to 11,
with `3A` for EU ETS carbon trading and `3B` for other carbon trading next
to bucket 3, electricity. The commodity delta vertices are 0.25 to 30 years
(Article 325p(2)); there is no 0-year vertex. A delta row with a tenor of 0,
or without a tenor, is a spot sensitivity: it goes to the vertex that
`SPOT_VERTEX` on `P_COM` names, 0.25 years, and the log records it as a
warning (`SBM-COM-SPOT-VERTEX`; [decision O6](crr3-differences.md#open-points)).
With `SPOT_VERTEX` = 0 the tenor stays 0, which then has to be a vertex of
`COM_TENORS`. `COM_SPOT_TENOR` on `Control` chooses between this treatment,
`CRR`, the default, and the one of MAR21.13, `MAR`, whose vertices start at 0
years (#669): with `MAR` a spot sensitivity stays at 0, a vertex of its own
even though `COM_TENORS` does not list it, without a warning, and `SPOT_VERTEX`
is not read. A spot row and a 0.25-year row of the same commodity then stay
two risk factors, correlated by `RHO_TENOR`, instead of netting on one.

Vega and curvature take the delta sub-types that name the same risk factor,
or none: CSR `BOND` or `CDS` and equity `SPOT`, merged into one risk factor
per name; GIRR curvature takes `YIELD` or none.
Equity `REPO` has no vega or curvature (Article 325o(3) and (4)), GIRR
`INFLATION` and `XCCY` have no curvature (Article 325l(9)), and FX takes no
sub-type in any input;
such rows are rejected and logged (#245), with the sub-type rule of their
risk class, for example `SBM-EQ-SUBTYPE`. A commodity sub-type is the
delivery location, free text.

Vega risk factors are the underlying and the option maturity (0.5, 1, 3, 5,
10y). GIRR vega has three sub-types (MAR21.8(4) and its FAQ4):

* `YIELD`, the default: one surface per currency, by option maturity and
  underlying residual maturity on the same grid. The underlying maturity is
  the residual maturity of the underlying at the expiry of the option, its
  maturity from today minus the option maturity (Article 325ay(1)): an
  option that expires in 1 year on a swap that matures 6 years from today is
  entered with an option maturity of 1 and an underlying maturity of 5, and
  a 1-year option on a 10-year swap that starts at its expiry with 1 and 10.
  A maturity off the grid is refused, so a sensitivity is allocated to the
  vertices before it is entered;
* `INFLATION`, one risk factor per currency as for delta, and `XCCY`, the
  cross-currency basis over the euro or the US dollar: the option maturity
  only. A row of either with an underlying maturity is rejected (#209). The
  CRR defines GIRR vega on risk-free rates only (Article 325l(7)); these two
  sub-types stay as an interpretation
  ([decision O2](crr3-differences.md#open-points)).

Curvature risk factors are one per currency for GIRR (all curves shifted
together; no inflation or cross-currency basis curvature) and FX, one per
issuer for CSR (bond and CDS curves together), one per issuer for equity and
one per commodity (all delivery locations together) (Articles 325l(8) and
(9), 325m(3) and (4), 325o(4), 325p(4) and 325q(3)).

<a id="curvature-input-contract"></a>

### Curvature input contract (CRR Articles 325g and 325ax(5)-(6))

The workbook does not price instruments and applies no curvature risk
weight, so the system that computes the CVRs must apply the prescribed
shocks (#29, item 6). The positions and shocks are those of Articles
325g(1)-(3) and 325ax(5)-(6); the FAQ readings below are Basel's:

| Risk class | Shock to the curvature risk factor | Delta deducted for each instrument |
| --- | --- | --- |
| FX, EQ | Relative shift equal to the delta risk weight of the risk factor (Article 325ax(5)) | Its delta sensitivity to the risk factor |
| GIRR, CSR_NS | Parallel shift of all tenors of every curve of the risk factor by the highest delta risk weight of the bucket; for GIRR, the 0.25-year weight (Article 325ax(6)) | The sum of its delta sensitivities to all tenors of the relevant curves |
| COM | Relative shift of the constructed curve: every tenor price multiplied by (1 + RW) up and (1 - RW) down, RW the delta risk weight of the commodity's bucket, with no term-structure decomposition (Article 325ax(6); MAR21.99 FAQ1 and MAR21.23 FAQ1). Gold at 20%: each price times 1.2 and 0.8 | The sum of its delta sensitivities to all tenors and delivery locations |

- **Sign.** CVRs are positive for a loss (Article 325g(2)):
  `CVR_k+ = -sum_i [V_i(x_k^(RW+)) - V_i(x_k) - RW_k * s_ik]` and
  `CVR_k- = -sum_i [V_i(x_k^(RW-)) - V_i(x_k) + RW_k * s_ik]`.
- **Granularity.** One row per curvature risk factor, as defined above, net
  across instruments. For FX, use up to two rows per risk factor: one for the
  options that reference the reporting currency, with `References reporting ccy` TRUE,
  and one for the others; the rows are netted after the divisor.
- **FX divisor.** Enter FX CVRs before any division by 1.5: the workbook
  applies `FX_CURVATURE_DIVISOR` or `FX_CURVATURE_DIVISOR_ALL` itself.
  `References reporting ccy` (engine key `RefReportingCcy`) is TRUE, FALSE or
  blank (FALSE); the
  [contract of `In_Curvature`](contracts.md#in_curvature-curvature-sensitivities)
  lists the forms the run accepts and those that reject the row.
- **CSR floor.** When the downward shock would make a credit spread
  negative, the bank may floor the CSR curvature risk factor at zero after
  the shock. It then caps the risk weight used in `CVR-` at the level of the
  risk factor, and leaves the risk weight in `CVR+` uncapped (MAR21.99 FAQ2).
- **sqrt(2) divisions.** Article 325ax(5) and (6) refer to the delta risk
  weights and do not say in so many words whether the sqrt(2) divisions of
  Article 325ae(3) (GIRR) and Article 325av(4) (FX) also reduce the
  curvature shock. The workbook takes no position: the upstream pricing must
  follow the reading of the bank's supervisor and record it.
- **Scenarios.** The shocks do not depend on the correlation scenario; only
  the aggregation does (Articles 325h(2) and 325ay(5)).

## 🧮 Sensitivities-based method

### Aggregation (CRR Article 325f)

For delta and vega, with weighted sensitivity `WS_k = RW_k * s_k`:

```
K_b = sqrt( max(0, sum_k WS_k^2 + sum_k sum_{l!=k} rho_kl WS_k WS_l) )
S_b = sum_k WS_k
Charge = sqrt( sum_b K_b^2 + sum_b sum_{c!=b} gamma_bc S_b S_c )
```

If the cross-bucket radicand is negative, the alternative specification
`S_b = max(min(sum WS_k, K_b), -K_b)` is used for every bucket
(Article 325f(8)); `Out_Buckets` marks those rows `ALT_SB` and
`Out_RiskClass` shows `Y` under `Alternative Sb used`.

The "other sector" buckets (CSR 18, CSR in the ACTP 18, equity 11) use `K_b = sum |WS_k|`, without
diversification within the bucket (CRR Articles 325ai(2), 325al(1) and 325aq(5)). Across
buckets they stay inside the square root like every bucket, and `gamma_bc` is
0% between them and any other bucket: CSR Table 5 gives 0% for bucket 18 (CRR
Article 325aj, which Article 325al(2) applies to the ACTP), and equity gives 0% where either of the two buckets is
bucket 11 (Article 325ar). Vega takes the same `gamma_bc`
(Article 325ay(3)) and curvature squares it (Article 325ay(5)), so it stays 0
in every component and scenario. Bucket 25 of `CSR_SEC_NCTP` is the only
exception: its `K_b`, also the sum of `|WS_k|` (Article 325an(2)), is added
to the requirement of the risk class outside the square root, with no
diversification or hedging against the other buckets (Article 325ao(2)):

```
Charge = sqrt( sum_{b<>25} K_b^2 + sum_b sum_{c!=b} gamma_bc S_b S_c ) + K_25
```

`gamma_bc` is 0% between the securitization buckets (Article 325ao(1)), so
the sums over `c` vanish. `OTHER_ADDED` on `P_CSR_SEC` holds this choice:
`TRUE` adds the bucket outside the square root, `FALSE` keeps it inside like
the other-sector buckets above. `Out_Buckets` marks an added bucket
`OTHER;ADDED`, after the curvature scenario when there is one. Until #458 the
engine added the other-sector buckets outside the square root, which
overstated the charge; the first benchmark against an independent
implementation found it ([record](evidence/2026-12-11-benchmark-python-mit.md),
#445).

### Curvature (CRR Article 325g)

```
K_b+ = sqrt( max(0, sum_k max(CVR_k+, 0)^2 + sum_k sum_{l!=k} rho_kl CVR_k+ CVR_l+ psi(CVR_k+, CVR_l+)) )
K_b  = max(K_b+, K_b-)
Charge = sqrt( max(0, sum_b K_b^2 + sum_b sum_{c!=b} gamma_bc S_b S_c psi(S_b, S_c)) )
```

`psi(x, y) = 0` when both arguments are negative, otherwise 1. The bucket
uses the scenario with the larger `K_b`; on a tie, the upward scenario if
`sum CVR+ > sum CVR-`, otherwise the downward one. `S_b` is the sum of the
CVRs of the selected scenario. For the other-sector buckets,
`K_b = max(sum max(CVR+, 0), sum max(CVR-, 0))` (Article 325g(5)).

### Correlations

Within a bucket, vega and curvature use only the dimension their risk
factors share with delta (CRR Article 325ay; the FAQs of MAR21.94 and
MAR21.100): the name
correlation for CSR, CSR in the ACTP and equity, the tranche correlation
for CSR securitization not in the ACTP, the commodity correlation for
commodity. The sub-type is not part of a vega or curvature risk factor of
`CSR_NS`, `CSR_SEC_NCTP` or `CSR_SEC_CTP`: the rows of an issuer or a tranche
net into one.

```
vega:       rho_kl = min(rho_option_maturity x rho_underlying, 1)
            rho_option_maturity = exp(-1% |Tk - Tl| / min(Tk, Tl))
            GIRR, two YIELD surfaces: rho_underlying uses the underlying residual
              maturity, same formula, no floor
            GIRR, other pairs: rho_underlying is the delta correlation of the
              corresponding risk factors: 1 for the same curve, 99.9% between two
              inflation curves (only with INFLATION_RISK_FACTOR = CURVE), 40%
              between yield and inflation, 0% with XCCY (Article 325af)
curvature:  rho_kl = (rho_underlying)^2,  gamma_bc = (gamma_bc)^2
```

### Correlation scenarios (CRR Article 325h(2))

Every correlation (`rho` and `gamma`, after squaring for curvature) is
transformed per scenario: high `min(1.25 rho, 1)`, medium `rho`, low
`max(2 rho - 1, 0.75 rho)`.

### Risk weights and correlations

| Risk class | Risk weights | Within-bucket correlation | Cross-bucket |
| --- | --- | --- | --- |
| GIRR | 1.7%-1.1% by tenor (CRR Article 325ae(1), Table 3); inflation and cross-currency basis 1.6% (Article 325ae(2)); all divided by sqrt(2) for the most liquid currencies, the ERM II currencies (Article 325bd(5a)) and the reporting currency (Article 325ae(3)) | `max(exp(-3% abs(Tk-Tl) / min(Tk,Tl)), 40%)`; x 99.9% across curves; inflation vs yield 40%; cross-currency basis 0% (Article 325af) | 50%; the pairs of `GIRR_GAMMA_PAIRS` take their own value: 80% between the euro and the Danish krone (Article 325ag) |
| CSR_NS | 0.5%-12% by bucket; bucket 10 1.5% for credit quality step 1 (`10A`) and 2.5% for steps 2 to 3 (`10B`) (CRR Article 325ah, Table 4) | name 35% (indices 80%) x tenor 65% x bond/CDS basis 99.9% (Article 325ai) | rating factor x sector (Article 325aj, Table 5). Rating factor 50% between different credit quality categories, otherwise 100%; 100% with bucket 18; bucket 1 counts as steps 1 to 3 against named buckets, but against the index buckets 19 and 20, and between 19 and 20, it is 50% ([decision O3](crr3-differences.md#open-points)). Each bucket has a rating group on `P_CSR`, and the rating factor is the `CSR_GAMMA_RATING` matrix of the two groups |
| CSR_SEC_NCTP | 0.8%-3.5% by bucket, the same at every vertex (CRR Article 325am(1), Table 7): buckets 1-8 senior with credit quality steps 1 to 10, 9-16 non-senior with steps 1 to 10, 17-24 steps 11 to 17 and unrated, by sector; bucket 25, the other sector, 3.5% | tranche 40% x tenor 80% x bond/CDS basis 99.9% (Article 325an(1)); bucket 25: `K_b = sum abs(WS_k)` (Article 325an(2)) | 0% (Article 325ao(1)); bucket 25 added outside the square root (Article 325ao(2)) |
| CSR_SEC_CTP | 2%-16% by bucket, the same at every vertex (CRR Article 325ak, Table 6): buckets 1-10 credit quality steps 1 to 10 (bucket 1, Member State central governments, any credit quality), 11-17 steps 11 to 17 and unrated, by sector; bucket 18, the other sector, 13% | name 35% x tenor 65% x bond/CDS basis 99% (Articles 325al(1) and 325ai); bucket 18: `K_b = sum abs(WS_k)` | rating factor x sector (Articles 325al(2) and 325aj, Table 5). Rating factor 50% between buckets 1-10 and 11-17, otherwise 100%; 100% with bucket 18. Each bucket has a rating group, and the rating factor is the `CSR_SEC_CTP_GAMMA_RATING` matrix of the two groups; the sector factor is `CSR_GAMMA_SECTOR` on `P_CSR` |
| EQ | Spot 15%-70%, repo spot/100 (CRR Article 325ap, Table 8) | names 15% / 25% / 7.5% / 12.5% / 80% by bucket, for repo in the index buckets too ([decision O4](crr3-differences.md#open-points)); spot vs repo 99.9% (Article 325aq) | 15%; 0% with bucket 11; 75% between 12 and 13; 45% between 12/13 and 1-10 (Article 325ar) |
| COM | 20%-80% by bucket; EU ETS carbon trading (`3A`) 40%, other carbon trading (`3B`) 60% (CRR Article 325as, Table 9) | commodity (by bucket; 40% for 3, `3A` and `3B`, [decision O5](crr3-differences.md#open-points)) x tenor 99% x delivery location 99.9% (Article 325at). Until December 31, 2029 the tenor correlation of `3A` is 99% / 99.1% (Delegated Regulation (EU) 2026/1221, Article 495r): the column `RHO_TENOR_DIVISOR` of `COM_BUCKETS` holds the divisor of each bucket | 20%; 0% with bucket 11 (Article 325au); `3A` and `3B` count among buckets 1 to 10 |
| FX | 15% (Article 325av(1)); divided by sqrt(2) for the most liquid pairs (Article 325av(4)); the pairs of `FX_RW_PAIRS` take their own weight: 2.25% for the Danish krone against the euro (Article 325av(3)) | n/a (one risk factor per bucket) | 60% (Article 325aw) |

An FX risk factor is the rate between the bucket currency and the reporting
currency (Article 325q(1)), so the pair of a row is its bucket and
`REPORTING_CCY`. Two tables hold the pairs with a treatment of their own.
Each row carries the date I checked it and its source:

* `GIRR_GAMMA_PAIRS` on `P_GIRR`: the correlation between two currencies, in
  place of the 50%. It holds the euro and the Danish krone at 80%: the krone
  is in ERM II with a band of +/-2.25%, narrower than the standard +/-15%
  (Article 325ag(2); [decision O8](crr3-differences.md#open-points)). The
  krone is also a row of `GIRR_SPECIFIED_CCY`, so its GIRR delta weights are
  divided by sqrt(2): Article 325bd(5a) puts the ERM II currencies in the most
  liquid currencies sub-category of Article 325ae(3) (#685).
* `FX_RW_PAIRS` on `P_FX`: the risk weight of a pair, given as a weight
  (`RW`) or as a divisor of the 15% (`DIVISOR`). It holds EUR/DKK at 2.25%,
  the agreed band (Article 325av(3)). An ERM II currency without a narrower
  band would take `DIVISOR` 3 (Article 325av(2)), and a euro pair with the
  permission of Article 325av(5) `DIVISOR` 2; the table has no such row. A
  pair of this table is not divided by sqrt(2) as well.

Vega risk weights are the rows of `VEGA_RW` on `P_General` (CRR Article
325ax(2), Table 1): 100% for every risk class, and 77.78% for equity large
cap and indices (buckets 1-8, 12, 13). A row with the bucket `*` holds the
weight of every bucket of its risk class that has no row of its own. The CRR
has no liquidity horizon formula; a set of rules that has one, such as
`min(55% x sqrt(LH / 10), 100%)` of MAR21.92, enters its results in the
table.

### Settings (Control sheet)

The two sqrt(2) divisions are mandatory in the CRR, so their settings are on
by default; they stay settings so that another set of rules can turn them
off. The two FX curvature divisors are discretions, off by default. The
multiplier of the total is 1 unless the institution applies its own. The
[contract of `[SETTINGS]`](contracts.md#control-settings-run-settings) has
the values each setting accepts, its default and what stops the run; the
table below says what a setting does to the calculation. Each run compares
the settings, except `REPORTING_CCY`, and every parameter table with their
delivered values and logs one warning for each that differs; `PARAMETERS`
on `Out_Summary` says whether the run used the delivered CRR3 profile
([delivered parameters](workbook-guide.md#delivered-parameters), #534).

| Setting | Effect |
| --- | --- |
| `GIRR_SPECIFIED_CCY_DISCRETION` | GIRR delta risk weights, including the inflation and cross-currency basis weights, divided by sqrt(2) for the currencies of `GIRR_SPECIFIED_CCY` (the most liquid currencies EUR, USD, GBP, JPY, AUD, SEK, CAD of Delegated Regulation (EU) 2022/2058, Annex I, and the ERM II currency DKK, which Article 325bd(5a) adds to them; #685) and the reporting currency, which stands for the domestic currency (Article 325ae(3); [decision O1](crr3-differences.md#open-points); #136) |
| `FX_SPECIFIED_PAIR_DISCRETION` | FX risk weight divided by sqrt(2) for the pairs of `FX_SPECIFIED_PAIRS`, the 202 most liquid pairs of Delegated Regulation (EU) 2022/2058, Annex II (Article 325av(4)). The first-order crosses of MAR21.88 footnote 23 qualify only with `FIRST_ORDER_CROSSES` = TRUE on `P_FX`, FALSE by default |
| `FX_CURVATURE_DIVISOR` | FX CVRs of options that do not reference the reporting currency (`References reporting ccy` not TRUE on `In_Curvature`) divided by 1.5 (Article 325q(5)) |
| `FX_CURVATURE_DIVISOR_ALL` | All FX CVRs divided by 1.5: the alternative of Article 325q(6), which needs supervisory approval and curvature sensitivities for all currencies, including shocks to the reporting currency; it overrides `FX_CURVATURE_DIVISOR` |
| `COM_SPOT_TENOR` | `CRR`: a commodity delta sensitivity with a tenor of 0 goes to the vertex `SPOT_VERTEX` names on `P_COM`, with a warning per row (Article 325p(2); [decision O6](crr3-differences.md#open-points)). `MAR`: it stays at 0, the first vertex of MAR21.13 (#669) |
| `OFFSHORE_CCY_MAP` | `TRUE`: an offshore code of `CURRENCY_MAP`, such as `CNH`, is read as its currency (Article 325q(4)). `FALSE`: as a currency of its own, which `CURRENCIES` must list; the metal rows of the map apply either way (#669) |
| `MARKET_RISK_MULTIPLIER` | The total is multiplied by this number, greater than zero: 1, or the bank-specific multiplier of Delegated Regulation (EU) 2026/1221, Article 495v, which the institution may apply until December 31, 2029 and calibrates every three months ([decision O9](crr3-differences.md#open-points)) |

## 💳 Default risk capital, non-securitizations (CRR Articles 325w-325y)

1. Gross jump-to-default per position: `JTD = LGD x notional + (market value - notional)`,
   floored at zero for longs and capped at zero for shorts (signed amounts;
   Article 325w(1), (2) and (5)). LGD defaults by seniority: equity and
   non-senior 100%, senior 75%, covered bonds 25% (Article 325w(3) and (6));
   a per-row LGD overrides it, for the cases of Article 325w(7)
   ([decision O7](crr3-differences.md#open-points)).
2. Maturity scaling: `min(max(M, 0.25), 1)` (Article 325x(2) and (3)). Cash
   equity (`EQUITY` seniority) takes a maturity of three months or at least
   one year (Article 325x(4)); any other maturity rejects the row (#134).
   `EQUITY_ANY_MATURITY` = TRUE on `P_DRC` accepts every maturity on those
   rows: the discretion of Delegated Regulation (EU) 2026/1221, Article
   495q(a), until December 31, 2029, for a cash equity that hedges a
   derivative and takes its maturity
   ([decision O9](crr3-differences.md#open-points)). It is FALSE by default.
   The three-month maturity of equity derivatives of Article 495q(b) is an
   input choice.
3. Netting per obligor: a short offsets a long only when it ranks the same as
   or junior to the long (Article 325x(1)). An obligor belongs to one bucket:
   one whose positions name different buckets is rejected with all its
   positions (Article 325y(3)). When its positions differ in credit quality,
   the worst one, with the highest risk weight, applies with a warning (#142).
   The CRR gives each exposure the credit quality of the standardized
   approach for credit risk (Article 325y(6)) and does not say which one a
   netted obligor takes, so this is a recorded interpretation. Shorts are
   applied from the most junior rank upward, which maximizes the eligible
   offset.
4. Per bucket (corporates, sovereigns, local governments and municipalities):
   `HBR = sum net long / (sum net long + sum |net short|)` and
   `DRC_b = max(sum RW x net long - HBR x sum RW x |net short|, 0)`; the
   total is the simple sum of buckets (Article 325y(3)-(5)). Risk weights by
   credit quality, in `DRC_RW` on `P_DRC`: credit quality step 1 0.5%, step
   2 3%, step 3 6%, step 4 15%, step 5 30%, step 6 50%, unrated 15%,
   defaulted 100% (Article 325y(1), Table 2), entered as `CQS1` to `CQS6`,
   `UNRATED` and `DEFAULTED`. `ZERO_RW` is the 0% of Article 325y(2), for an
   exposure with a 0% risk weight under the standardized approach for credit
   risk; its net JTD still counts in the hedge benefit ratio of its bucket.
   The rating bands of the Basel text (`AAA` to `CCC`) are not keys of the
   table, and a row that names one is rejected.

<a id="drc-securitizations"></a>

## 🧱 Default risk capital, securitizations (CRR Articles 325z to 325ad)

The positions go on `In_DRC_SEC`, one row per position, with the portfolio:
`NCTP` for a securitization not in the alternative correlation trading
portfolio, `CTP` for a position of the ACTP. The three parts of the DRC are
calculated separately (Article 325v(2)) and added with no diversification
(Article 325ab(1)); `Out_DRC_SEC` shows the groups and the buckets of the
two securitization parts.

1. Gross jump-to-default per position: its market value, signed
   (Articles 325z(1) and 325ac(2)), times the maturity scaling of the
   non-securitizations, `min(max(M, 0.25), 1)` with a blank maturity of one
   year (Articles 325x and 325z(5)).
2. Netting: positions net when they are of the same pool, tranche and
   product (Articles 325z(2) and 325ac(4)). The workbook nets the rows with
   the same portfolio, pool, tranche and product; the test of
   Article 325z(2), the same underlying exposures and the same tranche, is
   yours when you fill the pool and the tranche.
3. Risk weight: for a tranche, `RW_FACTOR` (8%) times the risk weight of the
   tranche in the non-trading book (Articles 325aa(1) and 325ad(1)(b)),
   which the bank enters per position: the workbook does not run the SEC-SA,
   the SEC-IRBA or the SEC-ERBA. Article 325aa(2) gives that risk weight a
   maturity of one year for the SEC-IRBA and the SEC-ERBA; the bank applies
   it when it fills the column. A non-tranched product of the ACTP takes
   the weight of its credit quality in `DRC_RW`, as a non-securitization
   (Article 325ad(1)(a)).
4. Cap (Article 325aa(3)): outside the ACTP, a tranche whose positions are
   all cash weighs at most its fair value, the absolute value of its net
   market value; `Out_DRC_SEC` marks it `Capped`.
5. Outside the ACTP, the buckets are those of `DRC_SEC_BUCKETS` on `P_DRC`:
   one for corporates and one per asset class and region, 45 in all
   (Article 325aa(4)); a tranche belongs to one bucket, and one the bank
   cannot assign goes to other retail, other wholesale or the rest of the
   world (Article 325aa(5)): that choice is yours.
   Per bucket, `WtS = sum net long / (sum net long + sum |net short|)` and
   `DRC_b = max(sum RW x net long - WtS x sum RW x |net short|, 0)`, as for
   the non-securitizations (Article 325aa(6) and 325y(4)); `DRC_SEC_NCTP` is
   the sum of the buckets (Article 325aa(7)).
6. In the ACTP, each index is a bucket (Article 325ad(2)); a position names
   its index in the column `Bucket`. `WtS` is that of the whole ACTP, not
   of the bucket (Article 325ad(3)), and `DRC_b` is not floored. The total
   is `DRC_SEC_CTP = max(sum over buckets of (max(DRC_b, 0) +
   ACTP_NEGATIVE_FACTOR x min(DRC_b, 0)), 0)`, with `ACTP_NEGATIVE_FACTOR`
   0.5 (Article 325ad(4)).

## 🧩 Residual risk add-on (CRR Article 325u)

`RRAO = sum gross notional x RW x multiplier`, with the risk weight and the
multiplier of the row's category, in `RRAO_RW` on `P_RRAO`. `EXOTIC`, an
exotic underlying, weighs 1.0% and `OTHER`, other residual risks, 0.1%
(Article 325u(3)), both with a multiplier of 1. Five more categories have a
multiplier of 0:

| Category | RW | Rule |
| --- | ---: | --- |
| `REALIZED_VOL` | 1.0% | Instruments that reference future realized volatility, an exotic underlying (Delegated Regulation (EU) 2022/2328): Delegated Regulation (EU) 2026/1221, Article 495p(a), until December 31, 2029 |
| `BERMUDAN` | 0.1% | Options exercisable on a finite set of predetermined dates: Article 495p(b), until December 31, 2029 |
| `CMS_SPREAD` | 0.1% | Options on the difference between two constant maturity swap rates in one currency: Article 495p(c), until December 31, 2029 |
| `EXOTIC_HEDGE`, `OTHER_HEDGE` | 1.0%, 0.1% | Hedges of positions with residual risks of the same type, with the permission of Article 325u(4a), until December 31, 2032 |

Article 495p covers an instrument only when nothing else makes it subject to
the add-on; one that is goes under `EXOTIC` or `OTHER`. The category is an
input: the workbook does not classify instruments and does not check the
permission of Article 325u(4a). `Out_Summary` and `Results` show the add-on
before the multipliers (`RRAO_BEFORE_MULTIPLIER`) next to the applied one
(`RRAO`), so the calculated requirement of the rows with a multiplier of 0
stays visible; Article 325u(4a) asks institutions to report it for the
exempted hedges. The row is one figure for all categories together. When a
transitional rule ends, the multiplier of its category goes back to 1 on
`P_RRAO`.

<a id="bis-check"></a>

## ✅ BIS check

This section is the record of the checks made on the Basel prototype. The
parameters have since moved to the CRR, article by article
([CRR3 differences](crr3-differences.md)), so the corrections in the first
table describe the engine of that time; the FAQ readings of the second table
still apply where the CRR has the same rule.

On 2026-10-17 every parameter and rule of the prototype was compared with the BIS
Basel Framework pages (MAR21 republished 23 March 2026 with FAQ changes only;
MAR22 and MAR23 as of 27 March 2020). The check confirmed the risk weights,
correlations, scenario formulas, curvature rules, DRC and RRAO parameters,
and led to these corrections in this version:

| Item | Correction |
| --- | --- |
| CSR sector table (MAR21.57 Table 5) | Column for bucket 16 added (0% with every bucket); buckets 1-8 vs 17 set to 45% |
| CSR rating factor | 50% only between two buckets of 1-15 with different credit quality; 17 vs 18 is 75% |
| Equity vega liquidity horizon | Index bucket 13 is large cap (20 days), as bucket 12 |
| Vega and curvature correlations | Name only for CSR (no bond/CDS basis), commodity only for commodity (no location) |
| CSR and commodity curvature risk factors | Bond and CDS curves of an issuer, and delivery locations of a commodity, form one risk factor |
| FX specified pairs | First-order crosses of the specified pairs qualify |

On 2026-11-01 I reviewed the 59 FAQs of MAR21, MAR22 and MAR23 in the Basel
Framework MAR standard with FAQs (bis.org, generated 31 October 2026); the
FAQ version of the January 2019 standard (BCBS d457) is no longer published
separately, and its FAQs are part of that text. The implementation already
follows the FAQs on the equity vega liquidity horizons (MAR21.92), the
correlation of inflation curves in one currency (MAR21.47), the bond-CDS
basis (MAR21.9, MAR21.54), the absence of a floor on GIRR and CSR risk
weights (MAR21.8, MAR21.9), the vega correlation (MAR21.94), the cash-equity
maturity (MAR22.16) and conflicting ratings (MAR22.24). The others concern
how a bank computes sensitivities or classifies instruments, which the
workbook takes as inputs. The review led to:

| Item | Change |
| --- | --- |
| Commodity curvature shock (MAR21.23 FAQ1, MAR21.99 FAQ1) | The [curvature input contract](#curvature-input-contract) states the relative shift (#210) |
| CSR curvature floor (MAR21.99 FAQ2) | The contract states the permitted floor at zero and its risk-weight cap (#210) |
| FX currency variants (MAR21.14 FAQ2) | One risk factor per currency, whatever the variant (#210) |
| GIRR vega for inflation and cross-currency basis (MAR21.8 FAQ4) | `INFLATION` and `XCCY` vega risk factors along the option maturity only (#209) |

<a id="interpretations-and-simplifications-to-review"></a>

## 🔎 Interpretations and simplifications to review

1. **GIRR sqrt(2) discretion scope.** Decided on October 27, 2026 (#29,
   item 1) and implemented in #136: MAR21.44 divides "the above risk
   weights", which follow the inflation and cross-currency basis weights of
   MAR21.43, so the discretion divides those weights too. CRR Article
   325ae(3) divides the weights of the most liquid currencies without a
   distinction, and I read it the same way. The second
   [benchmark](evidence/2026-12-11-benchmark-rust-gpl.md) (#446) met an
   implementation that divides only the tenor weights.
2. **Covered bonds.** Under MAR the 1.5% risk weight for covered bonds rated
   AA- or better (MAR21.53 fn 17, bank's discretion) was not modeled (#29,
   item 2; #140). The CRR replaces it (#472): Member State covered bonds are
   bucket 9 (1.0%), and third-country covered bonds are bucket 10 with a risk
   weight per credit quality step, entered as the sub-buckets `10A` (step 1,
   1.5%) and `10B` (steps 2 to 3, 2.5%). The two sub-buckets are aggregated
   in bucket 10; a delta row in bucket 10 without the step is rejected
   (`SBM-CSR-SUBBUCKET`), while vega and curvature rows take `10`, `10A` or
   `10B`. An unrated covered bond may go to bucket 4 when its issuer has
   steps 1 to 3 (Article 325ah(3)): the bank enters that bucket.
3. **FX curvature divisor.** Decided on October 27, 2026 (#29, item 3) and
   implemented in #144: `FX_CURVATURE_DIVISOR` divides only the rows not
   flagged as referencing the reporting currency, and
   `FX_CURVATURE_DIVISOR_ALL`, labeled as needing supervisory approval,
   divides every FX row. The workbook does not check that the curvature
   sensitivities cover all currencies, a condition of that approval.
4. **DRC obligor attributes.** Decided on October 27, 2026 (#29, items 4a
   and 4b) and implemented in #142: an obligor split across buckets is an
   input error, and its positions are skipped; differing credit qualities
   resolve to the worst, with a warning. The full MAR22.24 FAQ procedure for
   several external ratings is not modeled, since the input carries one
   credit quality per position. Blank maturity defaults to one year. Cash
   equity: decided on October 27, 2026 (#29, item 4c) and implemented in
   #134; a maturity other than 0.25 or at least 1 rejects the row.
5. **Binding scenario ties** resolve in the order low, medium, high. Decided
   on October 27, 2026 (#29, item 5) as a reporting convention, not a reading
   of CRR Article 325h(4): the capital is the same, only the reported scenario and its
   breakdown depend on the order. Since #138, `Results` notes a tie and names
   the tied scenarios.
6. **Curvature risk weights** are not used: CVRs are inputs computed by the
   bank. Decided on October 27, 2026 (#29, item 6) and documented in #140:
   the bank's pricing follows the
   [curvature input contract](#curvature-input-contract),
   and the workbook takes no position on whether the sqrt(2) divisions
   reduce the curvature shock.
7. **Securitizations not in the ACTP.** Decided on December 14, 2026 (#538),
   with the readings of CRR Articles 325am to 325ao below. Each is a
   parameter or an input, so none is written in the engine code:
   * the tranche is the qualifier of a row, and the correlation of 40%
     between two different tranches applies to two different qualifiers;
   * the 80% tenor and 99.9% basis correlations multiply the tranche
     correlation, as for non-securitizations (`RHO_TENOR`, `RHO_BASIS`);
   * bucket 25 is added outside the square root for vega and curvature too:
     Article 325ao(2) sits among the delta correlations, while vega takes
     the delta buckets and their `gamma_bc` (Article 325ay(2) and (3)) and
     curvature squares them (Article 325ay(5)). `OTHER_ADDED` `FALSE` keeps
     it inside the square root;
   * vega weighs 100% (Article 325ax(2), Table 1, row `CSR_SEC_NCTP` of
     `VEGA_RW`) and correlates the option maturities with the tranche
     correlation; curvature squares the tranche correlation, and the
     curvature `K_b` of bucket 25 is that of the other-sector buckets
     (Article 325g(5)).
8. **Securitizations in the ACTP.** Decided on December 14, 2026 (#539),
   with the readings of CRR Articles 325ak and 325al below. Each is a
   parameter or an input, so none is written in the engine code:
   * the buckets are the 18 of Table 6 (Article 325ak), not the buckets of
     the non-securitizations that Article 325n(2) names for the delta risk
     factors; the risk weights are those of Table 6;
   * Article 325al(1) applies the correlations of Article 325ai, whose
     name correlation of 35% is set for buckets 1 to 18 of Table 4; I apply
     it to the 18 buckets of Table 6, with the tenor correlation of 65% and
     the bond/CDS basis correlation of 99% (`CSR_SEC_CTP_PARAMS`);
   * Article 325al(2) applies the correlation across buckets of Article
     325aj: the rating factor takes the two credit quality categories of
     Table 6, steps 1 to 10 (buckets 1 to 10; bucket 1 counts with them)
     and steps 11 to 17 (buckets 11 to 17), 50% between them
     (`CSR_SEC_CTP_GAMMA_RATING`), and the sector factor is Table 5, shared
     with the non-securitizations (`CSR_GAMMA_SECTOR`);
   * bucket 18 is an other-sector bucket inside the square root, like
     bucket 18 of the non-securitizations, with 0% to every other bucket;
   * vega weighs 100% (Article 325ax(2), Table 1, row `CSR_SEC_CTP` of
     `VEGA_RW`); a tranche without an implied volatility has no vega row
     (Article 325s), while its delta and curvature apply; curvature squares
     the name correlation;
   * the index treatment of the transitional Article 495t (Delegated
     Regulation (EU) 2026/1221) is not implemented.
9. **Default risk of securitizations.** Decided on December 14, 2026
   (#540), with the readings of CRR Articles 325z to 325ad below. The
   factors and the buckets are parameters (`DRC_SEC_PARAMS`,
   `DRC_SEC_BUCKETS`) and the risk weight of the tranche is an input:
   * a group is a portfolio, a pool, a tranche and a product. Its positions
     name one bucket; a group whose positions name more than one is an input
     error, and its positions are skipped (`DRC-SEC-GROUP-SPLIT`), as for an
     obligor split across buckets;
   * the positions of a group with different risk weights take the highest,
     with a warning (`DRC-SEC-GROUP-WEIGHTS`), as for an obligor with
     different credit qualities;
   * the cap of Article 325aa(3) applies to a group outside the ACTP whose
     positions are all cash, at the absolute value of its net market value.
     A group with a derivative is not capped: the article caps cash
     positions, and a mixed group has no single fair value to cap at. The
     ACTP has no such cap: Article 325ad(1)(b) takes the weights of
     Article 325aa(1), not its cap;
   * the buckets of the ACTP follow the order of their first group on
     `In_DRC_SEC`; the order does not change the total.
