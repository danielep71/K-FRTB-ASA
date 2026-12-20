# Scope and project decisions

## Current stage

Repository setup (v0.1.0 - Repository foundation), the ASA prototype
(v0.2.0 - ASA prototype), v0.3.0 - Regulatory baseline and certification
scope, v0.4.0 - Complete calculation engine and v0.5.0 - Guided workbook
workflow are closed. v0.3.0 is the first tagged version, without its roadmap
exit condition ([closeout](evidence/2026-12-11-v0.3.0-closeout.md), #448).
v0.4.0 is tagged with its exit condition reached, and its tag also carries
work of v0.5.0 and v0.7.0 done ahead of plan
([closeout](evidence/2026-12-17-v0.4.0-closeout.md), #586). v0.5.0 is tagged
with its exit condition reached: the flow of a user is checked in desktop
Excel as one sequence ([closeout](evidence/2026-12-19-v0.5.0-closeout.md), #600).
The work of v0.4.0 was integrated through release/v0.4.0, approved on
December 11, 2026 (#451); release/v0.5.0, which I approved on December 17,
2026, took v0.5.0 and repository maintenance (#601).
Main and release/v0.5.0 contain the setup controls, Excel/VBA prototype,
committed macro-free template and independent Python reference.
The setup branch release/v0.0.1 was deleted after the closeout; its history
is on main. The [v0.5.0 GitHub release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.5.0)
publishes the prototype workbook, built on the tagged commit, and its user
manual (#631, #634), as the
[v0.4.0 release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.4.0)
did (#590); neither is a functional release, and no
regulatory certification has been published. The prototype has run in LibreOffice Calc VBA-compatibility mode,
and desktop Excel sessions are recorded on one host. The run on
`323260b` ([Excel run](evidence/2026-10-31-excel-run-323260b.md)) covers both
builds, both compilations, the regression test and both round trips. The
unattended check `tools\Check-FRTB-Excel.cmd` (#274) on `1badef1`
([Excel check](evidence/2026-11-12-excel-check-1badef1.md)) repeats them and adds the
acceptance checks, the `-FromSource` and `-Template` builds, the Trust Center
error path and the synchronization: 21 of 21 PASS. On `308cbc6` it passed 24
of 24, with the sheet checks and pictures of the formatting review (#206,
[Excel check](evidence/2026-11-15-excel-check-308cbc6.md)), on `27eb55a` 25 of
25, with the data validation of the input and parameter sheets (#348,
[Excel check](evidence/2026-11-20-excel-check-27eb55a.md)), and on `a7fa207` 27 of
27, with the start sheet, the navigation bar and the protection of the sheets
(#347, #349, [Excel check](evidence/2026-11-20-excel-check-a7fa207.md)), and on `6777292` 28 of
28, after every VBA module was reformatted in the house style and the launchers were
added (#374, #386, [Excel check](evidence/2026-11-26-excel-check-6777292.md)), and on
`6b10581` 33 of 33, with the ribbon stage, the realigned sheet frame and the
protection for the interface only (#353, #398-#405, [Excel check](evidence/2026-11-28-excel-check-6b10581.md)), and
on `425b49a` 35 of 35, with the header notes, the codes of the findings and the ribbon
tab in every build (#346, #411-#415, [Excel check](evidence/2026-12-04-excel-check-425b49a.md)), and
on `bc73dd9` 35 of 35, with the build that makes a new workbook from the template and the
synchronization that refuses a workbook open elsewhere (#425, #427, #428, [Excel check](evidence/2026-12-06-excel-check-bc73dd9.md)), and
on `92f6bc1` 37 of 37, with the other-sector buckets inside the square root and the pressed
sheet buttons (#436, #458, [Excel check](evidence/2026-12-11-excel-check-92f6bc1.md)), and
on `10734ba` 37 of 37, on the EU CRR3 engine with the calculation modules that no longer
reach a worksheet (#472, #475, [Excel check](evidence/2026-12-14-excel-check-10734ba.md)), and
on `b5186f0` 37 of 37, with the securitizations, the CSV staging sheets and the Clear inputs
command (#516, #526, #537-#540, [Excel check](evidence/2026-12-16-excel-check-b5186f0.md)), and
on `4baa23d` 43 of 43, with the flow of a user, the state of the outputs, the cover and the CSV
import (#529, #596, #600, #611, [Excel check](evidence/2026-12-19-excel-check-4baa23d.md)).

The intended outcome is transparent, testable market risk calculation for
practitioners, developers, validators, researchers and educators.

<a id="v1-scope-decisions"></a>

## v1.0 scope decisions

On December 11, 2026 I decided three questions of the scope that v1.0 will
certify (#471). On December 14, 2026 I revised the first: securitizations
enter v1.0 (#537). On December 15, 2026 I added a fourth: the COREP reporting
templates enter v1.0 (#548).

| Question | Decision | Consequence |
| --- | --- | --- |
| Securitizations | **In v1.0, since December 14, 2026 (#537).** On December 11 I had excluded them (#471); I revised it so that the certified engine covers the whole alternative standardized approach of Chapter 1a. Three steps bring them: CSR securitization not in the ACTP (#538), CSR securitization in the ACTP (#539) and the default risk charge for securitizations (#540). | #538 and #539 are merged: `CSR_SEC_NCTP` and `CSR_SEC_CTP` rows are calculated. With #540 the securitization DRC positions go on their own sheet, `In_DRC_SEC`, outside and inside the ACTP; `In_DRC` stays for non-securitizations, so do not enter a securitization there. The CSV import of `In_DRC_SEC` comes with the second part of #540. |
| COREP reporting templates | **In v1.0, since December 15, 2026 (#548).** The workbook will fill the COREP templates of the alternative standardized approach from the outputs of the certified engine. Milestone v0.8.0 brings them. | The workbook fills no template yet. The issues of v0.8.0 identify the templates and the version of the reporting framework in force, map every cell to an output and a source, and add the expected values and the Excel evidence, as for the rest of v1.0. |
| Regulatory profile | **The EU CRR3 only.** The certified engine follows the alternative standardized approach of the CRR as amended by CRR3 ([sources](#crr3-sources)). | The Basel MAR21-MAR23 standard stays a reference that the CRR follows, not a profile I certify. #472 moved the engine, its parameters and the reference from MAR to CRR3; the [differences](crr3-differences.md) are listed one by one. |
| Engine platform | **The Excel/VBA workbook.** The certified engine is the VBA of the workbook built from `src/workbook` and `src/modules`. | The Python reference (`tests/frtb_reference.py`) stays an independent source of expected values, never the engine. The supported Excel hosts are still to be recorded. |

Two choices go with the securitizations (#537):

- **The default risk weight of a securitization is an input.** Article
  325aa(1) multiplies the net JTD by 8% of the risk weight that the exposure
  has in the non-trading book, following the hierarchy of approaches of Part
  Three, Title II, Chapter 5 (SEC-IRBA, SEC-SA, SEC-ERBA). That weight is
  calculated tranche by tranche and cannot be a fixed parameter, so the
  workbook takes it as an input per position, checks it and uses it; it does
  not derive it. The one-year maturity of Article 325aa(2) belongs to that
  calculation and is the bank's. Article 325ad(1)(b) uses the same weight for
  tranched products of the ACTP.
- **The residual risk of the ACTP is entered on `In_RRAO`.** Article
  325u(2)(b)(ii) makes the positions of the ACTP instruments bearing other
  residual risks, with the weight of 0.1% of Article 325u(3)(b); their hedges
  are not. They are entered on `In_RRAO` under `OTHER`, as any other such
  instrument: no new code.

Since #472 the engine, its parameters and the reference follow CRR3; the tag
`basel-mar-final` holds the last Basel MAR21-MAR23 state. Every result
recorded before #472 follows Basel MAR: the
[benchmarks](benchmark.md) (#445, #446), the Excel checks and the closeout
records up to v0.3.0 describe the Basel MAR prototype, and none of them is
evidence for the CRR3 profile.

## Prototype coverage and boundaries

| Workstream | Implemented prototype scope | Remaining boundary |
| --- | --- | --- |
| SBM | GIRR, CSR non-securitization, CSR securitization not in the ACTP (#538) and in the ACTP (#539), equity, commodity and FX; delta, vega, curvature; three correlation scenarios | Sensitivities/CVRs are inputs, not priced here |
| DRC | Non-securitization JTD, maturity scaling, seniority netting and bucket aggregation; securitizations outside the ACTP and in the ACTP on `In_DRC_SEC` (#540), with the risk weight of the tranche as an input | The DRC readings of #29 are decided and implemented (#134, #142); the securitization readings are interpretation 9 |
| RRAO | Gross notional with exotic/other residual-risk weights | Eligibility remains an input contract, not an instrument classifier |
| Validation | Independently derived Python reference, hand-calculated cases, LibreOffice reconciliation and desktop Excel runs on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d` | Other Excel versions and regional settings, an independent review of the #29 readings (v0.3.0) and production-scale performance are not established |

Coverage and data contracts are detailed in [methodology](methodology.md),
[workbook guide](workbook-guide.md) and [validation](validation.md). Each
increment needs observable input/output contracts, rejection behavior and
independently specified expected values; prototype coverage is not complete
regulatory applicability.

## Platform and environment

**The Excel/VBA workbook is the engine that v1.0 will certify** (decided on
December 11, 2026, #471, [above](#v1-scope-decisions)). The approved layout places a committed macro-free template under
src/workbook and production/workbook modules under src/modules (#30/#34).
This is no approval of production support, an Excel-certified host matrix or
public workbook distribution. Windows desktop Excel/PowerShell is the target
build path; runs of it are recorded on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d`, on one host. LibreOffice
execution is a distinct compatibility runtime.

| Decision or evidence | Current record and remaining work |
| --- | --- |
| Long-term engine language/runtime and supported platforms | Excel/VBA, decided on December 11, 2026 (#471), informed by the [prototype closeout](evidence/2026-11-16-prototype-closeout.md) (#32); the supported Excel hosts are not recorded yet |
| Regulatory profile | The EU CRR3 only, decided on December 11, 2026 (#471, [sources](#crr3-sources)); the engine follows it since #472 ([differences](crr3-differences.md)), and the tag `basel-mar-final` holds the last Basel MAR21-MAR23 state |
| Initial products/risk classes | Prototype coverage above; securitizations in v1.0 since #537, brought by #538, #539 and #540 |
| Inputs, units, signs, identifiers and outputs | Workbook guide and methodology; the #29 interpretations are decided and implemented, and v0.3.0 reviews them for the certified scope |
| Expected-value provenance/tolerances | Independent Python reference, hand-calculated cases and validation record |
| Host execution/export and release packaging | Excel runs recorded on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d` (#28, #72, #85, #206, #347, #348, #349; round trip #30 closed; unattended check #274), setup release procedure #8 and prototype closeout #32 |

Maintenance tooling uses Node built-ins and Python with a pinned CI parser;
the prototype test environment has its own packages. These are documented in
[Repository checks](CI.md) and do not select the long-term engine platform.
[Governance](GOVERNANCE.md) assigns current work and repository maintenance
to release/v0.5.0, milestone v0.5.0 (#601); release/v0.1.0, release/v0.2.0,
release/v0.3.0 and release/v0.4.0 are obsolete since their milestones closed, and the setup branch release/v0.0.1 was
deleted (#62). Source and evidence placement follow the
[structure policy](REPOSITORY_STRUCTURE.md).

## Source and validation policy

Start from primary sources and distinguish their roles:

- The [BIS Basel Framework market risk standard](https://www.bis.org/committees/bcbs/basel-framework/standard/mar)
  provides the Basel reference structure. MAR20 covers the standardized
  approach structure, MAR21 the sensitivities-based method, MAR22 default
  risk, and MAR23 the residual risk add-on.
- The CRR as amended by CRR3 is the EU profile v1.0 will certify. The
  [register of its acts](#crr3-sources) below lists the Official Journal
  acts, the delegated acts that supplement them and the application dates.
  A consolidated CRR text on EUR-Lex is a reading aid only: it states that it
  has no legal effect, so implement from the acts it consolidates.

I checked the BIS entry point on October 17, 2026 and the CRR3 register on
December 11, 2026. Their presence does not establish the project's regulatory
applicability or completeness.

Before implementing a rule, record its issuer, title, direct URL, chapter or
article, publication/version date, effective/application date, retrieval date,
profile, and interpretation assumptions. Retain amendment history and map
implemented behavior to specific source provisions. Keep Basel and
jurisdiction profiles explicit; do not silently mix parameters or assumptions
from different versions or regimes. Resolve material interpretation questions
before marking the corresponding calculation complete.

Expected results must come from published examples or a separately derived
calculation with documented independence. Never obtain the expected value by
running the implementation under test. Define intermediate checks, units,
tolerances, edge cases, rejected inputs, and provenance before asserting a
benchmark passes. Tie execution evidence to the exact reviewed source.

Distinguish static checks, actual runtime execution, independent numerical
comparison, and methodology review. A passing repository workflow does not
establish correct capital calculations. Future releases must state which of
these activities were performed and which remain incomplete.

<a id="crr3-sources"></a>

### CRR3 sources

I retrieved every act below on December 11, 2026 and read it in full from the
Publications Office repository that EUR-Lex serves its documents from; the
links are the EUR-Lex identifiers of the same Official Journal documents. The
Publications Office index I searched covered acts up to December 10, 2026.
The issuer is the European Parliament and the Council for the two regulations
and the European Commission for every delegated regulation.

**Profile.** EU CRR3: the CRR, Part Three, Title IV, Chapter 1a (alternative
standardized approach, Articles 325c to 325ay), as it applies from January 1,
2027, the date from which Article 520a requires institutions to apply it. The
supplementing acts below are part of the profile. #472 maps each implemented
rule to its article and records the interpretation assumptions.

| Act | Role in the profile | Dates |
|---|---|---|
| [Regulation (EU) No 575/2013](https://eur-lex.europa.eu/eli/reg/2013/575/oj/eng) (CRR) | The regulation the profile implements. The latest consolidated text, [dated January 1, 2027](https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX:02013R0575-20270101), includes every amendment up to Delegated Regulation (EU) 2026/1221. | OJ L 176, June 27, 2013 |
| [Regulation (EU) 2024/1623](https://eur-lex.europa.eu/eli/reg/2024/1623/oj/eng) (CRR3) | Replaces the market risk rules of the CRR, including Chapter 1a and Article 461a. A corrigendum was published in the Official Journal on April 16, 2025. | Adopted May 31, 2024; OJ L of June 19, 2024; in force July 9, 2024; applies from January 1, 2025, with some points from July 9, 2024 |
| [Delegated Regulation (EU) 2024/2795](https://eur-lex.europa.eu/eli/reg_del/2024/2795/oj/eng) | Under Article 461a(2)(b), inserts Article 520a and postpones the market risk rules to January 1, 2026. | OJ L of October 31, 2024; applies from January 1, 2025 |
| [Delegated Regulation (EU) 2025/1496](https://eur-lex.europa.eu/eli/reg_del/2025/1496/oj/eng) | Replaces Article 520a and postpones the market risk rules to January 1, 2027. This uses the full two years Article 461a(2)(b) allows; I found no later postponement. | OJ L of September 19, 2025; applies from January 1, 2026 |
| [Delegated Regulation (EU) 2021/424](https://eur-lex.europa.eu/eli/reg_del/2021/424/oj/eng) | Adds the technical specifications the approach lacked (curvature, risk weights, correlations, FX base currency, collective investment undertakings). Its provisions remain in the consolidated Chapter 1a beside the CRR3 text. | OJ L 84, March 11, 2021; applies from September 30, 2021 |
| [Delegated Regulation (EU) 2026/1221](https://eur-lex.europa.eu/eli/reg_del/2026/1221/oj/eng) | Temporary measures until December 31, 2029 (Articles 495i to 495v). For this approach, institutions **shall** apply a multiplier of 0.9 to the sensitivities-based method result (Article 495s), a multiplier of 0 to the residual risk add-on of three instrument types (Article 495p) and a divisor of 99.1% to the EU ETS commodity tenor correlation (Article 495r). They **may** use a maturity derogation for default risk equity positions (Article 495q), reliefs for collective investment undertakings (Article 495o), the index treatment for correlation trading positions (Article 495t), and a bank-specific multiplier (Article 495v). | OJ L of September 11, 2026; applies from January 1, 2027 |
| [Delegated Regulation (EU) 2022/2058](https://eur-lex.europa.eu/eli/reg_del/2022/2058/oj/eng) | Lists the most liquid currencies and currency pairs that Articles 325ae and 325av refer to, and defines small and large market capitalization for equity. | OJ L 276, October 26, 2022 |
| [Delegated Regulation (EU) 2022/1622](https://eur-lex.europa.eu/eli/reg_del/2022/1622/oj/eng) | Emerging markets and advanced economies for the equity buckets (Article 325ap(3)). | OJ L 244, September 21, 2022 |
| [Delegated Regulation (EU) 2022/2257](https://eur-lex.europa.eu/eli/reg_del/2022/2257/oj/eng) | Calculation of gross jump-to-default amounts for default risk (Article 325w(8)). | OJ L 299, November 18, 2022 |
| [Delegated Regulation (EU) 2022/2328](https://eur-lex.europa.eu/eli/reg_del/2022/2328/oj/eng) | Exotic underlyings and instruments bearing residual risks (Article 325u(5)). | OJ L 308, November 29, 2022 |
| [Delegated Regulation (EU) 2023/1577](https://eur-lex.europa.eu/eli/reg_del/2023/1577/oj/eng), amended by [Delegated Regulation (EU) 2025/878](https://eur-lex.europa.eu/eli/reg_del/2025/878/oj/eng) | FX and commodity risk of non-trading book positions. | OJ L 193, August 1, 2023; amendment OJ L of May 8, 2025 |
| [Delegated Regulation (EU) 2025/1265](https://eur-lex.europa.eu/eli/reg_del/2025/1265/oj/eng) | Main risk driver of a position, used by the eligibility thresholds (Article 325a(2)). | OJ L of October 14, 2025 |

For the last six acts the table gives only the publication; #472 records their
application dates with the rules that use them.

Where Chapter 1a puts each component:

| Component | Articles |
|---|---|
| Scope and structure | 325c |
| Sensitivities-based method | 325d to 325k |
| Risk factors and sensitivities | 325l to 325t (credit spread for securitizations: 325n) |
| Residual risk add-on | 325u |
| Default risk | 325v to 325ad (non-securitizations: 325w to 325y; securitizations: 325z to 325ad) |
| Risk weights and correlations | 325ae to 325ay (securitizations: 325ak to 325ao) |

The securitization articles are in v1.0 since #537 ([decisions](#v1-scope-decisions)); #538, #539 and #540 implement them.

Open points that #472 resolves before marking a calculation complete (the
[CRR3 differences](crr3-differences.md#open-points) record the decisions on
the others):

- The mandatory transitional rules of Delegated Regulation (EU) 2026/1221
  (Articles 495p, 495r and 495s) are part of the profile for every calculation
  date up to December 31, 2029, so #472 implements them. Of its optional
  reliefs, the engine offers Articles 495q and 495v (decided on December 12,
  2026).
- Mandates not yet adopted as delegated acts on December 10, 2026: the EBA
  final drafts on the residual risk add-on hedge exemption (EBA/RTS/2024/20)
  and on structural FX positions (EBA/RTS/2025/09), the supervisory
  assessment methodology of Article 325c(8), which the EBA postponed, and the
  hypothetical portfolios of collective investment undertakings of
  Article 325j(7), for which I found no draft.
- I found no separate act on curvature, on sensitivity calculation or on
  specified currencies; the currency lists come through Delegated
  Regulation (EU) 2022/2058.

## Data and use boundaries

Use synthetic datasets and examples only. Do not commit client portfolios,
real counterparty identifiers, confidential positions, credentials, or
production exports. Future fixtures must document their origin and usage
rights. A regulatory example must be cited and its redistribution conditions
respected.

The prototype is an evaluation tool and supports no regulatory
reporting or production capital determination. Internal-model calculations,
pricing engines and live market-data ingestion are outside the approved
prototype scope. The COREP reporting templates enter v1.0 with milestone
v0.8.0 (#548); until then the workbook fills none. The [project website](WEBSITE.md)
describes the project; it does not run the engine. Additional
capabilities require their own explicit scope and validation work.
