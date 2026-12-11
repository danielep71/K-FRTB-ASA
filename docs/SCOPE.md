# Scope and project decisions

## Current stage

Repository setup (v0.1.0 — Repo setup), the ASA prototype (v0.2.0 — ASA
prototype) and v0.3.0 — Regulatory baseline and certification scope are
closed. v0.3.0 is the first tagged version, without its roadmap exit condition
([closeout](evidence/2026-12-11-v0.3.0-closeout.md), #448). The open work,
starting with the benchmarks (#445, #446), belongs to v0.4.0 — Calculation
engine completion, on release/v0.4.0, which I approved on December 11, 2026
and which also takes repository maintenance (#451).
Main and release/v0.4.0 contain the setup controls, Excel/VBA prototype,
committed macro-free template and independent Python reference.
The setup branch release/v0.0.1 was deleted after the closeout; its history
is on main. No functional release or regulatory certification has been
published. The prototype has run in LibreOffice Calc VBA-compatibility mode,
and two desktop Excel sessions are recorded on one host. The run on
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
sheet buttons (#436, #458, [Excel check](evidence/2026-12-11-excel-check-92f6bc1.md)).

The intended outcome is transparent, testable market risk calculation for
practitioners, developers, validators, researchers and educators.

<a id="v1-scope-decisions"></a>

## v1.0 scope decisions

On December 11, 2026 I decided three questions of the scope that v1.0 will
certify (#471):

| Question | Decision | Consequence |
| --- | --- | --- |
| Securitizations | **Excluded from v1.0.** CSR securitization (non-CTP and CTP) and securitization DRC stay out of the certified scope. | Their rows keep being rejected and logged, never counted as zero. They can be added after v1.0, with their own scope and validation work. |
| Regulatory profile | **The EU CRR3 only.** The certified engine follows the alternative standardized approach of the CRR as amended by CRR3 ([sources](#crr3-sources)). | The Basel MAR21-MAR23 standard stays a reference that the CRR follows, not a profile I certify. Moving the engine, its parameters and the reference from MAR to CRR3 is #472. |
| Engine platform | **The Excel/VBA workbook.** The certified engine is the VBA of the workbook built from `src/workbook` and `src/modules`. | The Python reference (`tests/frtb_reference.py`) stays an independent source of expected values, never the engine. The supported Excel hosts are still to be recorded. |

Until #472 is done, the engine, its parameters, the reference and every
recorded result follow Basel MAR21-MAR23, not CRR3. That covers
[methodology](methodology.md), [validation](validation.md), the
[benchmarks](benchmark.md) (#445, #446), the Excel checks and the closeout
records up to v0.3.0: they describe the Basel MAR prototype, and none of them
is evidence for the CRR3 profile.

## Prototype coverage and boundaries

| Workstream | Implemented prototype scope | Remaining boundary |
| --- | --- | --- |
| SBM | GIRR, CSR non-securitization, equity, commodity and FX; delta, vega, curvature; three correlation scenarios | CSR securitization and CTP excluded from v1.0 (#471); sensitivities/CVRs are inputs, not priced here |
| DRC | Non-securitization JTD, maturity scaling, seniority netting and bucket aggregation | Securitization DRC excluded from v1.0 (#471): `In_DRC` cannot identify one, so it must not be entered; the DRC readings of #29 are decided and implemented (#134, #142) |
| RRAO | Gross notional with exotic/other residual-risk weights | Eligibility remains an input contract, not an instrument classifier |
| Validation | Independently derived Python reference, hand-calculated cases, LibreOffice reconciliation and desktop Excel runs on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9` and `92f6bc1` | Other Excel versions and regional settings, an independent review of the #29 readings (v0.3.0) and production-scale performance are not established |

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
build path; runs of it are recorded on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9` and `92f6bc1`, on one host. LibreOffice
execution is a distinct compatibility runtime.

| Decision or evidence | Current record and remaining work |
| --- | --- |
| Long-term engine language/runtime and supported platforms | Excel/VBA, decided on December 11, 2026 (#471), informed by the [prototype closeout](evidence/2026-11-16-prototype-closeout.md) (#32); the supported Excel hosts are not recorded yet |
| Regulatory profile | The EU CRR3 only, decided on December 11, 2026 (#471, [sources](#crr3-sources)); the engine still follows the Basel MAR21-MAR23 prototype baseline of the methodology until #472 |
| Initial products/risk classes | Prototype coverage above; securitizations excluded from v1.0 (#471): CSR securitization rows rejected, securitization DRC not identifiable on `In_DRC` |
| Inputs, units, signs, identifiers and outputs | Workbook guide and methodology; the #29 interpretations are decided and implemented, and v0.3.0 reviews them for the certified scope |
| Expected-value provenance/tolerances | Independent Python reference, hand-calculated cases and validation record |
| Host execution/export and release packaging | Excel runs recorded on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9` and `92f6bc1` (#28, #72, #85, #206, #347, #348, #349; round trip #30 closed; unattended check #274), setup release procedure #8 and prototype closeout #32 |

Maintenance tooling uses Node built-ins and Python with a pinned CI parser;
the prototype test environment has its own packages. These are documented in
[Repository checks](CI.md) and do not select the long-term engine platform.
[Governance](GOVERNANCE.md) assigns current work and repository maintenance
to release/v0.4.0, milestone v0.4.0 (#451); release/v0.1.0, release/v0.2.0
and release/v0.3.0 are obsolete since their milestones closed, and the setup branch release/v0.0.1 was
deleted (#62). Source and evidence placement follow the
[structure policy](REPOSITORY_STRUCTURE.md).

## Source and validation policy

Start from primary sources and distinguish their roles:

- The [BIS Basel Framework market risk standard](https://www.bis.org/committees/bcbs/basel-framework/standard/mar)
  provides the Basel reference structure. MAR20 covers the standardized
  approach structure, MAR21 the sensitivities-based method, MAR22 default
  risk, and MAR23 the residual risk add-on.
- [EUR-Lex's January 1, 2026 consolidated CRR text](https://eur-lex.europa.eu/eli/reg/2013/575/2026-01-01/eng)
  is an initial EU research reference, not a selected implementation baseline
  or a statement that all provisions apply on the same date. Review the
  underlying Official Journal acts, amendments, delegated/implementing acts,
  and applicable transition dates when defining an EU profile.

<a id="crr3-sources"></a>

### CRR3 sources

The register of the acts that make up the CRR3 profile, with the fields the
policy below requires, is being verified for #471.

These reference entry points were checked on October 17, 2026. Their presence
does not establish the project's regulatory applicability or completeness.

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

## Data and use boundaries

Use synthetic datasets and examples only. Do not commit client portfolios,
real counterparty identifiers, confidential positions, credentials, or
production exports. Future fixtures must document their origin and usage
rights. A regulatory example must be cited and its redistribution conditions
respected.

The prototype is an evaluation tool and supports no regulatory
reporting or production capital determination. Internal-model calculations,
pricing engines, live market-data ingestion and regulatory reporting templates
are outside the approved prototype scope. The [project website](WEBSITE.md)
describes the project; it does not run the engine. Additional
capabilities require their own explicit scope and validation work.
