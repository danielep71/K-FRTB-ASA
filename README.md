<div align="center">

# 📈 K-FRTB-ASA

### FRTB standardized approach for market risk in Excel VBA

**EU CRR3 · Sensitivities-based method · Default risk charge · Residual risk add-on · Reconciled with an independent reference · No real portfolio data**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-source_first-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#quick-start)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#quick-start)
[![Framework](https://img.shields.io/badge/Framework-EU_CRR3-1f3a5f?style=for-the-badge)](docs/methodology.md)
[![Status](https://img.shields.io/badge/Status-Prototype_0.5.0-D93F0B?style=for-the-badge)](#status)
[![Reconciliation](https://img.shields.io/badge/Reconciliation-LibreOffice_checked-2ea44f?style=for-the-badge)](docs/validation.md)
[![Excel evidence](https://img.shields.io/badge/Excel_evidence-recorded_4baa23d-2ea44f?style=for-the-badge)](docs/evidence/2026-12-19-excel-check-4baa23d.md)
[![License](https://img.shields.io/badge/License-MPL--2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

[![Last commit](https://img.shields.io/github/last-commit/danielep71/K-FRTB-ASA?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/K-FRTB-ASA/commits)
[![P1 issues](https://img.shields.io/github/issues/danielep71/K-FRTB-ASA/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/K-FRTB-ASA/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/K-FRTB-ASA/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/K-FRTB-ASA/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/K-FRTB-ASA/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/K-FRTB-ASA/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/K-FRTB-ASA?style=flat-square&color=bf8700)](https://github.com/danielep71/K-FRTB-ASA/stargazers)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-FRTB-ASA%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](docs/TRAFFIC_HISTORY.md#badges)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-FRTB-ASA%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](docs/TRAFFIC_HISTORY.md#badges)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-FRTB-ASA%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](docs/TRAFFIC_HISTORY.md#badges)

<br>

**No add-in · No external reference · No DLL · No installer · Reviewable source for every calculation**

[Website](https://danielep71.github.io/K-FRTB-ASA/)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/K-FRTB-ASA/wiki)
&nbsp;·&nbsp;
[Quick start](#quick-start)
&nbsp;·&nbsp;
[How a run works](#how-a-run-works)
&nbsp;·&nbsp;
[Workbook](#workbook)
&nbsp;·&nbsp;
[Validation](#validation)
&nbsp;·&nbsp;
[Limitations](#limitations)
&nbsp;·&nbsp;
[Methodology](docs/methodology.md)
&nbsp;·&nbsp;
[Scope](docs/SCOPE.md)

---

<p align="center">
  <img width="100%"
       alt="K-FRTB-ASA: total capital of the sample portfolio, SBM by correlation scenario and by risk class"
       src="docs/assets/FRTB_social_preview.png">
</p>

---

</div>

<a id="status"></a>

> [!IMPORTANT]
> **Version 0.5.0 is a prototype**, tagged `v0.5.0`. It closes the
> [v0.5.0 - Guided workbook workflow](https://github.com/danielep71/K-FRTB-ASA/milestone/7)
> milestone with its exit condition reached
> ([closeout](docs/evidence/2026-12-19-v0.5.0-closeout.md), #600): the outputs
> say when they no longer match the workbook, the delivered settings can be
> restored, the portfolio data can be cleared, and the flow of a user is
> checked in desktop Excel. `v0.4.0` closed the
> [v0.4.0 - Complete calculation engine](https://github.com/danielep71/K-FRTB-ASA/milestone/5)
> milestone ([closeout](docs/evidence/2026-12-17-v0.4.0-closeout.md), #586).
> It implements the standardized approach for market risk of the EU CRR3 in
> Excel VBA, with parameters checked against the CRR text
> ([differences from Basel](docs/crr3-differences.md)), and every output is
> reconciled with an independent Python reference. The first tagged version,
> `v0.3.0`, follows Basel MAR21-MAR23
> ([closeout](docs/evidence/2026-12-11-v0.3.0-closeout.md), #448).
> v1.0 will certify the Excel/VBA workbook on the EU CRR3 profile, with
> securitizations included since #537 (#538, #539, #540) and the COREP
> reporting templates (#548)
> ([scope](docs/SCOPE.md#v1-scope-decisions)).
> **Desktop Excel runs are recorded on one host**, from the first run on `323260b`
> ([evidence](docs/evidence/2026-10-31-excel-run-323260b.md)) to the
> unattended check `tools\Check-FRTB-Excel.cmd` (#274). The last recorded check
> is on `4baa23d`, 43 of 43, the first with the flow of a user (#600)
> ([evidence](docs/evidence/2026-12-19-excel-check-4baa23d.md)); the
> [v0.5.0 closeout](docs/evidence/2026-12-19-v0.5.0-closeout.md#-evidence) lists
> the checks of the milestone, and the tag records the full check of its own
> commit. The [v0.5.0 release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.5.0) carries the
> production workbook built on the tagged commit and its user manual. No
> result is validated for regulatory use ([validation](docs/validation.md)).

> [!NOTE]
> The macro-enabled workbook is **not stored in the repository**.
> `tools/Build-Workbook.ps1` builds it from the macro-free template
> `src/workbook/FRTB_Template.xlsx` and the exported VBA in `src/modules`, and
> `tools/Sync-FRTB-VBA.ps1` updates the VBA of a workbook you already built.
> The template itself is generated from those modules, so every line of
> calculation code and every default parameter is reviewable in a pull request.

## ✨ What this project is

**FRTB-SA** supports transparent implementation, benchmarking and validation
of the **Fundamental Review of the Trading Book standardized approach**. The
standardized approach sets the own-funds requirement for market risk as the
sum of three parts:

```text
Capital = SBM + DRC + RRAO
SBM     = max over {low, medium, high} correlation scenarios of
          sum over risk classes of (delta + vega + curvature)
```

Until December 31, 2029 the EU rules multiply the SBM by 0.9 and let an
institution apply its own multiplier to the total; both are parameters of the
workbook ([methodology](docs/methodology.md)).

**K-FRTB-ASA** is the workbook prototype. You enter sensitivities and
positions; the engine nets them per risk factor, applies the risk weights and
correlations of each bucket, aggregates across buckets under three correlation
scenarios and writes every intermediate result. It is built for market risk
practitioners, model developers, validators, researchers and educators who
need to **check** an FRTB-SA number:

- each bucket's `Kb` and `Sb`, the curvature scenario chosen and every use of
  the alternative `Sb` are visible on `Out_Buckets`;
- each obligor's net jump-to-default and each bucket's hedge benefit ratio are
  visible on `Out_DRC`, and each securitization tranche's on `Out_DRC_SEC`;
- every rejected input row is listed on `Log` with the reason, never counted
  as zero;
- every parameter sits on an editable `P_*` sheet next to its CRR article.

| Area | Status |
| --- | --- |
| Label catalogue, reconciliation, and drift detection | Implemented |
| Repository protection and security baseline | Configured and verified (#2) |
| Universal integrity gate | Implemented and required on main and release branches (#7, #2) |
| Sensitivities-based method (SBM) | Prototype: GIRR, CSR non-securitization, CSR securitization not in and in the ACTP, equity, commodity, FX; delta, vega, curvature |
| Default risk charge (DRC) | Prototype: non-securitizations; securitizations not in and in the ACTP |
| Residual risk add-on (RRAO) | Prototype |
| Independent benchmarks and runtime evidence | Python reference reconciled with the VBA run in LibreOffice; desktop Excel runs recorded on `323260b` ([evidence](docs/evidence/2026-10-31-excel-run-323260b.md)) `1badef1` ([evidence](docs/evidence/2026-11-12-excel-check-1badef1.md)) `308cbc6` ([evidence](docs/evidence/2026-11-15-excel-check-308cbc6.md)), `27eb55a` ([evidence](docs/evidence/2026-11-20-excel-check-27eb55a.md)) `a7fa207` ([evidence](docs/evidence/2026-11-20-excel-check-a7fa207.md)) `15bcf82` ([evidence](docs/evidence/2026-11-20-excel-check-15bcf82.md)), `6777292` ([evidence](docs/evidence/2026-11-26-excel-check-6777292.md)) `6b10581` ([evidence](docs/evidence/2026-11-28-excel-check-6b10581.md)), `425b49a` ([evidence](docs/evidence/2026-12-04-excel-check-425b49a.md)) `bc73dd9` ([evidence](docs/evidence/2026-12-06-excel-check-bc73dd9.md)), `92f6bc1` ([evidence](docs/evidence/2026-12-11-excel-check-92f6bc1.md)), `10734ba` ([evidence](docs/evidence/2026-12-14-excel-check-10734ba.md)), `b5186f0` ([evidence](docs/evidence/2026-12-16-excel-check-b5186f0.md)) and `4baa23d` ([evidence](docs/evidence/2026-12-19-excel-check-4baa23d.md)) |
| Excel round trip and evidence tooling | One-step recorder, read-only VBA export, source comparison and evidence validator; both round trips passed in Excel on `323260b`, `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `15bcf82`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d` (#28, #30). The unattended check (#274) passed in Excel on `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d` |
| Market risk and CVA method maps | Five diagrams in [`docs/assets/market-risk/`](docs/assets/market-risk/README.md) (#98, #102) |
| Issue-only milestones | PR milestones removed automatically (#104) |

---

## 🎯 Core capabilities

| Area | Capability |
| --- | --- |
| Risk classes | GIRR, CSR non-securitization, CSR securitization not in and in the ACTP, equity, commodity, FX |
| SBM measures | Delta, vega and curvature; netting per risk factor; other-sector buckets as a simple sum within the bucket, with a gamma of 0% across buckets; securitization bucket 25 added outside the square root |
| Correlation scenarios | Low, medium and high for every `rho` and `gamma` (squared for curvature); SBM = max of the three totals |
| Settings | sqrt(2) for the most liquid GIRR currencies and FX pairs, on by default (CRR Articles 325ae(3) and 325av(4)); FX curvature divisor 1.5 for options not referencing the reporting currency, or for all FX with supervisory approval |
| DRC | Non-securitization JTD, maturity scaling, obligor netting by seniority, hedge benefit ratio per bucket; securitization JTD netted per tranche, with the risk weight of the tranche as an input, outside the ACTP per bucket and in the ACTP per index |
| RRAO | Exotic (1.0%) and other (0.1%) residual risks, with a multiplier per category |
| Input validation | Unknown risk classes, buckets, tenors and sub-types (including a vega or curvature sub-type the risk class does not define), ratings and seniorities, non-numeric amounts and the reporting currency as an FX bucket are rejected and logged |
| Parameters | Nine `P_*` sheets with CRR article references, checked against the CRR text on 2026-12-12 ([sources](docs/crr3-differences.md#sources-and-version)) |
| Testing | Hand-calculated formula tests, an independent Python reference, headless LibreOffice runs of the VBA, an in-workbook regression test, in-workbook acceptance checks, a static VBA lint, and offline tests of the sync, export-comparison, evidence and unattended-check tools |
| Deployment | Plain exported VBA; no add-in, COM component, DLL or extra VBA reference |

---

<a id="quick-start"></a>

# ⚡ Quick start

To use the released workbook without building it, download
`K-FRTB-ASA_0.5.0.xlsm` and `SHA256SUMS.txt` from the
[0.5.0 release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.5.0), compare the hash and unblock the
file, then go to [section 3](#3-run):

```powershell
(Get-FileHash .\K-FRTB-ASA_0.5.0.xlsm -Algorithm SHA256).Hash.ToLower()
Unblock-File .\K-FRTB-ASA_0.5.0.xlsm
```

It is a production workbook, without the test modules. The user manual of the
release, `K-FRTB-ASA_User_Manual_0.5.0.pdf`, describes it. The steps below
build the workbook from source.

## 1. Clone and check

Work integrates on **`release/v0.5.0`**, for **v0.5.0 - Guided workbook workflow** and repository maintenance, which I approved on December 17, 2026
(#601). `release/v0.4.0` carried v0.4.0 - Complete calculation engine,
tagged `v0.4.0` on December 17, 2026 (#586). The earlier release branches are obsolete and their history is
on main. See [branch governance](docs/GOVERNANCE.md).

```sh
git clone --branch release/v0.5.0 https://github.com/danielep71/K-FRTB-ASA.git
cd K-FRTB-ASA
python3 tools/vba_lint.py
```

Use a clone, not **Download ZIP**: a clone checks the VBA out with the CRLF
line endings the VBA editor expects. The full test suite needs LibreOffice
and Python packages; see [validation](docs/validation.md). Maintenance checks are described in [Installation](INSTALLATION.md) and
[Repository checks](docs/CI.md); they include labels, configuration,
whitespace and local documentation targets.

## 2. Build the workbook

1. In Excel, enable **Trust access to the VBA project object model**.
2. From the repository root, in PowerShell:

   ```powershell
   powershell -ExecutionPolicy Bypass -File tools\Build-Workbook.ps1 -RunTests
   ```

3. Open `dist\K-FRTB-ASA.xlsm`, then run **Debug → Compile VBAProject** in the
   VBA editor (**Alt+F11**).

`-Production` leaves out the test modules. Double-clicking
`tools\Build-Workbook.cmd` runs the same build without a PowerShell prompt.
`tools\Update-Workbook-ASA.cmd` first updates the checkout to a branch
(`main` by default), keeps a copy of the existing workbook, then builds a
development workbook with `-RunTests -Force`.
The manual import is described in the
[workbook guide](docs/workbook-guide.md#building-the-workbook-windows-excel).

To update the VBA of a workbook you already built, drag it onto
`tools\Sync-FRTB-VBA.cmd` for the checkout, or onto
`tools\Sync-FRTB-VBA-Downloads.cmd` for modules in a downloads folder; see
[updating an existing workbook](docs/workbook-guide.md#updating-an-existing-workbook).

## 3. Run

The workbook ships with a synthetic sample portfolio. On **Control**, click
**Run FRTB-ASA**: Results, the `Out_*` sheets and Log are rewritten. Then click
**Run regression test**: `Test_Expected` compares 55 results with the values
of the independent reference and shows PASS or FAIL per item. The regression
test is in development builds only; a `-Production` build leaves out the
test modules, the button and the **Test** group of the ribbon (#597).

<a id="how-a-run-works"></a>

## 🔄 How a run works

```text
Control + P_*  ──►  load settings and parameters
In_Delta       ──►  validate, net per risk factor ──► WS = RW x s ──► Kb, Sb ──► across buckets ─┐
In_Vega        ──►  validate, net per risk factor ──► WS = RW x s ──► Kb, Sb ──► across buckets ─┼─► SBM per scenario
In_Curvature   ──►  validate, net per risk factor ──► CVR up/down ──► Kb, Sb ──► across buckets ─┘
In_DRC         ──►  JTD, maturity scaling, seniority netting ──► HBR ──► DRC per bucket
In_DRC_SEC     ──►  JTD, maturity scaling, tranche netting ──► HBR ──► DRC per bucket or index
In_RRAO        ──►  gross notional x RW
                    ──►  Results, Out_Summary, Out_RiskClass, Out_Buckets, Out_DRC, Out_DRC_SEC, Log
```

<a id="workbook"></a>

## 🗂️ Workbook

Every sheet carries the same frame: the product name in gold on a black bar,
the sheet title on a blue bar and a one-line subtitle. Tabs are colored by
role.

| Tab | Sheets | Content |
| --- | --- | --- |
| 🟦 Navy | `README` | In-workbook guide |
| 🟨 Gold | `Control`, `In_Delta`, `In_Vega`, `In_Curvature`, `In_DRC`, `In_DRC_SEC`, `In_RRAO`, `P_*` | Settings, inputs and parameters; cream cells are meant to be edited |
| 🟪 Purple | `Import_Delta`, `Import_Vega`, `Import_Curvature`, `Import_DRC`, `Import_DRC_SEC`, `Import_RRAO` | Staging sheets of the CSV import: the records of a file as text, before they reach an input sheet |
| 🔷 Blue | `Results`, `Out_Summary`, `Out_RiskClass`, `Out_Buckets`, `Out_DRC`, `Out_DRC_SEC`, `Log` | Outputs, rewritten on every run |
| 🟩 Green | `Test_Expected` | Regression test of the sample portfolio |

In desktop Excel, after a run of the sample portfolio, with the navigation bar
and the sheets protected (check of December 4, 2026 on `425b49a`):

| Results | Control |
| --- | --- |
| <img src="docs/assets/screenshots/check-425b49a-results.png" alt="Results sheet after a run of the sample portfolio" width="420"> | <img src="docs/assets/screenshots/check-425b49a-control.png" alt="Control sheet with the run settings" width="420"> |
| **In_Delta** | **P_CSR** |
| <img src="docs/assets/screenshots/check-425b49a-in-delta.png" alt="In_Delta sheet with the sample delta sensitivities" width="420"> | <img src="docs/assets/screenshots/check-425b49a-p-csr.png" alt="P_CSR sheet with the credit spread buckets and correlations" width="420"> |

The [record of that check](docs/evidence/2026-12-04-excel-check-425b49a.md#-sheet-pictures-347-363)
links a screenshot of every one of the 23 sheets.

<a id="validation"></a>

## 🧪 Validation

| Check | What it shows |
| --- | --- |
| VBA static lint | `Option Explicit`, module names and banners, no undeclared identifiers, no cross-module use of private procedures |
| Hand-calculated tests | The reference reproduces small examples worked from the CRR articles, including the points where the profile differs from Basel MAR |
| Parameter spot check | The `P_*` sheets equal an independently typed list of the regulatory values |
| VBA reconciliation | The VBA, run headless in LibreOffice, reproduces every output of the Python reference, with and without the settings, and logs every invalid row |
| In-workbook regression | 76 items PASS |
| Acceptance checks | `TEST_Acceptance` passes in LibreOffice; with its Excel-only checks, it passed in desktop Excel on `1badef1`, `308cbc6`, `27eb55a`, `a7fa207`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d` through `tools\Check-FRTB-Excel.cmd` |

Static checks, runtime execution, independent numerical comparison and
methodology review establish different things. The
[validation record](docs/validation.md) lists the commands and, explicitly,
what is **not** validated yet.

<a id="limitations"></a>

## ⚠️ Limitations

- Desktop Excel runs are recorded on `323260b`, `1badef1`, `308cbc6`,
  `27eb55a`, `a7fa207`, `15bcf82`, `6777292`, `6b10581`, `425b49a`, `bc73dd9`, `92f6bc1`, `10734ba`, `b5186f0` and `4baa23d`, on one host. Changes after `4baa23d`, other Excel
  versions and other regional settings
  are untested in Excel, and LibreOffice's VBA support is not Excel's.
- Securitization DRC positions go on `In_DRC_SEC`, never on `In_DRC`, and
  the bank enters the risk weight of each tranche in the non-trading book:
  the workbook does not run the SEC-SA, the SEC-IRBA or the SEC-ERBA. The
  CSV import of `In_DRC_SEC` comes with the second part of #540.
- Sensitivities and CVRs are inputs: the workbook does not price instruments.
- The nine [interpretations](docs/methodology.md#interpretations-and-simplifications-to-review)
  listed in the methodology are my readings, implemented: six decided on
  October 27, 2026 (#29), the seventh, the eighth and the ninth on December 14, 2026 (#538, #539, #540). They are not independently reviewed; v0.3.0
  reviews them for the certified scope.
- No regulatory compliance, verified capital calculation or production
  readiness is claimed. Keep examples and datasets synthetic: never submit
  client, counterparty, position or credential data.

## 📚 Documentation and project tracking

| Need | Start here |
| --- | --- |
| Formulas, parameters, interpretations, the BIS check of the prototype | [Methodology](docs/methodology.md) |
| Source layout, build, sheets, inputs, running | [Workbook guide](docs/workbook-guide.md) |
| Automated checks and what is not validated | [Validation](docs/validation.md) |
| Each requirement with its article, formula, parameters, VBA procedure, reference function and tests | [Traceability matrix](docs/traceability.md) |
| Which evidence covers each requirement, and which of it is independent of my reading | [Validation coverage matrix](docs/validation-coverage.md) |
| Every column of the input and output sheets, the rule and the `Log` code of every rejected row, every table of settings and parameters and what stops the run | [Input and output contracts](docs/contracts.md) |
| Where the calculation modules still read or write a worksheet, and the plan that separates them from the sheets | [Worksheet access](docs/sheet-access.md) |
| Recording a desktop Excel run and validating the record | [Excel evidence](docs/EXCEL_EVIDENCE.md) |
| Market risk and CVA method maps | [Diagrams](docs/assets/market-risk/README.md) |
| Guided pages on the regulation and the workbook | [Wiki](https://github.com/danielep71/K-FRTB-ASA/wiki) |
| Local setup and verification commands | [Installation](INSTALLATION.md) |
| Source, tests, generated files, and evidence placement | [Repository structure](docs/REPOSITORY_STRUCTURE.md) |
| Universal maintenance CI and dependency updates | [Repository checks](docs/CI.md) |
| Aggregate traffic history and collection readiness | [Traffic history](docs/TRAFFIC_HISTORY.md) |
| Conduct and reporting | [Code of conduct](CODE_OF_CONDUCT.md) |
| Private security reporting | [Security policy](SECURITY.md) |
| Documentation index | [Documentation](docs/README.md) |
| Functional scope, platform decisions, and validation policy | [Scope](docs/SCOPE.md) |
| Milestone plan from setup to the first certified release | [Roadmap](docs/ROADMAP.md) |
| Label usage, issue priorities, and metadata checks | [Labels and triage](docs/LABELS.md) |
| How to contribute | [Contributing](CONTRIBUTING.md) |
| Development branches and integration | [Governance](docs/GOVERNANCE.md) |
| Effective repository controls | [Settings baseline](docs/REPOSITORY_SETTINGS.md) |
| Recorded changes | [Changelog](CHANGELOG.md) |
| Prototype backlog | [v0.2.0 - ASA prototype milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/2) |
| Regulatory baseline and certification scope | [v0.3.0 milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/3) |
| Closed setup baseline | [v0.1.0 - Repository foundation milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/1) and [closeout record](docs/evidence/2026-10-18-setup-closeout.md) |
| Privately report a potential vulnerability | [Private vulnerability reporting](https://github.com/danielep71/K-FRTB-ASA/security/advisories/new) |

Every issue must have **one priority label**, a milestone, and an assignee.
P1 is reserved for confirmed calculation bugs. Pull requests link to their
issue and carry no milestone (#104).

## 📜 Regulatory basis and evidence

The methodology follows the alternative standardized approach of the CRR as
amended by CRR3 (Articles 325c to 325ay, with Delegated Regulations (EU)
2022/2058 and 2026/1221), the only profile of v1.0. The
[differences](docs/crr3-differences.md) from Basel MAR21-MAR23, which the
engine followed up to the tag `basel-mar-final`, are listed one by one.
Each implemented rule carries its article reference; a link to a regulation
is not proof that an implementation matches it.
[Scope](docs/SCOPE.md#source-and-validation-policy) defines the source and
independent-validation policy.

Setup work and the prototype are integrated on main. Repository setup
closeout is #8 and the release procedure is in [Releasing](RELEASING.md);
the prototype closeout is #32, with its
[closeout record](docs/evidence/2026-11-16-prototype-closeout.md). Traffic history is collecting daily
(#23).

## 🏷️ Project name

The documentation uses **FRTB-SA**, with the standard acronym FRTB, and the
workbook is branded **K-FRTB-ASA**. The GitHub repository has the same name,
**K-FRTB-ASA**, since November 11, 2026 (#261). It was created as
**MKT-FTRB-SA**, with the letters of FRTB transposed, and was named
**K-FRTB-SA** from October 26, 2026 (#95). GitHub redirects the old
repository URLs, but not the old website address; links and clones should
use the new name.

## 📄 License

Copyright 2026 Daniele Penza.

This project is distributed under the [Mozilla Public License 2.0](LICENSE)
(MPL-2.0). A file without a notice of its own, such as a VBA module, the
workbook template or a document, is covered by this notice:

> This Source Code Form is subject to the terms of the Mozilla Public License,
> v. 2.0. If a copy of the MPL was not distributed with this file, You can
> obtain one at https://mozilla.org/MPL/2.0/.

Releases up to 0.5.0 were published under the MIT License and stay available
under it. Some files are adapted from another project, also under the
MPL-2.0; [THIRD_PARTY_NOTICES.txt](docs/licenses/THIRD_PARTY_NOTICES.txt)
lists them.

Maintained by [Daniele Penza](https://github.com/danielep71).
