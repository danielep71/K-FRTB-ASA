# Roadmap

This roadmap records the milestone plan approved on October 18, 2026,
from the repository setup to the first certified release. A milestone's due
date on GitHub is a planning target, not a release promise; issue triage
checks each issue's target date against it ([labels and triage](LABELS.md)).
Each milestone after v0.3.0 is created on GitHub
when its predecessor has fixed its scope, as [governance](GOVERNANCE.md)
requires; the issue tracker is authoritative for current progress.

On October 27, 2026 the milestones were renumbered one step up: the setup
milestone, first named v0.0.1, became v0.1.0, and every later milestone moved
with it. The integration branch `release/v0.2.0` superseded `release/v0.1.0`
the same day (#117). `release/v0.3.0` followed when milestone 2 closed on
November 16, 2026 (#342), and `release/v0.4.0` when milestone 3 closed on
December 11, 2026 (#451). Since milestone 5 closed on December 17, 2026,
`release/v0.5.0` is the only integration branch (#601). Dated records
keep the names in effect when they were written.

## 🗺️ Milestone plan

| Milestone | Objective | Exit condition |
| --- | --- | --- |
| ✅ v0.1.0 - Repository foundation | Repository foundations: governance, protections, CI, issue management and the release procedure | Required checks active and release procedure verified; analytics kept separate from the certification path. Closed October 18, 2026 |
| ✅ v0.2.0 - ASA prototype | Consolidate the existing prototype: SBM for the five implemented risk classes, non-securitization DRC and RRAO | Excel build and run documented, sample reconciliation, source round trip verified and limits stated explicitly |
| ✅ v0.3.0 - Regulatory baseline and certification scope | Fix exactly what will be certified: standard and version, any CRR profile, included products, exclusions and interpretations | Approved requirement → source → formula → parameter → test matrix; the methodology decisions the scope needs are resolved; the meaning of certification, the validator's role, the target platform and the supported Excel environments are recorded. Closed December 11, 2026 and tagged `v0.3.0` without this condition ([closeout](evidence/2026-12-11-v0.3.0-closeout.md)) |
| ✅ v0.4.0 - Complete calculation engine | Complete and correct the engine for the approved scope, progressively separating calculation from worksheet access | Every included requirement implemented with independently derived expected values, input/output contracts defined and no known calculation defect open. Closed December 17, 2026 and tagged `v0.4.0` with this condition reached ([closeout](evidence/2026-12-17-v0.4.0-closeout.md)) |
| ✅ v0.5.0 - Guided workbook workflow | Guided workbook use: inputs, parameters, default restore, run, diagnostics and results | Full flow verified in Excel; understandable errors, no stale results, safe application state and documented handling of confidential portfolio data. Closed December 19, 2026 and tagged `v0.5.0` with this condition reached ([closeout](evidence/2026-12-19-v0.5.0-closeout.md)) |
| 🔍 v0.6.0 - Independent validation | Validate formulas, parameters and results through a review independent of the implementation | Intermediate and final results reconciled, official cases where available, independently derived cases, and anomalies resolved or formally excluded from scope |
| 🛡️ v0.7.0 - Operational hardening | Robustness, performance and compatibility on the supported Excel environments | Malformed inputs, representative portfolios, repeated runs, error recovery and agreed run times all pass |
| 📑 v0.8.0 - COREP reporting templates | Fill the COREP templates of the alternative standardized approach from the outputs of the certified engine | The templates in scope and their version identified; every cell mapped to an output and a source; the workbook fills them, checked against independently derived expected values and verified in Excel |
| 📦 v0.9.0 - Release candidate and certification dossier | Freeze the candidate and prepare the certification dossier | Rebuildable package, updated manual and limits, full regression suite on the candidate and final review complete; any later change needs the relevant checks again |
| 🏁 v1.0.0 - First certified release | Approve and publish the first certified version | Methodological, numerical and technical approval on the same commit and workbook; tag, package (rebuildable from template and sources, with recorded digests), evidence and release notes consistent |

v0.8.0 was reserved for an iteration the hardening or validation work might
require. On December 15, 2026 I gave it to the COREP reporting templates,
which enter the v1.0 scope ([#548](https://github.com/danielep71/K-FRTB-ASA/issues/548)): the plan keeps no reserve, and
the due dates of v0.9.0 and v1.0.0 do not change. Independent expected values accompany every calculation increment
from v0.4.0 onward; v0.6.0 is the formal review by someone other than the
implementer, not the first check. Every milestone names its own Excel
evidence, which only a Windows desktop Excel host can produce. Versions,
tags and release evidence follow [Releasing](../RELEASING.md).

## ✅ v0.1.0 - Repository foundation (closed)

[Milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/1) ·
[milestone guide](Milestones/v0.0.1.md) ·
[closeout record](evidence/2026-10-18-setup-closeout.md)

| Issue | Deliverable |
| --- | --- |
| [#1](https://github.com/danielep71/K-FRTB-ASA/issues/1) | Canonical labels, safe reconciliation, drift detection, and triage rules |
| [#2](https://github.com/danielep71/K-FRTB-ASA/issues/2) | Effective GitHub settings, protection, security, required check and review verification |
| [#3](https://github.com/danielep71/K-FRTB-ASA/issues/3) | Project identity, accurate scope, navigation, and starting instructions |
| [#4](https://github.com/danielep71/K-FRTB-ASA/issues/4) | Governance, integration branches, contribution rules, and milestone guide |
| [#5](https://github.com/danielep71/K-FRTB-ASA/issues/5) | Minimal source, test, documentation, and tooling structure |
| [#6](https://github.com/danielep71/K-FRTB-ASA/issues/6) | Issue forms, PR template, and contribution/security policies |
| [#7](https://github.com/danielep71/K-FRTB-ASA/issues/7) | Universal repository-integrity checks and dependency updates |
| [#8](https://github.com/danielep71/K-FRTB-ASA/issues/8) | Release procedure and evidence-based setup closeout |
| [#23](https://github.com/danielep71/K-FRTB-ASA/issues/23) | Traffic history: protected data branch and daily collection |
| [#25](https://github.com/danielep71/K-FRTB-ASA/issues/25) | Label pruning guard |

The milestone closed without a tag or release. No main commit is both
setup-only and complete, so the closed milestone and the closeout record are
the setup baseline.

## 🧪 v0.2.0 - ASA prototype

[Live milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/2) ·
[milestone guide](Milestones/v0.2.0.md) ·
[interim evaluation](evidence/2026-10-27-prototype-evaluation.md) ·
[closeout record](evidence/2026-11-16-prototype-closeout.md) ·
[Excel run](evidence/2026-10-31-excel-run-323260b.md) ·
[Excel check](evidence/2026-11-12-excel-check-1badef1.md),
integration branch `release/v0.2.0` (`release/v0.1.0` until October 27, 2026),
obsolete since the milestone closed on November 16, 2026 (#342).

The table below is the readback of October 27, 2026, kept as it was. Since
then, #20, #30, #79 and #82 have closed with the
[Excel run of October 31, 2026](evidence/2026-10-31-excel-run-323260b.md) on
`323260b`. The unattended check `tools\Check-FRTB-Excel.cmd` (#274) passed
21 of 21 on `1badef1` on November 12, 2026
([Excel check](evidence/2026-11-12-excel-check-1badef1.md)), closing #28, #72
and #85, and 24 of 24 on `308cbc6` on November 15, 2026, with the review of
every sheet (#206, [Excel check](evidence/2026-11-15-excel-check-308cbc6.md)),
25 of 25 on `27eb55a` on November 20, 2026, with the data validation of the
input and parameter sheets (#348, [Excel check](evidence/2026-11-20-excel-check-27eb55a.md)),
and 27 of 27 on `a7fa207` the same day, with the start sheet, the navigation
bar and the protection of the sheets (#347, #349,
[Excel check](evidence/2026-11-20-excel-check-a7fa207.md)).
The [closeout record](evidence/2026-11-16-prototype-closeout.md) of
November 16, 2026 reconciles the milestone's 96 issues and closes #32.

| Issue | State on October 27, 2026 | Deliverable |
| --- | --- | --- |
| [#20](https://github.com/danielep71/K-FRTB-ASA/issues/20) | Open | Excel VBA workbook prototype: SBM (delta, vega, curvature) for five risk classes, DRC non-securitization, RRAO, independent Python reference and reconciliation |
| [#28](https://github.com/danielep71/K-FRTB-ASA/issues/28) | Open | Excel host build, compile, execution and evidence |
| [#30](https://github.com/danielep71/K-FRTB-ASA/issues/30) | Open | Committed template and modules layout; remaining Excel round trip |
| [#32](https://github.com/danielep71/K-FRTB-ASA/issues/32) | Open | Milestone guide, evaluation and evidence closeout |
| [#31](https://github.com/danielep71/K-FRTB-ASA/issues/31) | Closed | Bring `release/v0.1.0` up to date with main and reconcile governance |
| [#40](https://github.com/danielep71/K-FRTB-ASA/issues/40) | Closed | Remaining prototype documentation inconsistencies |
| [#41](https://github.com/danielep71/K-FRTB-ASA/issues/41) | Closed | Reject invalid required parameters; consistent numeric-text parsing |
| [#45](https://github.com/danielep71/K-FRTB-ASA/issues/45) | Closed | Reject blank or invalid parameter-table values and vertex lists; clear outputs on failure |
| [#48](https://github.com/danielep71/K-FRTB-ASA/issues/48) | Closed | Reject blank keys and gaps in required parameter tables |
| [#51](https://github.com/danielep71/K-FRTB-ASA/issues/51) | Closed | Retire the setup line: Dependabot targets and branch guidance |
| [#55](https://github.com/danielep71/K-FRTB-ASA/issues/55) | Closed | This milestone plan |
| [#59](https://github.com/danielep71/K-FRTB-ASA/issues/59) | Closed | Post-closeout documentation consistency |
| [#62](https://github.com/danielep71/K-FRTB-ASA/issues/62) | Closed | Historical setup-branch deletion and corrected guidance |
| [#66](https://github.com/danielep71/K-FRTB-ASA/issues/66) | Closed | Obsolete release-branch lifecycle |
| [#68](https://github.com/danielep71/K-FRTB-ASA/issues/68) | Closed | Remove duplicated AGENTS.md guidance |
| [#72](https://github.com/danielep71/K-FRTB-ASA/issues/72) | Open | VBA synchronization implemented; desktop Excel and Windows verification pending #28 |
| [#76](https://github.com/danielep71/K-FRTB-ASA/issues/76) | Closed | Saved template style and source-build print areas |
| [#77](https://github.com/danielep71/K-FRTB-ASA/issues/77) | Closed | Synchronization-tool documentation |
| [#79](https://github.com/danielep71/K-FRTB-ASA/issues/79) | Open | Read-only export and comparison implemented; actual Excel round trip pending #28/#30 |
| [#82](https://github.com/danielep71/K-FRTB-ASA/issues/82) | Open | Evidence contract and validator implemented; actual Excel bundle pending #28 |
| [#85](https://github.com/danielep71/K-FRTB-ASA/issues/85) | Open | Output-placeholder fix verified in LibreOffice; desktop Excel verification pending #28 |
| [#87](https://github.com/danielep71/K-FRTB-ASA/issues/87) | Closed | Repository-specific comments and supported file policies |
| [#93](https://github.com/danielep71/K-FRTB-ASA/issues/93) | Closed | Maintenance-audit documentation reconciliation |
| [#95](https://github.com/danielep71/K-FRTB-ASA/issues/95) | Closed | Repository references after the rename to K-FRTB-SA |
| [#98](https://github.com/danielep71/K-FRTB-ASA/issues/98) | Closed | Market risk and CVA method maps |
| [#100](https://github.com/danielep71/K-FRTB-ASA/issues/100) | Closed | Project website, live on GitHub Pages |
| [#102](https://github.com/danielep71/K-FRTB-ASA/issues/102) | Closed | Market risk framework diagram as a map of approaches |
| [#104](https://github.com/danielep71/K-FRTB-ASA/issues/104) | Closed | Milestones for issues only |
| [#110](https://github.com/danielep71/K-FRTB-ASA/issues/110) | Closed | Root README brought up to date |
| [#112](https://github.com/danielep71/K-FRTB-ASA/issues/112) | Closed | Documentation aligned with the renumbered milestones |
| [#113](https://github.com/danielep71/K-FRTB-ASA/issues/113) | Closed | Prototype version `0.2.0-prototype` |
| [#115](https://github.com/danielep71/K-FRTB-ASA/issues/115) | Closed | MAR paragraph references corrected |
| [#117](https://github.com/danielep71/K-FRTB-ASA/issues/117) | Closed | Integration moved to `release/v0.2.0` |
| [#118](https://github.com/danielep71/K-FRTB-ASA/issues/118) | Closed | Dependabot targets `release/v0.2.0` |
| [#124](https://github.com/danielep71/K-FRTB-ASA/issues/124) | Closed | Timeout on the LibreOffice install step |
| [#126](https://github.com/danielep71/K-FRTB-ASA/issues/126) | Closed | Preview image version 0.2.0 and README wiki link |

States were read back on October 27, 2026; the live milestone is authoritative.
At that checkpoint main and `release/v0.2.0` both pointed to `46ae228`, after
integrations #123 (version 0.2.0, the branch move and the website) and #128
(install-step timeout, preview image and wiki link). These merges do not
supply desktop Excel evidence. The [milestone guide](Milestones/v0.2.0.md)
and an [interim evaluation](evidence/2026-10-27-prototype-evaluation.md)
exist; the [closeout record](evidence/2026-11-16-prototype-closeout.md)
followed on November 16, 2026 (#32).

I decided the six methodology interpretations of
[#29](https://github.com/danielep71/K-FRTB-ASA/issues/29) on October 27, 2026;
they are implemented (#134, #136, #138, #140, #142, #144) and recorded in the
[methodology](methodology.md#interpretations-and-simplifications-to-review).
They are my readings, not independently reviewed; v0.3.0 reviews them for
the certified scope. The prototype informs the v0.3.0 scope and platform
decisions; it does not complete the later milestones' exit conditions.

## 📐 v0.3.0 - Regulatory baseline and certification scope

[Live milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/3),
integration branch `release/v0.3.0` (#132), which also takes repository
maintenance since milestone 2 closed (#342). It holds the methodology
decisions of
[#29](https://github.com/danielep71/K-FRTB-ASA/issues/29), decided on October
27, 2026 and implemented; its exit condition, including their review for the
certified scope, is in the plan above.

I closed it on December 11, 2026 without that exit condition and tagged it
`v0.3.0`, the first tagged version
([closeout record](evidence/2026-12-11-v0.3.0-closeout.md), #448). Its open
benchmarks against independent implementations (#445, #446) moved to
[v0.4.0 - Complete calculation engine](https://github.com/danielep71/K-FRTB-ASA/milestone/5),
which I created on GitHub the same day with a due date of January 15, 2027 and
the integration branch `release/v0.4.0`. The parts of the v0.3.0 exit
condition not reached have no milestone yet. The milestones keep the order of
the plan above.

## ⚙️ v0.4.0 - Complete calculation engine

[Live milestone](https://github.com/danielep71/K-FRTB-ASA/milestone/5),
integration branch `release/v0.4.0` (#451), due January 15, 2027.

On December 11, 2026 I fixed the scope its exit condition refers to
([scope decisions](SCOPE.md#v1-scope-decisions), #471): securitizations
excluded from v1.0, the regulatory profile the EU CRR3 only, and the
certified engine the Excel/VBA workbook. On December 14, 2026 I revised the
first: securitizations enter v1.0 (#537), in three steps of this milestone
(#538, #539, #540), ahead of the rest of the CSV import (#527 to #529). The traceability matrix, one of
the parts of the v0.3.0 exit condition not reached, moves here as #473.

| Issue | Deliverable |
| --- | --- |
| [#445](https://github.com/danielep71/K-FRTB-ASA/issues/445) | Closed: benchmark against an independent Python implementation; it found #458, fixed |
| [#446](https://github.com/danielep71/K-FRTB-ASA/issues/446) | Closed: benchmark against an independent Rust engine; no bug on my side |
| [#465](https://github.com/danielep71/K-FRTB-ASA/issues/465), [#466](https://github.com/danielep71/K-FRTB-ASA/issues/466) | Closed as not feasible: two further benchmark candidates |
| [#470](https://github.com/danielep71/K-FRTB-ASA/issues/470) | The PR milestone workflow fails to start on pull request events |
| [#471](https://github.com/danielep71/K-FRTB-ASA/issues/471) | The v1.0 scope decisions and the CRR3 sources, recorded |
| [#472](https://github.com/danielep71/K-FRTB-ASA/issues/472) | The engine, parameters and reference moved to the EU CRR3 profile |
| [#473](https://github.com/danielep71/K-FRTB-ASA/issues/473) | Requirement → source → formula → parameter → test [traceability matrix](traceability.md) |
| [#474](https://github.com/danielep71/K-FRTB-ASA/issues/474) | [Input and output contracts](contracts.md) of the workbook, defined and tested: the input sheets, the settings, the parameter tables, the outputs and the `Log` codes |
| [#475](https://github.com/danielep71/K-FRTB-ASA/issues/475) | VBA calculation separated from worksheet access |
| [#491](https://github.com/danielep71/K-FRTB-ASA/issues/491) | Guards for the shapes of the parameter tables that the run did not check: each stops the run with a message of its own |
| [#537](https://github.com/danielep71/K-FRTB-ASA/issues/537) | Securitizations brought into the v1.0 scope, with the two choices that go with them |
| [#538](https://github.com/danielep71/K-FRTB-ASA/issues/538) | CSR securitization not in the correlation trading portfolio: delta, vega, curvature |
| [#539](https://github.com/danielep71/K-FRTB-ASA/issues/539) | CSR securitization in the correlation trading portfolio: delta, vega, curvature |
| [#540](https://github.com/danielep71/K-FRTB-ASA/issues/540) | Default risk charge for securitizations, not in and in the correlation trading portfolio |

The live milestone is authoritative for states.

I closed it on December 17, 2026 with its exit condition reached and tagged it
`v0.4.0` ([closeout record](evidence/2026-12-17-v0.4.0-closeout.md), #586).
The tag also carries the CSV import, the table of currencies and the check of
the cross-currency basis of v0.5.0, and the report of the delivered parameters
of v0.7.0 (#534); those issues stay closed in their own milestones.

## 🗓️ Milestones after v0.4.0

On December 14, 2026 I created the milestones that follow v0.4.0 in the plan
above, with the objective and the exit condition of the plan as their
description:

| Milestone | Due |
| --- | --- |
| [v0.5.0 - Guided workbook workflow](https://github.com/danielep71/K-FRTB-ASA/milestone/7) | February 15, 2027 |
| [v0.6.0 - Independent validation](https://github.com/danielep71/K-FRTB-ASA/milestone/8) | February 26, 2027 |
| [v0.7.0 - Operational hardening](https://github.com/danielep71/K-FRTB-ASA/milestone/9) | March 26, 2027 |
| [v0.8.0 - COREP reporting templates](https://github.com/danielep71/K-FRTB-ASA/milestone/11) | April 30, 2027 |
| [v0.9.0 - Release candidate and certification dossier](https://github.com/danielep71/K-FRTB-ASA/milestone/10) | May 15, 2027 |
| [v1.0.0 - First certified release](https://github.com/danielep71/K-FRTB-ASA/milestone/6) | May 31, 2027 |

I created v0.8.0 on December 15, 2026, when I gave it to the COREP reporting
templates ([#548](https://github.com/danielep71/K-FRTB-ASA/issues/548)). On the same day I renamed v1.0.0 to the name
the plan gives it.

On December 19, 2026 I gave every milestone a title of the form
`vX.Y.Z - Title` and renamed three of them: v0.1.0 to Repository foundation,
v0.4.0 to Complete calculation engine and v0.5.0 to Guided workbook workflow
(#613). The same day I brought v0.6.0 forward from March 15 to February 26,
2027 and v0.7.0 from April 15 to March 26, 2027: v0.4.0 closed a month
before its due date, and the COREP templates of v0.8.0 fill from the
certified engine, so their issues (#550 to #556) now start on March 29,
2027, after v0.7.0, instead of overlapping validation and hardening. The
due dates of v0.5.0, v0.8.0, v0.9.0 and v1.0.0 do not change.

The import of the input sheets from CSV files, in three steps (staging,
validation and commit), comes forward from v0.5.0: its issues
([#524](https://github.com/danielep71/K-FRTB-ASA/issues/524) to
[#529](https://github.com/danielep71/K-FRTB-ASA/issues/529)) stay in that
milestone, and I approved on the same day that their pull requests target
`release/v0.4.0`, so that there is still one integration branch.

I closed v0.5.0 on December 19, 2026, eight weeks before its due date, with
its exit condition reached: the full Excel check on `4baa23d` passed 43 of 43
with the flow of a user, from the sample to the cleared portfolio data
([closeout record](evidence/2026-12-19-v0.5.0-closeout.md), #600). The tag
`v0.5.0` is on `0e72811`, the integration of `release/v0.5.0` into `main`
(#626), and the
[v0.5.0 release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.5.0)
publishes its workbook since December 20, 2026 (#631).
