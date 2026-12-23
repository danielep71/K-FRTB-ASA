# 📚 Documentation index

[![Stage: ASA prototype](https://img.shields.io/badge/stage-ASA_prototype-D93F0B)](ROADMAP.md)

Versioned documentation is authoritative for project contracts and maintenance
procedures. Keep root entry documents linked rather than copying them here.

| Need | Document |
| --- | --- |
| Prototype formulas, parameters and decided interpretations | [Methodology](methodology.md) |
| The theory step by step, with worked numbers from the sample portfolio | [Methodology guide, 78 slides (PDF)](FRTB-SA_methodology_guide.pdf) |
| Using the released workbook, for someone who has only the workbook | [User manual 0.5.0](user-manual/v0.5.0/README.md) (source of the PDF of the release); [0.4.0](user-manual/v0.4.0/README.md) |
| Prototype source, template, build, sheets and inputs | [Workbook guide](workbook-guide.md) |
| Where the EU CRR3 profile differs from the MAR prototype, and the open points | [CRR3 differences](crr3-differences.md) |
| Prototype checks and what is not validated | [Validation](validation.md) |
| Each requirement with its article, formula, parameters, VBA procedure, reference function and tests | [Traceability matrix](traceability.md) |
| Which evidence covers each requirement, and which of it is independent of my reading | [Validation coverage matrix](validation-coverage.md) |
| Every column of the input and output sheets, the rule and the `Log` code of every rejected row, every table of settings and parameters and what stops the run | [Input and output contracts](contracts.md) |
| The format of the CSV files that load the input sheets, and the findings of reading them | [CSV import format](csv/CSV_CONTRACT.md) |
| Where the calculation modules still read or write a worksheet, and the plan that separates them from the sheets | [Worksheet access](sheet-access.md) |
| Benchmark case, comparison method and records against independent implementations | [Benchmark](benchmark.md) |
| Recording and validating an Excel run | [Excel evidence](EXCEL_EVIDENCE.md) |
| Documentation assets and sources | [Assets](assets/README.md) |
| Universal integrity and dependency updates | [🧪 Repository checks](CI.md) |
| Current capability, platform decisions, regulatory-source and validation policy | [Scope](SCOPE.md) |
| Directory ownership, generated files, workbook policy, and evidence | [Repository structure](REPOSITORY_STRUCTURE.md) |
| Current local checkout and verification | [Installation](../INSTALLATION.md) |
| Conduct and moderation | [Code of conduct](../CODE_OF_CONDUCT.md) |
| Security reporting and support | [Security policy](../SECURITY.md) |
| Contribution walkthrough | [Contributing](../CONTRIBUTING.md) |
| Branches, issues, reviews, milestone management, and completion | [Governance](GOVERNANCE.md) |
| Label catalogue and triage searches | [Labels](LABELS.md) |
| Effective GitHub controls | [Repository settings](REPOSITORY_SETTINGS.md) |
| Milestone plan and current workstreams | [Roadmap](ROADMAP.md) |
| Detailed repository-setup milestone | [v0.1.0 - Repository foundation](Milestones/v0.0.1.md) (guide written as v0.0.1) |
| Detailed prototype milestone | [v0.2.0 - ASA prototype](Milestones/v0.2.0.md) |
| Versions, tags and release evidence | [Releasing](../RELEASING.md) |
| Setup closeout evidence | [Setup closeout](evidence/2026-10-18-setup-closeout.md) |
| Prototype evaluation before the Excel run | [Interim evaluation](evidence/2026-10-27-prototype-evaluation.md) |
| First desktop Excel run, on `323260b` | [Excel run](evidence/2026-10-31-excel-run-323260b.md) |
| Unattended Excel check, on `1badef1` | [Excel check](evidence/2026-11-12-excel-check-1badef1.md) |
| Unattended Excel check with the sheet review, on `308cbc6` | [Excel check](evidence/2026-11-15-excel-check-308cbc6.md) |
| Unattended Excel check with the data validation, on `27eb55a` | [Excel check](evidence/2026-11-20-excel-check-27eb55a.md) |
| Unattended Excel check with the start sheet, the navigation bar and the protection, on `a7fa207` | [Excel check](evidence/2026-11-20-excel-check-a7fa207.md) |
| Unattended Excel check with the VBA modules in the house style and the launchers, on `6777292` | [Excel check](evidence/2026-11-26-excel-check-6777292.md) |
| Unattended Excel check with the ribbon stage, the realigned sheet frame and the protection for the interface only, on `6b10581` | [Excel check](evidence/2026-11-28-excel-check-6b10581.md) |
| Unattended Excel check with the header notes, the codes of the findings and the ribbon tab in every build, on `425b49a` | [Excel check](evidence/2026-12-04-excel-check-425b49a.md) |
| Unattended Excel check with the faster notes and bars, the build that makes a new workbook from the template and the synchronization that refuses a workbook open elsewhere, on `bc73dd9` | [Excel check](evidence/2026-12-06-excel-check-bc73dd9.md) |
| Unattended Excel check through the self-hosted runner with the other-sector buckets inside the square root and the pressed sheet buttons, on `92f6bc1` | [Excel check](evidence/2026-12-11-excel-check-92f6bc1.md) |
| Unattended Excel check through the self-hosted runner of the EU CRR3 engine, with the calculation modules that no longer reach a worksheet, on `10734ba` | [Excel check](evidence/2026-12-14-excel-check-10734ba.md) |
| Unattended Excel check through the self-hosted runner on main, with the securitizations, the CSV staging sheets and the Clear inputs command, on `b5186f0` | [Excel check](evidence/2026-12-16-excel-check-b5186f0.md) |
| Unattended Excel check through the self-hosted runner with the flow of a user, the state of the outputs, the cover and the CSV import, on `4baa23d` | [Excel check](evidence/2026-12-19-excel-check-4baa23d.md) |
| Prototype closeout, with the issue reconciliation | [Closeout record](evidence/2026-11-16-prototype-closeout.md) |
| v0.3.0 closeout, the first tagged version, with the issue reconciliation | [Closeout record](evidence/2026-12-11-v0.3.0-closeout.md) |
| v0.4.0 closeout, with the exit condition and the issue reconciliation | [Closeout record](evidence/2026-12-17-v0.4.0-closeout.md) |
| v0.5.0 closeout, with the exit condition and the issue reconciliation | [Closeout record](evidence/2026-12-19-v0.5.0-closeout.md) |
| Recorded changes | [Changelog](../CHANGELOG.md) |

Durable evidence records live in [evidence](evidence/) and milestone guides in
[Milestones](Milestones/). Create further subdirectories, such as architecture,
with their first approved decision or real record. The live issue tracker owns
progress.
