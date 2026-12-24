# 🤝 Contributing to FRTB-SA

[![License: MPL-2.0](https://img.shields.io/badge/license-MPL--2.0-blue)](LICENSE)
[![Stage: prototype](https://img.shields.io/badge/stage-prototype-1D76DB)](docs/ROADMAP.md)

Participation follows the [Code of Conduct](CODE_OF_CONDUCT.md).
Potential vulnerabilities follow [SECURITY.md](SECURITY.md). The editorial
rules and the rules for automated assistants are in [AGENTS.md](AGENTS.md).

Repository setup (milestone 1, v0.1.0 - Repository foundation) is closed, and its branch
`release/v0.0.1` was deleted (#62); its history is on main. The ASA prototype
(milestone 2, v0.2.0 - ASA prototype) closed on November 16, 2026 (#32), and
v0.3.0 - Regulatory baseline and certification scope closed on December 11,
2026 with the first tag, `v0.3.0` (#448), and v0.4.0 - Complete calculation engine on December 17, 2026 with the tag `v0.4.0` (#586). Work for
v0.5.0 - Guided workbook workflow and repository maintenance use
`release/v0.5.0` (#601); `release/v0.1.0`, `release/v0.2.0`, `release/v0.3.0`
and `release/v0.4.0` are obsolete.
Read [scope and decisions](docs/SCOPE.md)
before functional changes. The prototype is on main and release/v0.5.0 with a
committed macro-free template; desktop Excel runs are recorded on `323260b`
and, with the unattended check `tools\Check-FRTB-Excel.cmd` (#274), on
`1badef1`, on `308cbc6`, which also covers the formatting of every sheet
(#206), on `27eb55a`, which also covers the data validation (#348), and on
`a7fa207`, which also covers the start sheet, the navigation bar and the
protection (#347, #349).
Versions and tags follow [Releasing](RELEASING.md).

## Start with an issue

Describe the objective, acceptance criteria, dependencies, affected contracts,
and evidence needed to finish. For a defect, include the source commit,
environment, steps to reproduce, expected behavior, and observed behavior.
For documentation, identify the authoritative document and proposed correction.
For a future calculation change, identify its regulatory source, applicability,
and independently specified expected results.

[Governance](docs/GOVERNANCE.md) owns branch, metadata, review, and completion
rules. [Labels and triage](docs/LABELS.md) owns the label catalogue and priority
definitions. Use the bug, feature, or documentation form in the issue chooser,
which GitHub serves from main. Use the
[PR template](.github/PULL_REQUEST_TEMPLATE.md) for scope, evidence, and the
single merge checklist. API-created issues and PRs must supply the same
information and metadata explicitly: issues have milestones; PRs do not.

## Make a focused change

1. Fetch the repository and branch from `origin/release/v0.5.0` for
   v0.5.0 or maintenance work (#601). Later milestones need
   an explicitly approved integration branch. Confirm the PR base explicitly.
2. Reproduce the problem where applicable and make a focused change.
3. Follow the root editing, ignore, and attribute policies. Do not include
   credentials, client data, local caches, or generated output.
4. Update affected documentation and [CHANGELOG.md](CHANGELOG.md). Write
   repository content in US English.
5. Run checks appropriate to the changed files. Record the exact commands,
   source commit, results, and anything unavailable.
6. Open the PR against that milestone's integration branch, link the issue, explain scope and
   compatibility impact, and include validation and unresolved findings.
   Apply the issue's assignee and one priority label to the PR. Keep the
   milestone on the linked issue only; leave the PR milestone unset.
7. Follow the review and completion procedure in governance.

For example:

```sh
git fetch origin
git switch -c docs/601-release-branch origin/release/v0.5.0
```

Use an imperative commit subject describing the change. Add a body when useful
to explain its reason and validation; distinguish local file checks from
runtime execution. Reference the issue without including private data or
unsupported claims.

## Validation available today

The label maintenance tools use Node.js with built-in fetch support, without
npm dependencies. For label configuration or tooling changes, run from the
repository root:

```sh
node .github/scripts/labels-sync.mjs --self-test
node .github/scripts/labels-sync.mjs --mode validate
node .github/scripts/labels-drift.mjs --self-test
```

For staged changes, check whitespace with `git diff --cached --check`.
For documentation, verify local paths, headings, and commands against the
candidate tree. For ignore or attribute changes, exercise representative
paths with `git check-ignore --no-index` and `git check-attr`.

Run `python tools/check_repository.py` after installing the pinned
`.github/requirements.txt`, `.github/requirements-quality.txt` and
`tests/requirements.txt`; [Repository checks](docs/CI.md) documents its
tracked-file inventory, its quality gates (Ruff, mypy and actionlint),
prerequisites and limits. A gate whose tool is missing is skipped unless
`REQUIRE_QUALITY_TOOLS=1`, as in CI. Run `python -m ruff check --fix tools tests` to fix
import order. Inspect applicable
hosted checks and reviews before merging; no emitted job is not a passing job.

The prototype has a separate suite: `python3 tools/vba_lint.py` and
`REQUIRE_LIBREOFFICE=1 python3 -m pytest tests`, using the pinned dependencies
from both `.github/requirements.txt` and `tests/requirements.txt`. See
[validation](docs/validation.md) for LibreOffice prerequisites and the
separate outstanding Excel evidence.

The VBA modules follow one house style: 80-column comment banners, a
documentation header on every module and procedure, section banners in each
procedure body and statements under one-line intent comments. A procedure
header ends with the `AUTHOR` field, the person responsible for the
procedure, then the `UPDATED` field, the date of its last change in behavior:

```vba
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------
```

A procedure header written or reformatted since #685 ends instead with the
two inline lines of the later house style:

```vba
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------
```

`tools/vba_lint.py` rejects a procedure header without `AUTHOR` right before
`UPDATED`, or without `' Author:` right before `' Updated:`. Keep the date
when a change leaves the behavior as it was.
`tools/build_csv_modules.py` and `tools/build_acceptance_data.py` write both
fields in the modules they generate.

## Compatibility and evidence

State any change to documented inputs, outputs, defaults, errors, file formats,
supported environments, or maintenance behavior. Update callers and relevant
documentation together. Synthetic fixtures must identify their provenance.
Expected calculation results must be independently derived, not generated by
the implementation being tested.

Static checks, runtime tests, independent numerical comparisons, and
methodology review establish different things. The current maintenance
commands do not execute Excel or validate FRTB calculations. A future engine
must define its runtime and evidence contract before claiming support.

Do not disclose suspected vulnerabilities in public issues or PRs. Use
[private vulnerability reporting](https://github.com/danielep71/K-FRTB-ASA/security/advisories/new),
enabled in the [settings baseline](docs/REPOSITORY_SETTINGS.md).
See the dedicated security and conduct policies for reporting and moderation.

## Rights and licenses

Submit only material you have the right to contribute. This project and
contributions to it use the [Mozilla Public License 2.0](LICENSE) (MPL-2.0).
A new file that takes a comment header starts with the MPL-2.0 notice, as the
Python tools do; the notice in the [README](README.md#-license) covers the
other files. Preserve applicable copyright and license notices when
redistributing project material.
