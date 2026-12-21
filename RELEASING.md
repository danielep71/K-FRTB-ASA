# 🚀 Releasing

[![Versioning: SemVer](https://img.shields.io/badge/versioning-SemVer-1f3a5f)](#version-convention)
[![Published release: v0.5.0](https://img.shields.io/badge/published%20release-v0.5.0-217346)](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.5.0)
[![License: MPL-2.0](https://img.shields.io/badge/license-MPL--2.0-blue)](LICENSE)

This procedure covers versions, the changelog, integration into main, tags
and the evidence each stage needs. [Governance](docs/GOVERNANCE.md) owns
branches and milestones; this document owns what turns a milestone into a
version.

<a id="current-stage"></a>

## 📍 Current stage

**v0.5.0 is the latest tagged version.** The annotated tag `v0.5.0` is on
`0e72811`, the main commit that integrates its closeout (#626), validated with
the full Excel check ([closeout](docs/evidence/2026-12-19-v0.5.0-closeout.md), #600).
It is a prototype on the EU CRR3 profile, and its milestone, v0.5.0 - Guided
workbook workflow, closed with its roadmap exit condition reached. Its tag
message, written before the release, says that no GitHub release or workbook
is published.

**The [v0.5.0 GitHub release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.5.0) is the latest published
release**, on December 20, 2026. It carries the production workbook
`K-FRTB-ASA_0.5.0.xlsm`, built from the tagged commit by the
[recorded run](docs/EXCEL_EVIDENCE.md#recorded-run), with `SHA256SUMS.txt`.
The user manual `K-FRTB-ASA_User_Manual_0.5.0.pdf` is added after
publication with a checksum file of its own, `SHA256SUMS-manual.txt`
([source](docs/user-manual/v0.5.0/README.md), #634), as the manual of 0.4.0
was.

**v0.4.0 is the second tagged version.** The annotated tag `v0.4.0` is on
the main commit that integrates its closeout, validated with the full Excel
check ([closeout](docs/evidence/2026-12-17-v0.4.0-closeout.md), #586).
It is a prototype on the EU CRR3 profile, and its milestone, v0.4.0 -
Complete calculation engine, closed with its roadmap exit condition reached.
Its changelog section also holds the work of v0.5.0 and v0.7.0 done ahead of
plan, because the tag carries the whole tree. Its tag message, written before
the release, says that no GitHub release or workbook is published.

**The [v0.4.0 GitHub release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.4.0) was the first published
release**, on December 17, 2026. It carries the production workbook
`K-FRTB-ASA_0.4.0.xlsm`, built from the tagged commit by the
[recorded run](docs/EXCEL_EVIDENCE.md#recorded-run), with `SHA256SUMS.txt`.
The user manual `K-FRTB-ASA_User_Manual_0.4.0.pdf` was added after
publication with a checksum file of its own, `SHA256SUMS-manual.txt`
([source](docs/user-manual/v0.4.0/README.md), #590). The tag and its sources
are unchanged.

**v0.3.0 is the first tagged version.** The annotated tag `v0.3.0` is on
`6b7148f`, the main commit that integrates its closeout (#450), validated
before the tag ([closeout](docs/evidence/2026-12-11-v0.3.0-closeout.md), #448). It is a
prototype on Basel MAR21-MAR23: its changelog section holds every change since
the setup. The milestone closed without its roadmap exit condition.

Before it, no version was tagged. v0.1.0, first named v0.0.1, is the
**repository setup baseline**: labels, governance, settings, forms, CI and
traffic analytics. It is not a working or regulatory-validated calculator.
v0.2.0 is the Excel/VBA **ASA prototype**; its LibreOffice evidence exists,
and desktop Excel sessions are recorded on one host, among them a run with both
round trips on `323260b` ([Excel run](docs/evidence/2026-10-31-excel-run-323260b.md))
and the unattended check `tools\Check-FRTB-Excel.cmd` (#274) on `1badef1`,
21 of 21 PASS ([Excel check](docs/evidence/2026-11-12-excel-check-1badef1.md)),
and on `308cbc6`, 24 of 24 PASS with the formatting review of every sheet
(#206, [Excel check](docs/evidence/2026-11-15-excel-check-308cbc6.md)), and on
`27eb55a`, 25 of 25 PASS with the data validation of the input and parameter
sheets (#348, [Excel check](docs/evidence/2026-11-20-excel-check-27eb55a.md)), and on
`a7fa207`, 27 of 27 PASS with the start sheet, the navigation bar and the
protection of the sheets (#347, #349, [Excel check](docs/evidence/2026-11-20-excel-check-a7fa207.md)). I decided its six
methodology interpretations (#29) on October 27, 2026, and they are
implemented; they are not independently reviewed, and v0.3.0 reviews them for
the certified scope under the [roadmap](docs/ROADMAP.md).

The milestones were renumbered one step up on October 27, 2026, and the
workbook reports the matching version `0.2.0-prototype` (#113). Dated records
keep the names and versions in effect when they were written.

<a id="version-convention"></a>

## 🔢 Version convention

| Item | Convention | Example |
| --- | --- | --- |
| Version number | [Semantic Versioning](https://semver.org/) `MAJOR.MINOR.PATCH`; before 1.0.0, MINOR marks a functional stage and PATCH a maintenance increment | `0.2.0`, `0.2.1` |
| Pre-release | SemVer pre-release identifier | `0.2.0-prototype` |
| Milestone | Version plus a short title | `v0.2.0 - ASA prototype` |
| Integration branch | `release/` plus the tag name; `release/v0.2.0` superseded `release/v0.1.0`, named before the renumbering (#117), and is obsolete since milestone 2 closed (#342), as are `release/v0.3.0` since milestone 3 closed (#451) and `release/v0.4.0` since milestone 5 closed (#601) | `release/v0.5.0` |
| Tag | `v` plus the version, annotated, on a main commit | `v0.2.0` |
| Archive tag | A name that says which frozen state it keeps, annotated, on a main commit; it marks a state that later work replaces, not a version | `basel-mar-final` |
| Changelog section | Version and release date | `## [0.2.0] - YYYY-MM-DD` |

One convention applies to every line. Do not tag a version without the `v`
prefix, reuse a number or a name, or tag a release branch. The archive tag
`basel-mar-final` keeps the last Basel MAR21-MAR23 state of the engine,
`c8131e7`, before #472 moves it to the EU CRR3: the engine, its expected
values and the evidence of that state, the benchmarks #445 and #446 and the
Excel check of `92f6bc1`, which has the same `src/`.

## 📌 Version source

- **The tag** is the authoritative record of a released version once it
  exists. Tags `v*` and the archive tags `basel-*` are protected against
  update, deletion and force pushes ([settings](docs/REPOSITORY_SETTINGS.md));
  a wrong tag is corrected by a new PATCH version, never by moving it.
- **The changelog** section heading must name the same version and date.
- **The workbook** reports its own version in `APP_VERSION`
  (`src/modules/CORE_Config.bas`); it must equal the tagged version, or carry
  the same version with a pre-release identifier, when a workbook version is
  tagged.

## 📝 Changelog

[CHANGELOG.md](CHANGELOG.md) collects integrated changes under
`[Unreleased]`. When a release is explicitly requested, a task PR moves the
entries that belong to that version into a dated version section. Main can
carry work from more than one line: move only the entries of the released
milestone and leave the others under `[Unreleased]`.

## 🔀 Integration and tagging

1. **Task PRs** squash-merge into the integration branch of their issue's
   milestone after the required `Repository integrity` check and the
   applicable checks pass and review findings are resolved.
2. **Milestone closeout**: the closeout issue reconciles every issue and PR
   and links the evidence below. Closing the milestone does not merge main,
   create a tag or publish a release.
3. **Integration into main** happens only on explicit request,
   through a release-to-main PR with a merge commit. While work continues,
   main is then brought back into the release branch through a reviewed
   merge-commit PR; the branch is never fast-forwarded directly. Once its
   milestone is closed and fully integrated, the branch is obsolete and is
   deleted under the [release-branch lifecycle](docs/GOVERNANCE.md#release-branch-lifecycle).
4. **Tag candidate**: the main commit whose whole tree both satisfies the
   version's contents rule below and carries the version's completion
   record and dated changelog section. On explicit request, a task PR
   dates the section and it reaches main through step 3. A tag exposes the
   entire tree, so release notes can neither exclude files from it nor add
   the missing closeout to it. Git source archives of the tag omit only the
   `export-ignore` paths in `.gitattributes` (`.gitattributes`, `.gitignore`,
   `.editorconfig` and `.github/`), as [Installation](INSTALLATION.md) notes.
   - If no main commit meets both conditions, there is no tag candidate.
     The version is then recorded by its closed milestone and closeout
     record. Tagging it needs a separate explicit decision on how a complete
     candidate is prepared and validated.
5. **Validate the exact candidate**: run the stage's checks on a fresh
   checkout of that commit and confirm that the hosted `Repository integrity`
   run passed on it. Record the commands, results and run URL in the closeout
   or release notes. Evidence from another commit does not count.
6. **Tag**: on explicit request, create an annotated tag on the
   validated candidate, then push it:

   ```sh
   git fetch origin
   git tag -a v0.2.0 <candidate-commit> -m "v0.2.0 - ASA prototype"
   git push origin v0.2.0
   ```

7. **GitHub release** (on request): create it from the tag as a **draft**,
   attach the assets, then publish it. Attach a workbook only when the
   version's evidence covers it. For v0.4.0 the assets were:
   * `K-FRTB-ASA_X.Y.Z.xlsm`: the production workbook
     `dist\K-FRTB-ASA-production.xlsm` of the
     [recorded run](docs/EXCEL_EVIDENCE.md#recorded-run) on the tagged
     commit, renamed, after its round trip gave `RESULT=PASS` with
     `binding=VERIFIED`;
   * `SHA256SUMS.txt`: its SHA-256, in `sha256sum` format;
   * `K-FRTB-ASA_User_Manual_X.Y.Z.pdf`: built from `docs/user-manual/vX.Y.Z/`
     with the command of that folder's README.

   The notes link the closeout issue and evidence, give the totals of the
   sample portfolio, the evidence on the tagged commit and the known limits.
   Once a release is published, an asset is never replaced: a file added
   later, as the manual of 0.4.0, gets a checksum file of its own and a line
   in the notes. Download the published workbook, check it against
   `SHA256SUMS.txt` and run the sample portfolio once before announcing it.

**The setup milestone has no tag candidate.** Main carried the prototype
(#39) before the setup closeout:
- `7ee0ced` (#36), the last setup-only main commit, predates the closeout:
  it has no release procedure or closeout record, and its documents still
  describe completed controls as pending.
- Every later main commit carries the prototype source and template.

The setup baseline is recorded by the closed v0.1.0 - Repository foundation milestone and the
[setup closeout record](docs/evidence/2026-10-18-setup-closeout.md). The
tag was deferred on October 18, 2026.

## 📦 Contents and evidence by stage

| Stage | Release contents | Evidence required before tagging |
| --- | --- | --- |
| Setup (v0.1.0) | Source tree only; no binaries or workbooks | Closeout issue with merged PRs, green `Repository integrity` and label-drift runs, live settings readback, fresh-checkout verification and metadata audit |
| Prototype (v0.2.x) | Source tree and the committed macro-free template; no built `.xlsm` | Setup evidence, plus the LibreOffice reconciliation suite, Excel host build, compile and regression evidence (#28), the Excel round trip (#30) and the methodology interpretations decided and documented (#29; reviewed for the certified scope in v0.3.0) |
| Functional releases | Defined by the milestone that introduces them | Prototype evidence, plus independent benchmarks, the supported-host matrix and any packaging approved in [Scope](docs/SCOPE.md) |

Evidence is bound to a commit: it names the PR or commit, commands, results,
hosted run URLs, the settings readback date and anything not run. Static
checks do not prove runtime or numerical correctness, and LibreOffice runs
are not Excel evidence. Never fabricate workbook or Excel results.

## 🚫 Not part of a release

A tag or release does not change repository visibility, publish a website or
certify regulatory compliance. Each of those needs a separate explicit decision.
