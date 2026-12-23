# 🧪 Repository checks and dependency updates

[![Scope: maintenance](https://img.shields.io/badge/checks-repository_maintenance-1D76DB)](../tools/check_repository.py)

## Run the same check locally

Use a Git clone, Python 3.12 or newer, Node.js with built-in fetch, and Git.
Install the three hashed requirements files in a local environment:

```sh
python3 -m venv .venv-ci
.venv-ci/bin/python -m pip install -r .github/requirements.txt -r .github/requirements-quality.txt -r tests/requirements.txt
.venv-ci/bin/python tools/check_repository.py
```

The quality gates need the second and third files and
[actionlint](#quality-gates-219). Without a tool, a local run skips its gate
and prints `SKIP`; set `REQUIRE_QUALITY_TOOLS=1` to fail instead, as CI does.

On Windows use `.venv-ci\Scripts\python` instead of `.venv-ci/bin/python`.
Run from the repository root. Stage new source and documentation before running
the command: it inspects paths returned by `git ls-files`, using their current
working-tree contents. It checks committed files even when the diff is empty.
It does not stage, commit, change labels, read secrets, or contact GitHub.
Installing the package requires access to the package registry; validation
after installation and all maintenance fixtures are offline.

## What the gate checks

- All tracked JSON and YAML parse successfully, with duplicate keys rejected.
  GitHub's YAML `on` key remains text. Workflow files have basic structural
  checks and external step actions use full commit SHAs. This is not complete
  GitHub Actions or issue-form schema validation.
- Every workflow declares top-level `permissions`, every job sets
  `timeout-minutes`, and every `actions/checkout` step sets
  `persist-credentials: false`. A job may hold a write permission only if it is
  listed in `WRITE_ALLOWED` of `tools/check_repository.py`, for that scope:
  `labels-sync.yml` `reconcile` (`issues`), `traffic-export.yml` `export`
  (`contents`) and `alert` (`issues`), and `pr-milestones.yml` `reconcile`
  (`pull-requests`).
  Workflow-level permissions and `write-all` count too. The label
  reconciliation must keep its default-branch condition, and the PR milestone
  workflow must follow its [standard](#issue-only-milestones). No workflow may
  start on `pull_request_target`.
- Tracked text has a final newline and no accidental trailing whitespace or
  extra EOF blank lines. Intentional Markdown hard breaks are allowed. VBA
  exports may use CRLF and Windows-1252. Binary assets are excluded according
  to Git's resolved `text` attribute from `.gitattributes`, including its
  macros and path overrides; the checker has no separate extension list.
- Common inline Markdown links/images and reference definitions outside code
  fences point to tracked repository files or directories. A `#fragment`, in
  the same file or in another tracked Markdown file, must name one of its
  anchors: a GitHub heading slug (with `-1`, `-2` for repeats) or an HTML `id`
  or `name`; a file with a duplicated explicit anchor fails (#218). Remote URLs
  are not fetched here; this is not a complete Markdown parser.
- The universal workflow keeps its unconditional stable check and branch
  coverage. Dependabot covers the inspected ecosystems and intended branches.
- The integrity workflow sets exact Python and Node.js versions, installs its
  Python packages by hash from wheels only, writes its report and always
  uploads it, and cancels only superseded PR runs. The three requirements
  files pin every package, including dependencies, with at least one hash. The PR
  milestone workflow keeps one concurrency group per PR. Every workflow step
  that runs `pip install` must use `--require-hashes --only-binary=:all:`.
- The existing label self-tests, manifest validation and read-only drift
  fixtures run once through their authoritative scripts. The path-filtered
  label workflows remain responsible for their own live evidence and trusted
  reconciliation; this runner does not duplicate their implementations.
- The [traceability matrix](traceability.md) names only what exists (#473):
  `tools/traceability.py` fails on a VBA procedure, parameter, reference
  function, test or expected value of `docs/traceability.json` that is not in
  the repository, on a row that is not covered and names no issue, on a
  parameter table, `Code | Value` parameter or item of `Test_Expected` that no
  row names, and on a `docs/traceability.md` that no longer matches the JSON.
  It reads names: it does not prove that a procedure implements its formula
  or that a test exercises its row.
- The [validation coverage matrix](validation-coverage.md) has a row for every
  requirement (#645): `tools/validation_coverage.py` fails on a requirement of
  `docs/traceability.json` without a row of `docs/validation-coverage.json`, on
  a source without a status or its evidence, on a planned source shown as
  covering, on a gap of the CRR3 benchmark that names no issue, and on a
  `docs/validation-coverage.md` that no longer matches the JSON.
- The [input and output contracts](contracts.md) name what the source logs
  and builds (#474): `tools/contracts.py` fails on a `LogMessage` call of
  `src/modules` without a code, on a code, level, field or message that is
  not the one of a rule or a line of the run in `docs/contracts.json`, on a
  rule the source does not log, on a column, a summary item or a row of
  `Results` that `M_Setup`, the output writers or the template do not have,
  on a table of settings or parameters, a header or a key that the template
  does not show or a loader of `CORE_Params` does not read as the contract
  says, on an error `src/modules` raises whose message is not a rule that
  stops the run, or the other way round, and on a `docs/contracts.md` that no
  longer matches the JSON. It reads the source and the template: the examples
  are run by `tests/test_contracts.py` in the Prototype checks workflow.
- The calculation modules reach a worksheet only where the
  [map of worksheet access](sheet-access.md) says (#475):
  `tools/sheet_access.py` fails on a procedure of a calculation module that
  names an object of Excel, declares something `As Object`, reads a member
  that is not one of a `Collection` or of `Err`, or calls a procedure that
  does, and is not on the list of `docs/sheet-access.json`; on a procedure of
  the list that no longer reaches a worksheet; on a module of `src/modules`
  that is in neither group; and on a `docs/sheet-access.md` that no longer
  matches. It reads the source as text and does not run it.
- The [preview image](assets/README.md) shows the results of the sample
  (#501): `tools/social_preview.py` fails on a figure, a scenario bar or a
  version of `docs/assets/FRTB_social_preview.html` that is not the one of the
  expected values in `M_Setup` and of `APP_VERSION`, on a PNG that is not
  1280 x 640, and on a PNG that was not rendered from the HTML as it is. It
  does not render the image and does not look at it.
- Offline maintenance tests under `tests/tooling` cover malformed/duplicate
  configuration (including non-standard JSON numeric constants), binary policy,
  broken links, whitespace, unpinned actions, narrowed trigger
  coverage, incorrect update targets, Windows-only test dependencies missing
  from `tests/requirements.txt`, and the traffic collector's safeguards.

[CodeQL](../.github/workflows/codeql.yml) is a versioned **advanced setup**
(#334). It analyzes GitHub Actions, JavaScript/TypeScript (the label scripts
under `.github/scripts`) and Python with the `security-extended` query suite.
It runs on every pull request, on pushes to `main` and `release/**`, weekly
(Wednesday 04:23 UTC) and on manual dispatch. Each language is one job,
without a build (`build-mode: none`). The job may write only
`security-events`, and its actions are pinned by SHA.

It replaces GitHub's default setup, which analyzed only Actions and Python
with the default suite and could not be rebuilt from a commit. The default
setup offered no JavaScript, because it lists only the languages it detects.
The default setup must stay disabled in the repository settings: GitHub
refuses advanced uploads while it is on, and the two would duplicate the
scans.

[External link check](../.github/workflows/link-check.yml) runs weekly on
Mondays at 04:41 UTC and on manual dispatch, read-only and outside the required
checks. After installing the hashed `.github/requirements.txt` (the checker
reuses the gate's Markdown helpers, which import PyYAML),
`tools/check_external_links.py` requests each `http(s)` link of the
tracked Markdown files once, without its fragment, following redirects, with a
25-second timeout, up to two retries and three requests at a time. A 2xx answer
is verified; 403, 429, 5xx and network errors are unverifiable and reported as
warnings, never as a pass; any other answer is broken and fails the run. Links
to this repository on github.com are left to the local gate (#218).

A failed prerequisite, validation error or failed child command exits nonzero.
The fixture suite includes clean input as well as deliberate failures. It
never deletes a live label or exports real traffic.

## Hosted check and protection handoff

Workflow: [Repository integrity](../.github/workflows/integrity.yml).
The job ID is `integrity`; the exact check name is **Repository integrity**.
The producer is **GitHub Actions** (app slug `github-actions`, app ID `15368`).
There is no matrix, job condition, path filter or changed-file shortcut.
Every PR, whatever its base, and pushes to `main` and `release/**`, run the
same command on Ubuntu 24.04. A PR stacked on another task branch therefore
gets the check before it merges into that branch. Pushes run only where they
land, so a task-branch push does not repeat its PR run; the push run on `main`
is the one [Releasing](../RELEASING.md) reads on a tag candidate (#320).
`tools/check_repository.py` keeps these triggers, keeps the job unconditional
(a skipped run would count as passing), and fails when any workflow's `push`
or `pull_request` branch filter leaves out `main`. It
reads the patterns in order, as GitHub does, so a later `!` pattern excludes
what an earlier one included; `*` stops at `/` and `**` does not, and other
glob characters are rejected. Manual dispatch is also available after
default-branch activation. Checkout is pinned to the existing reviewed SHA,
credentials are not persisted, permissions are `contents: read` and the
timeout is 10 minutes.

### Reproducible runs (#220)

- **Runtimes:** `actions/setup-python` and `actions/setup-node`, pinned by
  SHA, install Python 3.13.18 and Node.js 24.22.2, so a runner image update
  cannot change them. Dependabot updates the actions; I change the versions
  by hand.
- **Dependencies:** the three requirements files, `.github/requirements.txt`,
  `.github/requirements-quality.txt` and `tests/requirements.txt`, are
  compiled from their `.in` files with `pip-compile --allow-unsafe
  --generate-hashes --no-emit-index-url --output-file=<file>.txt
  --strip-extras <file>.in`, the command each records in its header. They pin
  every package, dependencies included, by version and hash. CI installs them
  with `--require-hashes --only-binary=:all:`. A local `pip install -r`
  checks the hashes too, because pip turns hash checking on when a file
  has hashes. After changing an `.in` file, compile it again and commit both.
  pip-compile evaluates environment markers where it runs, so a compile on
  Linux or macOS drops colorama, the Windows-only dependency of pytest that
  `tests/requirements.in` pins with its marker; I compile that file on
  Windows or restore the entry, and
  `tests/tooling/test_requirements_platforms.py` fails without it (#246).
- **Report:** `tools/check_repository.py --report PATH` writes a JSON report
  of every check it ran: the commit, run id and attempt, the runtimes, and
  each check's result and duration. It writes the report whatever the result.
  On a PR, `commit` is the merge commit GitHub tests and `head_commit` the PR
  head; on a push they are the same. The job uploads the report as the
  artifact `integrity-report-<head sha>-<run id>-<attempt>`, kept 30 days,
  even when a check failed; a missing report fails the job.
- **Concurrency:** a PR run has one group per PR, and a newer head cancels
  the older run. A push or dispatch run has a group of its own and is never
  canceled, so each pushed commit keeps its result. The PR milestone
  workflow has one group per PR for PR events, and one for its scheduled,
  manual and push scans, so one PR's pending event no longer replaces
  another's.
- **Prototype checks:** this job keeps the OS Python, because the
  LibreOffice UNO bridge is built for it, so its Python version follows the
  runner image. It installs the hashed requirements with `--ignore-installed`
  as well, so every package comes from its hashed wheel.
- **External link check:** it installs the parser the same way, on the
  runner's Python; it is not a required check.

### Quality gates (#219)

The required check runs these before the label commands and the tooling
tests, with the configuration of [`pyproject.toml`](../pyproject.toml):

| Gate | Scope | Rules |
| --- | --- | --- |
| Ruff 0.17.3 | `tools/`, `tests/`, `.github/` | `E4`, `E7`, `E9`, `F`, `I001` (import order) and `C90` with a maximum complexity of 15 |
| mypy 2.4.1 | `tools/` | `strict`, `warn_unused_configs` and `warn_unreachable` |
| mypy 2.4.1 | `tests/` | the same, with only the annotation requirement relaxed: function bodies are still type-checked |
| actionlint 1.7.12 | every workflow | its own syntax, expression and type checks |

- **Exceptions:** a function above the complexity limit carries a
  `# noqa: C901` with its reason. Six do: the independent FRTB reference's
  `delta_risk_factors` and `sbm_component`, which follow the steps of CRR Articles 325f
  to 325h in order, the engine reconciliation, the evidence validator, the LibreOffice
  runner and the VBA lint parser. No stubs exist for the LibreOffice UNO
  bridge or CairoSVG, so mypy does not follow those imports.
- **Versions:** Ruff, mypy and the PyYAML and openpyxl stubs are pinned with
  hashes in `.github/requirements-quality.txt`, compiled from
  `.github/requirements-quality.in`. The job also installs
  `tests/requirements.txt`, so mypy checks the tests against NumPy, openpyxl
  and pytest. It downloads the actionlint release archive and checks its
  SHA-256 before use.
- **actionlint integrations:** actionlint runs without ShellCheck and
  pyflakes. Those tools would come unpinned from the runner image, so the
  shell and Python inside `run:` steps are not linted.
- **Missing tools:** the job sets `REQUIRE_QUALITY_TOOLS=1`, so a missing
  tool fails the check. `tests/tooling/test_quality_gates.py` proves that each
  gate fails: an unused import, a complexity breach, a type error, an
  unreachable branch and an invalid workflow expression. It also shows that a
  missing tool fails only when tools are required. The gate refuses an
  integrity workflow that drops `REQUIRE_QUALITY_TOOLS` or the actionlint
  checksum.

The check name and app identity are required by the main and release
rulesets, and both are strict: a PR branch must be up to date with its base
before merging. Issue #2 records the readback and a representative blocked
PR (October 18, 2026); the release ruleset has been strict since the
readback of October 31, 2026
([settings evidence](REPOSITORY_SETTINGS_EVIDENCE.md)). A task PR proves
the hosted command; release-to-main integration and the merge-commit synchronization into the
release branches install the workflow on each branch line.
The prototype workflow installs both requirements manifests in its own test
environment before pytest discovers the shared maintenance tests. Its
LibreOffice installation step tries the runner's package mirror first, with
short apt timeouts and limits of 2 minutes for the index and 5 for the
packages. When that mirror does not answer, it installs again from
`mirrors.edge.kernel.org/ubuntu` over HTTPS and prints a warning (#263): the
runner could not resolve any ubuntu.com host, so neither another ubuntu.com
mirror nor HTTPS helped. Apt still checks the Ubuntu archive signatures, so
the other mirror changes where packages come from, not what is trusted. The
step stops after 12 minutes, within the job's 45-minute limit (#676: the whole suite takes
about 25 minutes on the runner), so a hung mirror still fails
early (#124). The
universal job remains a separate, runtime-independent check.
Do not require a check on a line before installing it there.

## 🔄 Dependabot policy

The configuration must reach the default branch before GitHub schedules
version updates. The temporary maintenance successor was approved in
[#51](https://github.com/danielep71/K-FRTB-ASA/issues/51#issuecomment-6254417218)
on October 18, 2026, and the entries moved to `release/v0.2.0` with the
integration branch on October 27 (#118); the configuration was activated
on main through #120. They moved to `release/v0.3.0` when milestone 2 closed
on November 16, 2026 (#342), to `release/v0.4.0` when milestone 3 closed
on December 11, 2026 (#451), and to `release/v0.5.0` when milestone 5 closed
on December 17, 2026 (#601); version updates follow once the configuration
reaches main.
PRs have no milestone under the issue-only policy (#104).
The setup branch `release/v0.0.1` receives no version-update
PRs; it was deleted after the closeout (#62):

| Ecosystem and manifest location | Version-update PR target |
| --- | --- |
| GitHub Actions, `/` | `release/v0.5.0` |
| pip, `/.github` (`requirements.txt`: PyYAML configuration parser; `requirements-quality.txt`: Ruff, mypy and stubs) | `release/v0.5.0` |
| pip, `/tests` (`requirements.txt`: prototype NumPy, openpyxl, pytest) | `release/v0.5.0` |

The two previous Actions entries are consolidated into one. Both pip
manifest locations remain covered; no dependency is copied into the historical
setup branch. The integrity gate rejects duplicate entries, retired or wrong
targets, lost ecosystem/directory coverage and any `milestone` setting.
There is no npm package manifest: the label scripts use Node built-ins. No npm updater or
other absent ecosystem is configured. Each entry runs weekly, waits 14 days
after a release before proposing a version (`cooldown: default-days: 14`),
limits open PRs to five, assigns `danielep71`, and sets exactly P3 plus type
labels. The weekly schedule does not replace the cooldown, and the integrity
gate rejects an entry without it (#330). Security updates are not delayed by
the cooldown.
I still verify all metadata during triage and put any owning issue in the
appropriate milestone.

Non-default `target-branch` settings govern version updates, not security
update PRs. Dependabot alerts and automatic security updates are on
([settings](REPOSITORY_SETTINGS.md#security)). A security update PR
opens against main; I retarget it to the active release branch before
review. See the [official options reference](https://docs.github.com/en/code-security/reference/supply-chain-security/dependabot-options-reference).

## Issue-only milestones

[Keep milestones issue-only](../.github/workflows/pr-milestones.yml) removes
milestone assignments from PRs only (#104). Since #604 it follows this
standard:

| Part | Rule |
| --- | --- |
| PR event | `pull_request`, types `opened`, `reopened`, `edited` and `milestoned`. Never `pull_request_target`. |
| Same repository | The run removes the milestone of that PR at once. |
| Fork | The job condition skips the run. The daily scan removes the milestone. |
| Dependabot | The run starts, and GitHub gives it a read-only token. Its refusal is the one error the job accepts; the daily scan removes the milestone. |
| Scan | Every PR, open, closed and merged, once a day at 03:17 UTC, on a manual run, and on a push to main that changes the workflow file. A manual run or push runs only from the default branch. |
| Permissions | `permissions: {}` for the workflow; `pull-requests: write` for the job that changes PRs; `actions: read` for the job that watches the schedule. |
| Code | One inline Python script per job, standard library only. No checkout, no other action, no secret but the run's own `github.token`, no interpolation of event data. |
| Checks | The script reads the live object before changing it, refuses an issue, reads the PR again after the change and fails if the milestone is still there. A second run changes nothing. |
| Concurrency | One group per PR, and one for the scans, with `cancel-in-progress: false`: a group keeps one pending run, so a shared group would drop the events of other PRs. |
| Report | The job summary names the scope and lists each PR and the milestone removed, as data, or says that nothing was removed. |

The job that changes PRs has no `issues: read`: the repository is public, so
the issues endpoint it reads needs no issues scope. If the repository becomes
private, the job needs `issues: read` as well.

### Why `pull_request`

`pull_request_target` runs the workflow from the default branch with a write
token and access to secrets, for code that a stranger controls, so GitHub
blocks it by default in a public repository: from December 4, 2026 every PR
event of this workflow ended in `startup_failure` before any job ran, and only
the daily scan removed PR milestones (#470). #568 lifted the block with a
custom [Actions policy](REPOSITORY_SETTINGS.md#actions-policy) for this
workflow only, which #604 deleted once the workflow ran on `pull_request`.
The job needs neither: it needs no secret and never reads the contents of a
PR, and it changes one field of the PR through the API, so the write token of `pull_request` is enough wherever GitHub gives the run one.

GitHub gives a `pull_request` run a read-only token for a PR from a fork and
for a run that Dependabot started. I do not work around that with a personal
access token or an App secret, which would add a credential to the
repository; a delay of up to a day is the price, and the scan pays it. The
script never runs PR code, so a branch name, title or milestone name is data:
milestone titles are escaped in the summary, and an error body is reduced to
one line before it is printed as an annotation.

### Which refusals are expected

A run that cannot write gets HTTP 403 with `Resource not accessible by
integration`. The job accepts that answer only when the event is
`pull_request` and the PR comes from another repository or the sender is
`dependabot[bot]`. It then records a notice and a summary that defers the
removal to the scan, and passes. Anything else fails the job after it prints
the status, the URL and the body as an error annotation, whose title tells the
kinds apart: *rate limit* (status 429, a body that says so, or no request left
in the response headers), *authorization failure* (any other 401 or 403, for
example a PR of this repository whose token cannot write because the workflow
permissions or an Actions policy changed) and *request failure* (anything
else, such as a 5xx answer). A scan has no expected refusal: its token can
write, so it fails on every error.

### Watching the schedule

The scan is the only repair for a PR that its event could not change, and a
stopped schedule leaves no run to fail: GitHub disables the schedules of a
public repository after 60 days without activity, and a scheduled run can
start late or be dropped. The **Check the scheduled scan** job runs on each
PR event of this repository and on each manual run, with a token that can
only read Actions. It fails, with the cause and a link, when the workflow is
disabled, when no scheduled run exists and the workflow is more than 72 hours
old, when the newest scheduled run started more than 72 hours ago (GitHub can
start a daily run many hours late, so the limit tolerates that and one dropped
run), or when the newest finished scheduled run did not succeed. It is not a
required check, so it does not block a merge. A workflow that GitHub disabled
may start no job at all; then the notification of the disabled workflow and
the Actions tab are the signals.

### Tests and integrity

`tests/tooling/test_pr_milestones.py` runs both inline scripts offline
against fakes of the API: one PR per event, the full scan over every page,
closed and merged PRs, idempotence, the refusal of an issue, the read-back,
the summary, the accepted refusal for a fork or Dependabot PR and its
rejection for a PR of this repository or any other status or body, the kinds
of failure, and each condition of the watch. `tools/check_repository.py`
fails when the triggers, the schedule, the job conditions, the permissions,
the concurrency or the inline steps differ from the standard, and when any
workflow starts on `pull_request_target`.

### Activation and limits

A schedule and a manual run start from the copy on the default branch, so the
workflow works only once it is on main. My October 27 instruction to apply
this rule to past and future PRs is recorded in #104; the activation push
performs the historical cleanup, and the daily scan also covers changes by
bots whose events do not start another workflow. Event delivery and scheduled
runs can be delayed by GitHub; if a run fails, inspect it and rerun the
workflow, and do not claim synchronous prevention. The query
`repo:danielep71/K-FRTB-ASA is:pr has:milestone` should return zero.

## Issue triage

[Issue triage](../.github/workflows/issue-triage.yml) runs
[`tools/check_issues.py`](../tools/check_issues.py) on issue events, on
milestone events and on manual dispatch. Issue and milestone events run the
workflow from the default branch only, so it is active after the change
reaches main. Its token has `contents`, `issues` and `pull-requests` read
access only: it never changes an issue, and a failed run reports the findings
in the job summary and a 30-day artifact. The rules are in
[labels and triage](LABELS.md).

## Evidence boundaries

This gate checks repository maintenance. It does not execute Excel, run the
FRTB engine, validate formulas, certify regulation, or substitute for runtime
and independent numerical evidence. The prototype's separate checks already
cover VBA lint, Python reference tests and LibreOffice reconciliation on its
branch. Desktop Excel sessions are recorded on one host, the first two under #28
([Excel run](evidence/2026-10-31-excel-run-323260b.md),
[Excel check](evidence/2026-11-12-excel-check-1badef1.md)) and every one in the
[Excel evidence](EXCEL_EVIDENCE.md); #206 keeps the remaining
Excel review; the methodology readings decided in #29 are
reviewed for the certified scope in v0.3.0; prototype synchronization was
completed in #31. Future engine gates
must retain independently derived expectations and name the actual host and
commit, following [Scope](SCOPE.md) and the [structure policy](REPOSITORY_STRUCTURE.md).
