# 🛠️ Repository tooling

This directory indexes maintenance tools and the helpers of the ASA
prototype, milestone v0.2.0 (issue #20). None of them holds calculation logic.

| Tool | Purpose |
| --- | --- |
| `Build-Workbook.ps1` | Builds `dist\K-FRTB-ASA.xlsm` from the template and the VBA modules through Excel COM on Windows (`-FromSource` without the template; `-Template` saves a source-built template) |
| `Build-Workbook.cmd` | Double-click launcher for `Build-Workbook.ps1`: asks for a production or development build and whether to overwrite |
| `Update-Workbook-ASA.cmd` | Updates the checkout to a branch of origin (the argument, or asked, `main` by default) with a fast-forward pull, stops on local changes to tracked files, copies an existing `dist\K-FRTB-ASA.xlsm` to `dist\K-FRTB-ASA-before-<timestamp>.xlsm`, then runs `Build-Workbook.ps1 -RunTests -Force` |
| `Sync-FRTB-VBA.ps1` | Replaces the standard modules of an existing `.xlsm` through Excel COM, from the checkout (`-Mode Production` or `Development`) or from a folder (`-SourceDir`), with a safety copy; never writes cells or sheets |
| `Sync-FRTB-VBA.cmd`, `Sync-FRTB-VBA-Downloads.cmd` | Launchers for `Sync-FRTB-VBA.ps1`. `Sync-FRTB-VBA.cmd` with a workbook (dropped or given, and `P` or `D` as the second argument, or asked) synchronizes it from the checkout; double-clicked, it builds a fresh development workbook from the template as `test-results\K-FRTB-ASA-Development.xlsm`. `Sync-FRTB-VBA-Downloads.cmd` takes a folder that defaults to `%USERPROFILE%\Downloads` |
| `Verify-FRTB-Branch.cmd` | Launcher for `Check-FRTB-Excel.ps1`: takes the branch and `smoke` or `quick` as arguments or asks for them, checks the branch out and runs the unattended Excel check, full, quick or smoke |
| `Check-FRTB-Excel-Smoke.cmd` | Launcher for the smoke Excel check, with nobody at the keyboard: no prompt, no wait for a key, the exit code of the check; a second argument names the checks to run |
| `Export-FRTB-VBA.ps1` | Exports every VBA component of a workbook, read-only and with macros disabled, to an empty folder with `export-manifest.json` (workbook and file SHA-256, component types, the workbook module) |
| `compare_vba_export.py` | Compares an export with the source of a commit, read from Git, and checks its binding to the workbook; never runs Excel |
| `build_template.py` | Rebuilds (or `--check`s) the macro-free template `src/workbook/FRTB_Template.xlsx` headless in LibreOffice |
| `lo_runner.py` | Runs the VBA modules headless in LibreOffice Calc and saves the result as `.xlsx`; `run_many` runs independent workbooks in parallel sessions |
| `vba_lint.py` | Static checks approximating Excel's compile checks and the module conventions |
| `check_excel_evidence.py` | Validates an Excel evidence record and its logs against the exact commit (`--evidence`), prints the source digests (`--inventory`) and checks the policy against `M_Setup` (`--check-policy`); never runs Excel. See [Excel evidence](../docs/EXCEL_EVIDENCE.md) |
| `Record-FRTB-ExcelRun.ps1`, `Record-FRTB-ExcelRun.cmd` | Record an Excel run of the checked-out commit in one step: build, compile, export and compare both workbooks, write `session.log` and the logs under `test-results\`, then call `record_excel_run.py`. See [Excel evidence](../docs/EXCEL_EVIDENCE.md#recorded-run) |
| `Check-FRTB-Excel.ps1`, `Check-FRTB-Excel.cmd` | Run every Excel check of a branch unattended: check it out, record the run, run `TEST_Acceptance` in Excel, take a picture of every sheet before and after a sample run, the source and template builds, the Trust Center error path when asked, and the synchronization checks; write a summary and a zip. See [Excel evidence](../docs/EXCEL_EVIDENCE.md#unattended-check) |
| `build_acceptance_data.py` | Regenerates (or `--check`s) `tests/modules/TEST_AcceptanceData.bas`: the invalid-row variant, the sample's and the variant's reference results, the undefined sub-types and their messages, and the template's panes and filters, for the unattended check |
| `compare_templates.py` | Lists the differences between two templates (values, number formats, column widths, frozen panes); used by `Check-FRTB-Excel.ps1` for the Excel-built template |
| `record_excel_run.py` | Writes `host.json` of a recorded bundle from its logs only, and validates it with `check_excel_evidence.py`; never runs Excel |
| `check_external_links.py` | Requests the external links of the tracked Markdown files and reports them as verified, unverifiable or broken; run weekly by `link-check.yml`, not a required check. See [Repository checks](../docs/CI.md) |
| `build_market_diagrams.py` | Renders the five market risk and CVA method maps of `docs/assets/market-risk/` as SVG and PNG; needs CairoSVG 2.9.1, which is not a pinned test dependency |
| `export_benchmark_case.py` | Writes the neutral benchmark case of a workbook (the template by default, `--variant invalid-rows` for the acceptance variant), or a case of the synthetic suite (`--case ID`, `--suite` for every case): the accepted input rows, the parameters and the reference results as CSV, with a manifest. See [Benchmark](../docs/benchmark.md) |
| `benchmark_python_mit.py` | Runs a benchmark case through the independent Python implementation of #445, installed in its own environment at a pinned commit: writes its three input files, runs it and writes its results in the levels of the case, with `run.json`. Run it with that environment's Python. See [Benchmark](../docs/benchmark.md) |
| `benchmark_rust_gpl.py` | Runs a benchmark case through the independent Rust engine of #446, installed in its own environment from `benchmark_rust_gpl_requirements.txt`: writes its risk table, runs its measures and writes its results in the levels of the case, with `run.json`; `--diagnostic` gives it my CSR correlations and the floored and capped DRC maturity. Run it with that environment's Python. See [Benchmark](../docs/benchmark.md) |
| `benchmark_python_agpl.py` | Runs a benchmark case through the AGPL-licensed Python implementation of #646, cloned at a pinned commit into a folder named `FRTB` with its own environment: writes its JSON input, runs its calculators under its EU configuration and writes their results in the levels of the case, with `run.json`; `--diagnostic` gives it my CSR correlations and ERM II currencies. Run it with that environment's Python. See [Benchmark](../docs/benchmark.md) |
| `eba_validation_portfolios.py` | Runs the SBM validation portfolios of the EBA benchmarking ITS (Annex X) through the reference, and with `--vba` through the VBA engine in LibreOffice, and compares each result with the distribution of the banks' results in the EBA report, as a status that is never a pass: `results.csv`, `left_out.csv` and `run.json`. It reads local copies of the annex and of the report, which are not committed; `--fx-rw-pair` sets a risk weight of the date of the exercise. See the [record](../docs/evidence/2026-12-23-validation-official-examples.md) |
| `compare_benchmark.py` | Compares another implementation's `results.csv` with a benchmark case at every level, with the tolerance of the method; prints the counts, the one-sided rows and the differences, `--out` writes them as CSV; exit 1 on a difference |
| `validation_runs.py` | Runs every case of a suite through the analytical calculations and, where `--env` names their environments, the three external implementations, and gives each case, source and level a status (PASS, FAIL, EXPLAINED DIFFERENCE, NOT COVERED, NOT RUN, INCOMPLETE INPUT) that never turns a gap into a pass; a difference is explained only by an entry of `docs/validation-explained.json`. Writes a JSON and a Markdown report with the commit of the workbook and of each source. See the [benchmark method](../docs/benchmark.md#automated-runs-and-statuses) |
| `update_expected.py` | Regenerates (or `--check`s) the expected values embedded in `M_Setup` from the independent reference, and rebuilds the template when they change |
| `template_presentation.py` | Restores, in the template's OOXML, the view and print properties and README guide borders that the headless build cannot set; used by `build_template.py` |
| `check_repository.py` | Offline, tracked-file repository checks; the universal maintenance check below. No Excel or regulatory validation |
| `validation_coverage.py` | Checks the [validation coverage matrix](../docs/validation-coverage.md): every requirement of `docs/traceability.json` and every input rule that changes a result has a row of `docs/validation-coverage.json`, every source has a status and its evidence, no planned source is shown as covering, and every gap of the CRR3 benchmark names the issue that closes it; `--write` regenerates `docs/validation-coverage.md`. Run by `check_repository.py`; needs no package |
| `traceability.py` | Checks the [traceability matrix](../docs/traceability.md): every VBA procedure, parameter, reference function, test and expected value named by `docs/traceability.json` exists, and every parameter table, `Code \| Value` parameter and item of `Test_Expected` is named by a row; `--write` regenerates `docs/traceability.md`. Run by `check_repository.py`; needs no package |
| `contracts.py` | Checks the [input and output contracts](../docs/contracts.md): the codes, levels, fields and messages of the `LogMessage` calls in `src/modules` are those of `docs/contracts.json`, in both directions, its columns and rows are those `M_Setup`, the output writers and the template have, its tables of settings and parameters, their headers and keys are those the template shows and the loaders of `CORE_Params` read, and the messages of the errors the source raises are its rules that stop the run; `--write` regenerates `docs/contracts.md`. Run by `check_repository.py`; needs no package |
| `csv_contract.py` | Fixes the [CSV import format](../docs/csv/CSV_CONTRACT.md) of the six input files: checks that `docs/csv/contract.json` is the one generated from the input contracts of `docs/contracts.json` (`--write` regenerates it), and holds the reference reader that the VBA reader must match (`--read KIND FILE` prints the findings of one file). Run by `check_repository.py`; needs no package |
| `convert_sensitivities.py` | Converts a long-format sensitivity file, one row per instrument and risk factor, into the Delta, Vega and Curvature files of the CSV import format with a mapping file: adds up the rows of each risk factor, pairs curvature up and down, lists every row it leaves out and checks the files with the reference reader of `csv_contract.py`; never opens a workbook. See [Long-format files](../docs/csv/LONG_FORMAT.md) |
| `build_csv_modules.py` | Regenerates (or `--check`s) the two VBA modules that follow the CSV import format: `src/modules/CORE_CsvSchema.bas`, the format for the reader of the workbook, from `docs/csv/contract.json`, and `tests/modules/TEST_CsvData.bas`, the cases of `tests/csv/cases.json` with what the reference reader finds in each, as checksums of the kept values and of the messages. It stops when the reference reader does not give the findings a case expects. `check_repository.py` runs the check; needs no package |
| `sheet_access.py` | Checks the [map of worksheet access](../docs/sheet-access.md): a procedure of a calculation module that reaches a worksheet, in its own code or through a call, is on the list of `docs/sheet-access.json` with the step of the plan that moves it, and a procedure on the list still reaches one, so the list only shrinks. With `--write`, writes `docs/sheet-access.md`. It reads the source as text |
| `social_preview.py` | Checks the [preview image](../docs/assets/README.md): every figure and scenario bar of `docs/assets/FRTB_social_preview.html` is the result of the sample in the expected values of `M_Setup`, its version is `APP_VERSION`, and `FRTB_social_preview.png` is 1280 x 640 and carries the SHA-256 of the HTML it was rendered from. With `--render`, renders the PNG in a Chromium browser. Run by `check_repository.py`; the check needs no package |
| `check_issues.py` | Read-only check of the issue metadata and dependency status that issue forms cannot enforce; run by Issue triage. See [Labels](../docs/LABELS.md) |
| `traffic_history.py` | Merges collected traffic API responses into the CSV history and writes traffic alerts; see *Traffic tooling* below |
| `traffic_publish.py` | Publishes the merged traffic history atomically to the data-only `traffic-history` branch; see *Traffic tooling* below |

[Installation](../INSTALLATION.md) lists their prerequisites (Python 3.12 or newer,
LibreOffice Calc with the Python UNO bridge, the pinned packages in
`tests/requirements.txt` and `.github/requirements.txt`), and
[Validation](../docs/validation.md) describes how they are used together. The [workbook guide](../docs/workbook-guide.md#updating-an-existing-workbook)
describes building and updating a workbook on Windows, and
[verifying the round trip](../docs/workbook-guide.md#verifying-the-round-trip).

## Label tooling

Run these from the repository root with Node.js providing built-in fetch
support:

```sh
node .github/scripts/labels-sync.mjs --self-test
node .github/scripts/labels-sync.mjs --mode validate
node .github/scripts/labels-drift.mjs --self-test
```

They run offline fixtures or validate the label catalogue; these commands do
not change live GitHub labels. The scripts stay at their existing authoritative
paths under `.github/scripts/`; do not duplicate them here.
[Labels](../docs/LABELS.md) owns live verification and trusted reconciliation.

## 🧪 Universal maintenance check

Install `.github/requirements.txt`, `.github/requirements-quality.txt` and
`tests/requirements.txt`, then run `python tools/check_repository.py`. It runs
the quality gates (Ruff, mypy and actionlint), checks tracked configuration,
whitespace, local Markdown targets and their anchors, and calls the existing
label scripts and offline maintenance tests. A gate whose tool is missing is
skipped unless `REQUIRE_QUALITY_TOOLS=1`, as in CI. Coverage and
dependency-update policy are in [Repository checks](../docs/CI.md).

## 📈 Traffic tooling

The curl step of
[`traffic-export.yml`](../.github/workflows/traffic-export.yml) collects
aggregate traffic with the GitHub App token, only from trusted main in the
analytics environment. `traffic_history.py` merges the collected responses
into the CSV history and its badge files, offline and without a token, and
writes the title and body of a traffic alert issue for the workflow to open;
`traffic_publish.py` publishes the merged history.
[Traffic history](../docs/TRAFFIC_HISTORY.md) owns the contract and credential
readiness. Their offline tests run without credentials through the universal
gate. The credentialed daily collection has been active
since October 18, 2026 (#23).
Generated output and durable evidence follow
[Repository structure](../docs/REPOSITORY_STRUCTURE.md).
