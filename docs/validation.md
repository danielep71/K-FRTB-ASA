# 🧪 Validation

[![Reconciliation: LibreOffice vs reference](https://img.shields.io/badge/reconciliation-LibreOffice%20vs%20reference-2ea44f)](#automated-checks)
[![Excel evidence: recorded](https://img.shields.io/badge/Excel%20evidence-recorded%204baa23d-2ea44f)](evidence/2026-12-19-excel-check-4baa23d.md)
[![Parameters: CRR checked](https://img.shields.io/badge/parameters-CRR%20checked-1f3a5f)](crr3-differences.md#sources-and-version)

This document states what is checked automatically, how, and what is not
checked. Treat any result as unvalidated for regulatory use.

<a id="automated-checks"></a>

## ✅ Automated checks

| Check | Command | What it shows |
| --- | --- | --- |
| VBA static lint | `python3 tools/vba_lint.py` | Module banner, `Option Explicit` and `VB_Name` in every module, `CORE_`/`M_` names in `src/modules` and `TEST_` names in `tests/modules`, `Option Private Module` in core, no undeclared identifiers, no duplicate declarations, no cross-module use of private procedures, ASCII-only source |
| Hand-calculated tests | `python3 -m pytest tests/test_reference.py` | The reference reproduces small examples worked out from the CRR articles (325f-325h for the aggregation; 325l and 325ae-325ag, 325ah-325aj, 325p and 325as-325au, 325q and 325av-325aw, 325ax-325ay, 325u, 325w-325y and 325z-325ad for the risk classes, the DRC and the RRAO) and, for the readings the CRR leaves open, the Basel FAQs the methodology names: correlation scenarios, GIRR tenor/curve/inflation/basis correlations, the sqrt(2) division of the GIRR and FX weights, one inflation risk factor per currency, the admitted cross-currency bases, the ERM II correlation and risk weight, the 202 most liquid pairs typed against Annex II, the carbon trading buckets 3A and 3B, the tenor correlation of EU ETS carbon trading, the vertex of a commodity spot sensitivity, the order of bucket labels, the vega risk weight table with its `*` rows, alternative `Sb`, other-sector buckets, CSR cross-bucket correlations (γ(rating) checked on every pair of buckets against Article 325aj typed by bucket number), the CSR sub-buckets 10A and 10B, FX crosses, vega and curvature correlations and risk factors, curvature selection and `psi`, DRC JTD, maturity scaling, seniority netting, HBR, the DRC risk weights by credit quality step and the 0% weight, the cash equity maturity with and without `EQUITY_ANY_MATURITY`, the securitization DRC outside and inside the ACTP (JTD, netting per tranche, the cash cap, the hedge benefit ratio over the ACTP, the halved negative bucket), the RRAO with its multipliers |
| Parameter spot check | `tests/test_vba_engine.py::test_parameter_sheets_match_regulatory_defaults` | The `P_*` sheets written by `M_Setup` equal an independently typed list in `tests/regulatory_defaults.py` |
| VBA engine reconciliation | `python3 -m pytest tests/test_vba_engine.py` | The VBA modules, executed headless in LibreOffice, reproduce every `Out_RiskClass`, `Out_Buckets`, `Out_Summary`, `Out_DRC` and `Out_DRC_SEC` value of the independent Python reference, on the sample portfolio, on a variant with `FX_CURVATURE_DIVISOR` enabled and invalid rows, each of which must be logged, on a run with the two sqrt(2) settings off, whose GIRR and FX delta are sqrt(2) times the sample's, on a separate run with `FX_CURVATURE_DIVISOR_ALL`, and on two CSR delta runs: one that needs the alternative `Sb` of MAR21.4(5)(b), and the same with bucket 18 inside the square root, which no longer needs it (#458); and on a CSR run with the sub-buckets 10A and 10B in delta, vega and curvature and a rejected delta row in bucket 10 (#472); on a GIRR and FX run with two inflation curves in one currency, a rejected cross-currency basis in delta and in vega, the euro and the krone at 80%, and the krone's 2.25% FX weight, checked against hand values; and on the same tables with other values (inflation per curve, every basis admitted, first-order crosses, a pair weight given as a divisor); on a commodity run with the buckets 3, 3A and 3B, two tenors in 3A, a spot row that goes to the 0.25-year vertex with its warning, and a rejected bucket label, checked against hand values, and on the same tables with a 0-year vertex and no divisor; on a vega run with equity large cap, small cap and index buckets, checked against hand values, and on the same table with other weights; on a securitization DRC run outside and inside the ACTP with netting, maturity scaling, the cash cap, a negative ACTP bucket and every rejected row logged (#540); empty inputs give zero capital |
| Numeric input contract | `python3 -m pytest tests/test_numeric_contract.py` | Valid numeric text converts as expected and invalid text is rejected in the VBA and the reference; a required key, parameter-table value or vertex-list entry that is blank or not a number stops the run with its location named and leaves every output sheet empty; **Clear outputs** and a failed run restore the template's output headers and note (#41, #45, #85) |
| Excel acceptance checks | `python3 -m pytest tests/test_acceptance.py`, `python3 tools/build_acceptance_data.py --check` | `TEST_Acceptance`, run in LibreOffice, passes these checks: the sample run, the failed-run and Clear outputs state, numeric text, the rejection of undefined sub-types with their messages, and the absence of dates after a sample run, and the invalid-row variant against the reference; the Excel-only window, column, displayed-value, sheet-view and button checks report SKIPPED. Its data module is current. `tools/Check-FRTB-Excel.ps1` runs the same checks in desktop Excel (#274); they passed there on `1badef1`, and with the displayed-value, date and sheet-view checks on `308cbc6`. `BUTTONS`, `BUTTON_CLICKS` and `PRESS_FEEDBACK` read the macro and place of every sheet button, run each one as its click does and check its pressed look (#436) |
| Unattended check and recorder scripts | `python3 -m pytest tests/test_check_excel_script.py tests/test_record_excel_run.py` | `tools/Check-FRTB-Excel.ps1` parses in PowerShell 7, stops with exit code 2 before writing anything when a tool is missing, and keeps what its help promises: the Trust Center handling, the watchdog and the launcher timeouts; `tools/compare_templates.py` lists template differences; `tools/record_excel_run.py` writes `host.json` from the logs only. No test runs Excel |
| In-workbook regression test | run inside the reconciliation tests | `Test_RunRegression` passes all 76 items embedded by `M_Setup`. `Test_Expected` catalogues each item with its area, description, source (the CRR articles and the independent reference) and the status of that source; `tools/update_expected.py` generates the rows with the values, so an item cannot lack one, and `tests/test_test_catalogue.py` checks them. Agreement with the reference shows that the VBA and the reference read the regulation the same way, not that the reading is right |
| Expected values current | `python3 tools/update_expected.py --check` | The values embedded in `M_Setup` equal the reference results for the sample |
| Validation coverage matrix | `python3 tools/validation_coverage.py`, `tests/tooling/test_validation_coverage.py` | Every requirement of the traceability matrix and every input rule that changes a result has a row of the [validation coverage matrix](validation-coverage.md), which names, source by source, the evidence that covers it and whether that source is independent of my reading; no planned source is shown as covering, and every gap of the CRR3 benchmark names the issue that closes it (#645) |
| Delta validation | `python3 -m pytest tests/test_analytical_delta.py`; `python3 tests/analytical_delta.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the delta charge written from the CRR text without the reference code, with hand-worked tests; its [run](evidence/2026-12-23-validation-delta.md) on the delta cases of the suite, with the three external implementations, classifies every difference and found the krone √2 defect of #685 (#650) |
| Vega validation | `python3 -m pytest tests/test_analytical_vega.py`; `python3 tests/analytical_vega.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the vega charge written from the CRR text without the reference code, with hand-worked tests and a check of every cell of the delivered vega risk weight table; its [run](evidence/2026-12-24-validation-vega.md) on the vega cases of the suite, with the three external implementations, classifies every difference (#651) |
| Curvature validation | `python3 -m pytest tests/test_analytical_curvature.py`; `python3 tests/analytical_curvature.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the curvature aggregation written from the CRR text without the reference code, with hand-worked tests; its [run](evidence/2026-12-24-validation-curvature.md) on the curvature cases of the suite, with the three external implementations, classifies every difference. The CVR are inputs: neither the repricing nor the CVR computation is validated (#652) |
| EBA validation portfolios | `python3 -m pytest tests/tooling/test_eba_validation_portfolios.py`; `python3 tools/eba_validation_portfolios.py ANNEX REPORT OUT [--vba]` on local copies | The runner reads Annex X of the EBA benchmarking ITS and the report on the banks' results in their layouts, translates every risk factor form into the input sheets, lists every row it leaves out with the reason, and gives each result a status against the published distribution (at the median, between the quartiles, within the range, outside it, incomplete, not published), never a pass. The tests use synthetic data; the [run](evidence/2026-12-23-validation-official-examples.md) on the EBA files is a record (#657) |
| Traceability matrix | `python3 tools/traceability.py`, `tests/tooling/test_traceability.py` | Every requirement of the [traceability matrix](traceability.md) names a CRR article, a formula, parameters, a VBA procedure, a reference function and tests that exist, and every row is covered or names its open issue; every parameter table, `Code \| Value` parameter and item of `Test_Expected` is named by a row; `docs/traceability.md` matches `docs/traceability.json`. The check reads names: it does not show that a procedure implements its formula or that a test exercises its row (#473) |
| Input and output contracts | `python3 tools/contracts.py`, `tests/tooling/test_contract_check.py`, `python3 -m pytest tests/test_contracts.py` | The [contracts](contracts.md) of the six input sheets, the 36 tables of settings and parameters and the seven outputs: every `LogMessage` call of the VBA source has a code, and its code, level, fields and message are those of a rule or a line of the run in `docs/contracts.json`, in both directions; the columns are those `M_Setup` and the output writers build and the template shows; the tables of settings and parameters, their headers and their keys are those the template shows and the loaders of `CORE_Params` read, and the message of every error the source raises is a rule that stops the run, in both directions; `docs/contracts.md` matches the JSON. Each of the 109 example rows that break a rule is skipped or kept by the reference as its rule says, and the VBA engine, run in LibreOffice on the sample with all of them added, logs each with its code, field, message, row and ID and nothing else, agrees with the reference, and logs the same lines from **Validate inputs**; the template's cell rules and the columns and rows a run writes are those of the contracts. Each of the 101 example edits of a table of settings or parameters that break a rule stops the run and **Validate inputs** with one `RUN-FAILED` or `RUN-VALIDATION-FAILED` line that carries the message of the rule, and leaves the outputs empty; the 16 accepted shapes finish and agree with the reference; no example has a third outcome, since the shapes the run did not check now stop it with a message of their own (#491). The examples show each rule on the default parameters, one table at a time: they do not prove that no other row or table breaks a rule in another way, and an error value in a parameter cell has no example, because LibreOffice does not pass it to the VBA as Excel does (#474, #491) |
| Worksheet access of the calculation modules | `python3 tools/sheet_access.py`, `tests/tooling/test_sheet_access.py` | Every procedure of a calculation module (`CORE_Config`, `CORE_DRC`, `CORE_Params`, `CORE_RRAO`, `CORE_SBM`, `CORE_Total`, `CORE_Util`) that reaches a worksheet, in its own code or through a call, is on the list of the [map of worksheet access](sheet-access.md), and every procedure on the list still reaches one: no new access gets in and the list only shrinks. The list is empty, so the check fails when any procedure of a calculation module reaches a worksheet: the six output sheets moved to the output layer, the rows of the five input sheets and the tables of settings and parameters to the input layer, the total to a calculation module and the sheet helpers of `CORE_Util` to `CORE_Sheet`. The same test file checks that the tables the input layer reads are the tables the loaders of `CORE_Params` ask for, in the same order. The check reads the source as text: it does not see a `Variant` that holds a cell and is read without a member (#475) |
| CSV import format and readers | `python3 tools/csv_contract.py`, `python3 tools/build_csv_modules.py --check`, `python3 -m pytest tests/test_csv_contract.py tests/test_csv_reader.py` | The [CSV import format](csv/CSV_CONTRACT.md): `docs/csv/contract.json` follows the input contracts, and `CORE_CsvSchema` and `TEST_CsvData` follow it and the cases. For every case of `tests/csv/cases.json`, read as written, with a byte order mark and with CRLF line ends, the reference reader gives the expected findings and `CORE_CsvReader`, run in LibreOffice from an array and from a file, gives the same findings, kept values, record lines and messages; values Excel would convert (`1E5`, `007`, `0.50`, `01/02`, `TRUE`) are read back character by character; a missing file and an unknown kind fail with a message. The reader names no conversion function and no way to open a workbook. Desktop Excel does not run this test yet: its stage of the unattended check is #529 |
| CSV staging | `python3 -m pytest tests/test_staging.py` | `TEST_Staging`, run in LibreOffice on a built workbook, stages small CSV files through `ImportCsv_Silent` and `ImportCsvFile`: values a sheet would convert (`007`, `1E5`, `=1+1`, `1/2`, `TRUE`, a leading apostrophe, a quoted delimiter, a character outside ASCII) read back as text, the blank record is left out, the block above the table holds the file, the count, the status and the fingerprint; an edit is found without events and refused by the silent import, also a formula that shows nothing below the rows or on a sheet never loaded, an undone edit clears the status, a replacement asked for loads the file; two writes made to fail put back the rows, a formula, a formula in the line column, a formula that shows nothing below them, a number and the block; a structural finding, a header only, a value longer than a cell, a missing file and an unknown kind give their outcome and leave the sheet; every cell of a record, the line included, is unlocked, and a changed line number or two records in another order are edits. The validation of the staged rows (#527) refuses with nothing staged and with a formula, finds a warning and keeps the rows `VALID`, becomes `OUT OF DATE` after a change to a staged cell, an input sheet, a parameter and a setting, lists a value the format refuses and a tenor the run rejects on a row added by hand on `Log` with the origin `IMPORT`, the CSV line and a link to the cell, marks and unmarks the cells, names the staging sheet for an obligor in two buckets and gives one error per sheet for a setting that stops a run. The commit (#528) refuses with nothing staged and without a current validation, puts every input sheet back and verifies it after a fault at the write and at the read-back, writes numbers, a numeric bucket, a flag and texts such as `007` as a person types them, clears the rows below, leaves the other input sheets, sets `COMMITTED` and refuses a second commit, clears the outputs, logs `IMPORT-COMMIT-*`, becomes `EDITED` after an edit, formats rows past the template rows, gives a bucket cell of the text format that takes a number the General format and puts the format back on a rollback, and reports a rollback that fails. 353 checks; a second test exports the sample to CSV, imports, validates and commits it and gets the input sheets, `Out_Summary` and the regression test of the sample. The text format and the doubled apostrophe are proven in LibreOffice only: in Excel the read-back of every load fails loudly if they differ. Desktop Excel does not run this test yet: its stage of the unattended check is #529 |
| Default risk validation | `python3 -m pytest tests/test_analytical_drc.py`; `python3 tests/analytical_drc.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the default risk charge for non-securitizations written from the CRR text and Delegated Regulation (EU) 2022/2257 without the reference code, with hand-worked tests; its [run](evidence/2026-12-24-validation-drc.md) on the default risk cases of the suite, with the three external implementations, classifies every difference (#653) |
| Securitization default risk validation | `python3 -m pytest tests/test_analytical_drc_sec.py`; `python3 tests/analytical_drc_sec.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the default risk charge for securitizations, not in the ACTP and in it, written from the CRR text without the reference code, with hand-worked tests; its [run](evidence/2026-12-25-validation-drc-sec.md) on the securitization cases of the suite, with the third external implementation, classifies every difference. The tranche risk weight of the non-trading book is an input and is not validated (#654) |
| Residual risk validation | `python3 -m pytest tests/test_analytical_rrao.py`; `python3 tests/analytical_rrao.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the residual risk add-on written from CRR Article 325u and Article 495p of Delegated Regulation (EU) 2026/1221 without the reference code, with hand-worked tests; its [run](evidence/2026-12-25-validation-rrao.md) on the residual risk cases of the suite, with the three external implementations, and the eligibility conditions of each category. The category of an instrument is an input and is not validated (#655) |
| Aggregation validation | `python3 -m pytest tests/test_analytical_total.py`; `python3 tests/analytical_total.py CASE_DIR OUT_CSV` on a case of the suite | An analytical calculation of the final aggregation written from CRR Articles 325c(2) and 325h(3) and (4) and Articles 495s and 495v of Delegated Regulation (EU) 2026/1221 without the reference code, on the charges of the six analytical modules, with hand-worked tests; its [run](evidence/2026-12-25-validation-aggregation.md) on the 54 cases of the suite, the aggregation cases also through the three external implementations, with each transitional rule switched on and off (#656) |
| Validation runs | `python3 -m pytest tests/test_validation_runs.py`; `python3 tools/validation_runs.py SUITE OUT [--env ENV.json]` | Every case of the suite through the analytical calculations and each implementation that has an isolated environment, with a status per case, source and level (PASS, FAIL, EXPLAINED DIFFERENCE, NOT COVERED, NOT RUN, INCOMPLETE INPUT) and the differences the records reviewed in `docs/validation-explained.json`; its [first run](evidence/2026-12-25-validation-runs.md) on the 54 cases of the suite, with no FAIL (#658) |
| Consolidated validation report | The records above | The [report of v0.6.0](evidence/2026-12-26-v0.6.0-validation-report.md), a draft: for each part of the CRR3 profile, what is validated, by which evidence, with which outcome, and what is not; the bank portfolio (#641) and the independent review are still open, so the exit condition of v0.6.0 is not reached (#659) |
| Long-format conversion | `python3 -m pytest tests/test_convert_sensitivities.py` | The example of `docs/csv/long_format` converts into the risk factors its mapping says: rows of one risk factor added up, inflation and basis rows moved to the currency of their curve, carbon allowances to `3A`, a bucket outside `CURRENCIES` in a file of its own, curvature up and down paired and FX flagged by its currency pair; every source row is written or left out with its line and reason; a scale multiplies its risk class; a NaN or infinite value and a vertex the risk factor reads that is not a number leave the row out, while a placeholder in a vertex it does not read is harmless; a mapping the tool cannot use stops it. The sample portfolio split into two instruments per delta row and into up and down curvature rows, converted with an identity mapping, imported, validated and committed in LibreOffice, gives the summary and the regression result of the sample (#639). A real portfolio is not tested in the repository: its data stay outside it |
| Preview image | `python3 tools/social_preview.py`, `tests/tooling/test_social_preview.py` | The 15 figures and the three scenario bars of `docs/assets/FRTB_social_preview.html` are the results of the sample in the expected values of `M_Setup`, rounded to the unit, and its version is `APP_VERSION`; `FRTB_social_preview.png` is 1280 x 640 and carries the SHA-256 of the HTML it was rendered from, so an edit of the HTML without a new render fails. The check does not look at the image: it does not show that the browser drew the HTML with its fonts, and it does not reach the copy uploaded as the social preview of the repository (#501) |
| Benchmark case | `python3 -m pytest tests/test_benchmark_case.py` | `tools/export_benchmark_case.py` exports the sample and the invalid-row variant with every column of the [benchmark](benchmark.md) case; its results equal the reference run, and the reference run on its inputs alone gives them again. The comparisons with independent implementations are recorded there (#445, #446, and #488 for the CRR3 profile, with the `crr3-coverage` variant); `python3 -m pytest tests/test_benchmark_adapter.py tests/test_benchmark_adapter_rust.py` tests the adapters, with their CRR mode, and the comparer without the other implementations. `python3 -m pytest tests/test_benchmark_suite.py` tests the [synthetic suite](benchmark.md#the-synthetic-suite) (#649): a case for every requirement of the coverage matrix, each exported, rejecting exactly its invalid rows and reconciled with the VBA engine in LibreOffice |
| Sync script logic | `python3 -m pytest tests/test_sync_script.py` | The functions of `tools/Sync-FRTB-VBA.ps1`, run offline in PowerShell 7: module identity from `Attribute VB_Name`, folder selection and newest copy, CRLF conversion, mode answers, module sets equal to the build sets; the launchers never echo a path directly. The PowerShell tests are skipped when `pwsh` is not installed (the hosted runner has it); no test runs Excel |
| Export comparison logic | `python3 -m pytest tests/test_compare_vba_export.py` | `tools/compare_vba_export.py` on synthetic exports of the source at `HEAD`: an exact or re-cased export passes. These fail: changed code, comments, attributes or string case; missing, unexpected or test modules in production; a document module holding code other than `src/document/ThisWorkbook.cls`, the workbook module not holding that code, a sheet module holding it, or an export whose manifest does not name the workbook module; a changed file or another workbook against the manifest. A renamed workbook is a note. The exporter's format and read-only open match what the tool reads. No test runs Excel |
| Excel evidence validator | `python3 -m pytest tests/test_excel_evidence.py`, `python3 tools/check_excel_evidence.py --check-policy` | The validator accepts a consistent synthetic record and rejects these: wrong sources or candidate; missing or foreign `CANDIDATE=` lines; tampered, missing, escaping, symlinked or reused logs; stale regression counts; comparison logs with the wrong mode, template, result or binding; dependency violations; environment errors. It reports failed, not-run, timed-out and unavailable runs. The policy's regression count equals the expected values `M_Setup` embeds. No test runs Excel, and a synthetic record is not evidence |
| Template current | `python3 tools/build_template.py --check`, `tests/test_template.py` | The committed template equals a fresh build of the modules in values and layout (cell styles, number formats, explicitly set column widths and row heights, merged ranges, tab colors, frozen panes, gridlines, autofilters and print settings; automatic heights depend on the host's fonts and are not compared), carries no VBA project, controls or personal properties, and a build from it passes the regression test and reconciles with the reference. Saved-presentation assertions check the intended style independently of rebuild equality; view/print normalization must preserve content and be idempotent. |

Run everything with:

```sh
python3 -m pip install -r tests/requirements.txt -r .github/requirements.txt
python3 tools/vba_lint.py
REQUIRE_LIBREOFFICE=1 python3 -m pytest -v tests
```

LibreOffice Calc and the Python UNO bridge (`python3-uno` on Debian/Ubuntu)
are required for the reconciliation tests; without them those tests are
skipped unless `REQUIRE_LIBREOFFICE=1` is set. The `Prototype checks`
workflow runs the same commands on pull requests into any branch, stacked
ones included (#320), that change `src/`, `tests/`, `tools/`, `.github/requirements.txt`,
`.github/requirements.in` or the workflow itself. The universal
`Repository integrity` check runs on every pull request; other workflows,
such as the label checks, have path filters of their own.

The separate universal [Repository integrity](CI.md) job covers repository
maintenance and its offline tests. Its PyYAML dependency is installed from
the CI manifest above when pytest discovers the shared tests; it is not an
engine dependency or evidence of Excel execution.

### How the LibreOffice run works

[`tools/lo_runner.py`](../tools/lo_runner.py) inserts the modules of
`src/modules` and `tests/modules` into an empty Calc document (or the
template) with `Option VBASupport 1`, calls a probe function appended to every module
(LibreOffice does not report compile errors otherwise), runs the requested
macros and saves the result as `.xlsx`.

<a id="not-validated"></a>

## ⚠️ Not validated

* **Excel, beyond the recorded runs.** No hosted CI check runs Excel: the
  Excel check workflow runs the unattended check on my Windows host through a
  self-hosted runner ([Excel evidence](EXCEL_EVIDENCE.md#run-it-from-github-a-self-hosted-runner)).
  These sessions are recorded and validated on that one host (Windows 11,
  Excel 16.0 64-bit, comma decimal separator):
  * the [run](evidence/2026-10-31-excel-run-323260b.md) on `323260b` (#28):
    both builds of `tools\Build-Workbook.ps1`, **Debug → Compile VBAProject**
    with no error in both, the regression test (52 of 52), both round trips
    through `tools/Export-FRTB-VBA.ps1` and `tools/compare_vba_export.py`, and
    the sample run, Clear outputs, a failed run and the `RefReportingCcy`
    cases, checked by eye;
  * the unattended [check](evidence/2026-11-12-excel-check-1badef1.md) on
    `1badef1` (#274), 21 of 21 PASS: the same recorded run, the acceptance
    checks of `TEST_Acceptance` (the sample run, the failed-run and Clear
    outputs state, numeric text, undefined sub-types, frozen panes,
    autofilters, the `Control` descriptions and the invalid-row variant), the
    `-FromSource` and `-Template` builds, the build's Trust Center error path,
    and the synchronization of #72 in both modes, from a folder, on failure
    and through its two launchers;
  * the same [check](evidence/2026-11-15-excel-check-308cbc6.md) on `308cbc6`, 24 of 24
    PASS: all of the above, with Microsoft Print to PDF as the printer for
    the run (#305), the displayed values, dates and view of every sheet, and
    a picture of each sheet before and after a sample run, which show the
    fixes of the formatting review (#206, #316, #326);
  * the same [check](evidence/2026-11-20-excel-check-27eb55a.md) on `27eb55a`, 25 of 25
    PASS: all of the above, with the data validation of the input and
    parameter sheets read back in Excel, also after **Load sample data** and
    **Reset parameters** (#348). Its pictures showed four 11 pt headers that
    did not fit, which #356 fixes;
  * the same [check](evidence/2026-11-20-excel-check-a7fa207.md) on `a7fa207`, 27 of 27
    PASS: all of the above, with the start sheet and the navigation bar
    (#347) and the protection of the sheets and of the structure, without a
    password, which every command respects (#349). Its pictures show every
    11 pt header fitting;
  * the same [check](evidence/2026-11-26-excel-check-6777292.md) on `6777292`, 28 of 28
    PASS: all of the above, after every VBA module was reformatted in the house
    style (#374) and the launchers were added (#386), with the key highlights
    of the duplicate-key rule (#350), the test catalogue (#352) and both round
    trips of the reformatted modules;
  * the same [check](evidence/2026-11-28-excel-check-6b10581.md) on `6b10581`, 33 of 33
    PASS: all of the above, with the ribbon stage (the build with the tab, its
    callbacks, the part kept by Excel, its round trip and its synchronization,
    #353), the realigned sheet frame (#398-#402) and the sheets protected for
    the interface only (#403-#405), and the seconds of each acceptance check
    (#406). The tab on the screen and a click on its commands need a person;
  * the same [check](evidence/2026-12-04-excel-check-425b49a.md) on `425b49a`, 35 of 35
    PASS: all of the above, with the 30 pt header rows (#411), the 40 notes on
    the input headers (#412), the code, field and origin of each finding
    (#413), the ribbon tab in every build with its new commands (#414) and
    the wider input columns (#415). It took 13 minutes 52 seconds, about three
    more than on `6b10581`; the cause is not established;
  * the same [check](evidence/2026-12-06-excel-check-bc73dd9.md) on `bc73dd9`, 35 of 35
    PASS: all of the above, with the notes kept when they have not changed
    and the bars set once per sheet (#425), the synchronization that stops
    when another Excel has the workbook open (#428) and the build that makes
    a new workbook from the template (#427). It took 12 minutes 16 seconds,
    and 21 of its 23 sheet pictures equal those of `425b49a` byte for byte;
  * the same [check](evidence/2026-12-11-excel-check-92f6bc1.md) on `92f6bc1`, 37 of 37
    PASS, through the Excel check workflow on the self-hosted runner: all of
    the above, with the other-sector buckets inside the square root (#458),
    whose sample total 3,794,088.06 Excel reproduces, and the three checks
    of the pressed sheet buttons (#436). The Trust Center error path was not
    requested;
  * the same [check](evidence/2026-12-14-excel-check-10734ba.md) on `10734ba`, 37 of 37
    PASS, through the same workflow: all of the above on the EU CRR3 engine
    (#472, #487), whose sample total 2,910,216.20 Excel reproduces, with the
    regression test of 55 items and the calculation modules that no longer
    reach a worksheet (#475). The Trust Center error path was not requested;
  * the same [check](evidence/2026-12-16-excel-check-b5186f0.md) on `b5186f0`, the
    merge of #560 into main, 37 of 37 PASS, through the same workflow: all of
    the above with the securitizations (#537 to #540), whose sample total
    3,308,488.78 Excel reproduces, the regression test of 76 items, the six CSV
    staging sheets and their modules, built, compiled and round-tripped, and
    the Clear inputs command (#516). The Trust Center error path was not
    requested;
  * the same [check](evidence/2026-12-19-excel-check-4baa23d.md) on `4baa23d`, the
    branch of #624, 43 of 43 PASS, through the same workflow: all of the above
    with the flow of a user from the sample to the cleared portfolio data
    (#600), the state of the outputs (#596), the cover (#611), the import of
    the six example CSV files (#529) and the production workbook without the
    regression test (#597). The run before it, on `70aac2b`, failed four
    checks, whose causes #624 fixes. The Trust Center error path was not
    requested.

  A change after `4baa23d` needs a new run. Not yet run in Excel:
  the CSV and staging test modules, `Dev_ExportModules`, and printing. Other Excel versions,
  32-bit Excel and other regional settings, such as the period decimal
  separator, are untested.
* **Regulatory correctness.** The reference and the VBA share the same
  reading of the CRR, so their agreement does not prove that reading is
  right. The hand-calculated tests and the parameter spot checks tie both to
  the regulatory text as transcribed, and the
  [traceability matrix](traceability.md) names them requirement by
  requirement; the
  [BIS check](methodology.md#bis-check) did the same for the Basel prototype,
  and the [CRR3 differences](crr3-differences.md) record what changed since. The nine
  [interpretations](methodology.md#interpretations-and-simplifications-to-review)
  are my readings, implemented: six decided on October 27, 2026 (#29), the
  seventh, the eighth and the ninth on December 14, 2026 (#538, #539, #540); they
  are not independently reviewed, and v0.3.0 reviews them for the certified
  scope. The first [benchmark](benchmark.md) against an independent
  implementation found one such shared misreading: the other-sector buckets
  were added outside the square root (#458). The second (#446) found no bug
  on my side, and a different reading of the scope of MAR21.44. The
  [CRR3 benchmark](evidence/2026-12-15-benchmark-crr3.md) (#488) ran both
  with their closest CRR parameters and found no bug on my side. It compares
  the GIRR, FX, equity, commodity weights, DRC non-securitization, RRAO and
  the securitization weights under CRR parameters. The CSR correlations as
  published, bucket 25 of the securitizations not in the ACTP, the ACTP
  other-sector bucket, the DRC securitization, the separate buckets 3a and
  3b and the vega table stay checked only by my reference. The
  [validation coverage matrix](validation-coverage.md) says, requirement by
  requirement, which evidence covers the workbook, which of it is
  independent, and which issue of v0.6.0 closes each gap (#645). The
  [SBM validation portfolios](evidence/2026-12-23-validation-official-examples.md)
  of the EBA benchmarking ITS put 363 of 397 results at the median of the
  banks' results of the 2025 exercise and none outside their range; a
  distribution is a range, not an expected value, and the differences are
  recorded there (#657). The [delta validation](evidence/2026-12-23-validation-delta.md)
  matches an analytical calculation written from the CRR text on 28 of the
  30 delta cases of the suite: one difference is my reading of decision O3,
  the other a defect of mine on the krone, fixed by #685 (#650). The
  [vega validation](evidence/2026-12-24-validation-vega.md) matches it on all
  6 vega cases and every cell of the vega risk weight table (#651), and the
  [curvature validation](evidence/2026-12-24-validation-curvature.md) on all
  6 curvature cases, for the aggregation of the CVR inputs (#652). The
  [default risk validation](evidence/2026-12-24-validation-drc.md) of the
  non-securitizations matches it on all 10 cases with default risk rows (#653),
  and that of the [securitizations](evidence/2026-12-25-validation-drc-sec.md)
  on all 5 cases with securitization rows, in the ACTP and not (#654). The
  [residual risk validation](evidence/2026-12-25-validation-rrao.md) matches
  it on all 4 residual risk cases, the multipliers of 0 included (#655). The
  [aggregation validation](evidence/2026-12-25-validation-aggregation.md)
  matches the scenario totals, the multipliers and the total on 53 of the 54
  cases, the last differing by decision O3 of the delta validation, and on
  every transitional rule switched on and off (#656). The
  [consolidated report](evidence/2026-12-26-v0.6.0-validation-report.md) of
  v0.6.0 brings these records together; it is a draft until the bank
  portfolio (#641) and the independent review are done (#659).
* **Real portfolios and performance.** Only the synthetic sample and small
  test cases have been run; the engine uses simple loops and has not been
  timed on large inputs.
