# Changelog

Record user-visible and maintainer-visible changes here. Entries under
Unreleased describe integrated work, not a published version.

## [Unreleased]

### Added

- A draft of the [consolidated validation report of v0.6.0](docs/evidence/2026-12-26-v0.6.0-validation-report.md)
  (#659): the outcome of the records of #645 to #658 for each part of the CRR3 profile, the final state of the
  coverage matrix (92 of 96 requirements with independent evidence), every difference, defect and exclusion,
  the check of EBA findings 5 (explained) and 6 (formally excluded), and the parts of the exit condition still open:
  the bank portfolio (#641) and the independent review.
- Automated validation runs (`tools/validation_runs.py`, #658): every case of a suite through the analytical
  calculations and each external implementation that has an isolated environment, with a status per case, source
  and level, PASS, FAIL, EXPLAINED DIFFERENCE, NOT COVERED, NOT RUN or INCOMPLETE INPUT, and a report in Markdown
  and JSON with the workbook commit and the version of each source. A difference is explained only by a reviewed
  entry of `docs/validation-explained.json`, which holds those of the records #650 to #656. The
  [first run](docs/evidence/2026-12-25-validation-runs.md) on the 54 cases of the suite has no FAIL.
- An analytical calculation of the final aggregation written from CRR Articles 325c(2) and 325h(3) and (4) and
  Articles 495s and 495v of Delegated Regulation (EU) 2026/1221 (`tests/analytical_total.py`, #656) and the
  [aggregation validation](docs/evidence/2026-12-25-validation-aggregation.md): the 54 cases of the suite through
  it, the aggregation cases also through the three external implementations, and each transitional rule switched
  on and off. It matches on every case but the one of decision O3 and on every variant; no implementation has the
  multipliers.
- An analytical calculation of the residual risk add-on written from CRR Article 325u and Article 495p of
  Delegated Regulation (EU) 2026/1221 (`tests/analytical_rrao.py`, #655) and the
  [residual risk validation](docs/evidence/2026-12-25-validation-rrao.md): the 4 residual risk cases of the suite
  through it and the three external implementations, with the eligibility conditions of each category. Every
  source matches on every case; the analytical calculation also covers the multipliers of 0. The category of an
  instrument is an input and is not validated.
- An analytical calculation of the default risk charge for securitizations, not in the ACTP and in it, written
  from the CRR text (`tests/analytical_drc_sec.py`, #654) and the
  [securitization default risk validation](docs/evidence/2026-12-25-validation-drc-sec.md): the 5 securitization
  cases of the suite through it and the third external implementation, the only one with this charge. The
  analytical calculation matches on every case, at every tranche and bucket; a tranche with two risk weights stays
  my reading. The tranche risk weight of the non-trading book is an input and is not validated.
- An analytical calculation of the default risk charge for non-securitizations written from the CRR text
  (`tests/analytical_drc.py`, #653) and the [default risk validation](docs/evidence/2026-12-24-validation-drc.md):
  the 10 default risk cases of the suite through it and the three external implementations, every difference
  classified. The analytical calculation matches on every case; the coverage matrix gives it and the third
  implementation their default risk cells. An obligor with two credit qualities stays my reading.
- An analytical calculation of the curvature aggregation written from the CRR text (`tests/analytical_curvature.py`,
  #652) and the [curvature validation](docs/evidence/2026-12-24-validation-curvature.md): the 6 curvature cases of
  the suite through it and the three external implementations, every difference classified. The analytical
  calculation matches on every case; the coverage matrix gives it and the third implementation their curvature
  cells. The CVR are inputs: neither the repricing nor the CVR computation is validated.
- An analytical calculation of the vega charge written from the CRR text (`tests/analytical_vega.py`, #651)
  and the [vega validation](docs/evidence/2026-12-24-validation-vega.md): the 6 vega cases of the suite
  through it and the three external implementations, every difference classified, and every cell of the
  delivered vega risk weight table checked against Article 325ax(2), Table 1. The analytical calculation
  matches on every case; the coverage matrix gives it and the third implementation their vega cells.
- An analytical calculation of the delta charge written from the CRR text (`tests/analytical_delta.py`, #650)
  and the [delta validation](docs/evidence/2026-12-23-validation-delta.md): the 30 delta cases of the suite
  through it and the three external implementations, every difference classified; the coverage matrix
  takes the analytical calculation and the third implementation as sources for the delta charge. It found
  the krone √2 defect of #685.
- A runner of the SBM validation portfolios of the EBA benchmarking ITS (`tools/eba_validation_portfolios.py`,
  #657) and its [record](docs/evidence/2026-12-23-validation-official-examples.md): every candidate
  official source with its version, reuse terms and decision; the 387 portfolios of Annex X run through
  the workbook and compared with the distribution of the banks' results that the EBA published for the
  2025 exercise, high correlation scenario. 363 of 397 results are at the median and none is outside the
  range; the record explains the Bulgarian lev, the FX vega pairs and euro curvature the workbook cannot
  take, and the CSR, GIRR and commodity results off the median. The tool reads local copies of the EBA
  files, which are not committed. The [validation coverage matrix](docs/validation-coverage.md) gives the
  source its cells.
- A synthetic benchmark suite for the CRR3 validation (`tests/benchmark_suite.py`, #649): 54 small
  portfolios, each aimed at one provision or interaction and named with its purpose, CRR articles
  and the coverage matrix requirements it exercises. Every requirement has a case, the gaps of the
  CRR3 benchmark and the currency map cases of #640 among them. `tools/export_benchmark_case.py
  --case ID` and `--suite` write them as benchmark cases; the tests check every export and reconcile
  the VBA engine with the reference on every case, in parallel LibreOffice sessions
  (`lo_runner.run_many`). [Benchmark](docs/benchmark.md#the-synthetic-suite) describes the families.
- An adapter for the third benchmark implementation, the AGPL-licensed Python project of #646
  (`tools/benchmark_python_agpl.py`, #648): it writes the case in the implementation's documented
  JSON format, runs its calculators in their own environment at the pinned commit and reads their
  results back in the levels of the case, listing every row it cannot carry with the reason.
  `--diagnostic` passes my CSR γ and ERM II currencies, the values #647 found configurable. Offline
  tests on a synthetic case run in the repository gate; [benchmark](docs/benchmark.md) documents the
  environment and the steps.
- A reconciliation of the parameters of the three benchmark implementations with the CRR3
  parameters of the workbook ([record](docs/evidence/2026-12-23-benchmark-parameters.md), #647):
  every risk weight, correlation, bucket, specified currency and pair, vega, DRC, RRAO and
  multiplier value of the overlap, classified as equal, different, absent or not comparable, with
  the CRR source of mine and whether a run can use my value without a change to their code. No
  parameter of mine differs from the CRR.
- The qualification of a third benchmark implementation, a Python project under the GNU AGPL v3
  ([record](docs/evidence/2026-12-23-benchmark-agpl-qualification.md), #646): its capabilities read
  in its code at a pinned commit, its own tests run in an isolated environment (22,799 passed), its
  independence from the two earlier implementations, what its license lets into this repository,
  and a go decision on the overlap it can benchmark after #647.
- A [validation coverage matrix](docs/validation-coverage.md) maps each requirement of the
  traceability matrix, and the input rules that change a result, to the evidence that covers it:
  the VBA engine, the Python reference and the hand-calculated tests, which share my reading of the
  CRR, the two external implementations of the benchmarks, and the sources v0.6.0 plans. It names,
  for each gap the CRR3 benchmark left, the issue that closes it. `tools/validation_coverage.py`
  writes it from `docs/validation-coverage.json` and fails when a requirement has no row or a planned
  source is shown as covering (#645).
- Two settings of treatment on `Control` (#669). `COM_SPOT_TENOR`, `CRR` by default, puts a
  commodity delta sensitivity with a tenor of 0 on `SPOT_VERTEX`, or keeps it at 0 with `MAR`, as
  MAR21.13 does. `OFFSHORE_CCY_MAP`, `TRUE` by default, reads an offshore code of `CURRENCY_MAP`,
  such as `CNH`, as its currency, or as a currency of its own with `FALSE`. The log names the
  treatments of each run (`RUN-TREATMENT`), and `Out_Summary` shows them. A workbook built before
  reads the defaults, which keep the earlier results.
- **Clear CSV import** on the ribbon and a **Clear import** button on each `Import_` sheet. After a
  confirmation with Cancel as the default, the first empties every `Import_` sheet and the second
  the sheet it is on, which goes back to `EMPTY`; the input sheets, the outputs and the
  parameters stay (#671).
- `tools/convert_sensitivities.py` converts a long-format sensitivity file, one row per instrument and
  risk factor, into the Delta, Vega and Curvature files of the CSV import, with a mapping file: it adds up
  the rows of each risk factor, pairs curvature up and down, moves rows the mapping says (inflation and
  basis buckets, carbon allowances to `3A`), puts the GIRR and FX rows of currencies outside `CURRENCIES`
  in files of their own and lists every row it leaves out with its reason
  ([`docs/csv/LONG_FORMAT.md`](docs/csv/LONG_FORMAT.md), #639).
- A run that rejects input rows says that its results are incomplete: `Out_Summary` gains
  `RESULT_STATUS` (`COMPLETE` or `INCOMPLETE`) and `REJECTED_ROWS`, the rows skipped with an `ERROR`
  and the positions of an obligor or a securitization split across buckets; `Cover` and `Results`
  then show a warning in red that the capital requirements may be understated, and so does the
  message at the end of the run. The figures stay visible
  ([incomplete results](docs/workbook-guide.md#incomplete-results), #640).
- `CURRENCY_MAP` on `P_General` names the codes of a bank's systems that a GIRR or FX bucket may
  hold in place of a currency (#640). The default reads the offshore `CNH` as `CNY` (CRR Article
  325q(4)), logged once per code with `SBM-CCY-MAPPED`, and gives `XAU`, `XAG`, `XPT` and `XPD` to
  commodity bucket 7 (CRR Article 325as, Table 9): a GIRR or FX row of a metal is skipped with
  `SBM-METAL-INVALID`. The run stops on a row with both or neither of a currency and a bucket, a
  repeated code, a currency outside `CURRENCIES` or a bucket outside `COM_BUCKETS`, and warns on a
  code also in `CURRENCIES` (`PARAM-CURRENCY-MAPPED`). The long-format converter reads the map, so
  `CNH` rows no longer go to the `_unlisted` files, while the rows of a metal stay there even when
  `CURRENCIES` lists it. A workbook built before needs the table:
  rebuild it or start from the template ([methodology](docs/methodology.md)).
- The user manual of 0.5.0, in pandoc Markdown, for someone who receives only the released
  workbook ([`docs/user-manual/v0.5.0/`](docs/user-manual/v0.5.0/README.md), #634): the cover, the
  state of the outputs, the restore of the settings, **Clear portfolio data** and how to pass on a
  workbook without its data. Its PDF is attached to the 0.5.0 release with a checksum file of its
  own; the tag does not hold it.

### Changed

- The methodology says that gold and the other precious metals are commodities of bucket 7 whatever the
  instrument (physical or financial, physically or cash settled), that the other risk factors of such an
  instrument keep their class, and that EBA Q&A 2026_7993 on unallocated gold was rejected without an answer.
- Column I of `In_Vega` is captioned "Underlying maturity at expiry (years)", and the input contract and
  the methodology say that a `GIRR` `YIELD` row takes the residual maturity of the underlying at the expiry of the
  option, its maturity from today minus the option maturity (CRR Article 325ay(1)), with an example. The
  calculation already read it so; no result changes (#689).
- The sections of the navigation bar below Home start at the same height on every sheet, below
  the frozen rows of the staging sheets, so the bar no longer moves when you change sheet and no
  entry is cut by a freeze line (#674).
- The Prototype checks job may take 45 minutes instead of 25: the whole suite, LibreOffice
  included, now takes about 25 minutes on the runner (#676).
- `Cover` shows the entity and the classification of the file under its links, in `C42`, instead
  of at the foot of the mosaic, where a laptop screen needed a scroll to show them. The button row
  of a sheet whose title bar is wider than a laptop screen, such as `Log`, now ends 720 points from
  the left edge, so **Clear outputs** is in view without scrolling (#670).
- The documents name the published v0.5.0 release, with its workbook and its checksum: the
  badge and the current stage of `RELEASING.md`, the README status and quick start,
  `docs/SCOPE.md`, the roadmap, and an addendum to the v0.5.0 closeout record. Its user manual
  follows (#631).
- The repository is now under the Mozilla Public License 2.0, not the MIT License: `LICENSE` holds
  the text of the MPL-2.0, every file with a license header carries its notice, and the README
  gives the notice for the files without one. Releases up to 0.5.0 stay under the MIT License
  (#638).
- Every VBA procedure header names its author in an `AUTHOR` field right before `UPDATED`, and
  `tools/vba_lint.py` rejects a header without it; the two generators of test modules write it
  too (#643). The modules were reformatted in the house style with no change in behavior:
  80-column banners, centered titles, the missing header fields and body sections, aligned
  declarations, released object references, explicit compare modes and lines of at most 120
  characters. A re-raise that keeps the source of the first error is marked as a deliberate
  exception.
- The errors the loaders of the parameters, the risk weight lookups, `CORE_Sheet.SetProtection` and a
  few test helpers raise name the procedure in full as their source, such as
  `CORE_Params.LoadGirr` instead of `LoadGirr`. The message of the error is unchanged (#668).

### Fixed

- The adapter of the second external implementation (`tools/benchmark_rust_gpl.py`) no longer stops on a case
  holding only securitization rows, which the engine does not carry: it leaves the total out, and the comparison
  lists it as mine only (#658).

- The GIRR delta risk weights of the Danish krone, an ERM II currency, are divided by sqrt(2):
  Article 325bd(5a) includes the ERM II currencies in the most liquid currencies sub-category of
  Article 325ae(3), and `GIRR_SPECIFIED_CCY` on `P_GIRR` now holds DKK after the seven currencies of
  Annex I (#685, found by the delta validation of #650). A GIRR position in the krone weighs about
  29% less; the reading is decision O8, and removing the row restores the former result. The VBA
  lint also accepts the inline `' Author:` and `' Updated:` lines of the later house style, which
  the reformatted procedure header uses.
- The adapter of the GPL implementation (`tools/benchmark_rust_gpl.py`) runs a case without DRC or RRAO
  rows: the engine then gives no total, and the adapter leaves such a total out of its results instead
  of stopping (#650).
- A check of `TEST_Acceptance` that fails with an error reports the number and the description of
  that error. Its handler closed the write windows first, which cleared the error, so the line read
  `Error 0: ` (#668).

## [0.5.0] - 2026-12-19

The third tagged version. It closes v0.5.0 - Guided workbook workflow: the state of the outputs,
which says when a result no longer matches the workbook, the restore of the delivered settings,
the command that clears the portfolio data and the guide to where the workbook keeps it, a
production workbook without the regression test, a cover sheet that opens the workbook, and the
flow of a user checked in desktop Excel as one sequence. The CSV import and the table of
currencies of this milestone were done ahead of plan and are already in `[0.4.0]`
([closeout record](docs/evidence/2026-12-19-v0.5.0-closeout.md), #600).

### Added

- The closeout record of v0.5.0 - Guided workbook workflow
  ([`docs/evidence/2026-12-19-v0.5.0-closeout.md`](docs/evidence/2026-12-19-v0.5.0-closeout.md),
  #600): it reconciles the milestone's issues, lists the Excel and hosted evidence, and states the
  exit condition of the roadmap.
- The Excel check follows the flow of a user as one sequence (#600), as the stage `USER_FLOW`: load
  the sample and run, change a parameter and run, restore the delivered values, import, validate and
  commit the example files and run, change an input, a run that fails and a commit that is refused,
  run again, export the results and clear the portfolio data. After each command it checks the
  state of the outputs and the status on `Cover`, `PARAMETERS`, that no command is held busy, the
  application settings and the protection. `TEST_Acceptance.Test_UserFlowInExcel_Silent` runs it,
  and the LibreOffice tests run the same flow without the Excel-only checks.
- A cover sheet (#611): `Cover` is the first sheet and the one the workbook opens on, with the
  name, the version and the scope, the state of the last run (reporting currency, state of the
  outputs, time, total, errors and warnings, parameters) as formulas, links to `Home`, `Results`,
  `Out_Summary` and `README`, a fixed mosaic of steel-blue tiles that fades to white on the left,
  and the entity and classification typed in the new
  `[IDENTITY]` table of `Control`, which the run does not read and Reset parameters keeps. A file
  opened without macros shows a notice to enable them: the workbook module keeps the workbook name
  `FRTB_MacrosEnabled` `TRUE` while macros run and saves it `FALSE`, without marking the file
  changed. Opening the workbook and showing `Cover` check the state of the outputs, as showing
  `Results` or `Out_Summary` does. `Out_Summary` gains `LAST_RUN`, the time of the run; the navigation bar and the Go to
  menu list `Cover` first, and the Excel check has a `COVER` stage.
- The state of the outputs (#596): `Results` I1 and `Out_Summary` E1 show `Outputs: CURRENT`
  after a run, `Outputs: OUT OF DATE` once an input row, a setting or a parameter that the run
  reads differs from it, and `Outputs: NONE` with no result. A run keeps a fingerprint of what it
  read in a hidden cell of `Results`; Validate inputs, Load sample data, Reset parameters and
  Export results compare it with the workbook, and Export results asks before it exports outputs
  that are out of date. Descriptions and references of the tables are not part of it.
  Showing `Results` or `Out_Summary` checks it too: the build and a full synchronization write the
  code of the workbook module from `src/document/ThisWorkbook.cls`, and the export comparison
  requires that code in the workbook module and none in the sheet modules. The exporter records
  the name of the workbook module in `export-manifest.json`, which the comparison reads.
- Clear portfolio data (#599), a command of the ribbon's Data group, empties after a confirmation
  every place where the workbook keeps rows of the portfolio: the six input sheets, the six
  `Import_` sheets with the file name, time, count and fingerprints of their block, a CSV file
  still read in memory, the `Actual`, `AbsDiff` and `Status` columns of `Test_Expected` and the
  outputs and `Log`; the settings and the parameters stay. The workbook guide has a section,
  Portfolio data in the workbook, that lists every place, inside the workbook and in the files it
  writes, that can hold such data and how to pass on a workbook without it; `SECURITY.md` and the
  issue forms point to it.
- The user manual of 0.4.0, in pandoc Markdown, for someone who receives only the released
  workbook ([`docs/user-manual/v0.4.0/`](docs/user-manual/v0.4.0/README.md), #590). Its PDF is
  attached to the 0.4.0 release with a checksum file of its own; the tag does not hold it.

### Changed

- The workbook reports version `0.5.0` (`APP_VERSION`, the cover, the README sheet, the Log start
  lines and the preview image), the version of the tag (#600).
- Clear inputs asks with Cancel as the default button, as Reset parameters does (#599). The
  export procedure's description names the seven sheets it copies.
- The documents name the published v0.4.0 release, with its workbook, its checksum and its user
  manual: the current stage of `RELEASING.md`, whose release step now describes the assets and
  the rule that a published asset is never replaced, `docs/SCOPE.md`, the README status and a
  quick start for the released workbook, and an addendum to the v0.4.0 closeout record (#592).
- `release/v0.5.0`, created from main at the merge of #594, is the active integration branch for
  v0.5.0 — Workbook and user workflow and repository maintenance (#601): the Dependabot entries and
  the integrity check that requires them, the default branch of the Excel check launchers and of
  the branch verifier, the PR template, the current documents and the website name it, and
  `release/v0.4.0` is obsolete.
- Keep milestones issue-only starts on `pull_request` instead of `pull_request_target` (#604): a
  PR of this repository loses its milestone in its own run, a PR from a fork or from Dependabot,
  whose run gets a read-only token, is left to the daily scan, and that HTTP 403 is the only
  refusal the job accepts; every other error fails it with a rate-limit, authorization or request
  annotation. A second job, with `actions: read` only, fails when the scheduled scan is disabled,
  missing for 72 hours or unsuccessful. The integrity check enforces the standard and rejects any
  workflow on `pull_request_target`, and `docs/CI.md`, `docs/REPOSITORY_SETTINGS.md` and
  `docs/GOVERNANCE.md` describe it with the migration that retires the custom Actions policy of #568.
  After the verification on main, the policy was deleted on 2026-12-19: the repository has no
  custom Actions policy, `docs/REPOSITORY_SETTINGS.md` describes the baseline alone, and
  `docs/REPOSITORY_SETTINGS_EVIDENCE.md` records the deletion and the runs that preceded it.
- **Reset parameters** also writes the delivered settings of `Control` (#598): the four switches
  and the multiplier go back to their delivered values, as the nine `P_*` sheets and their
  `[CURRENCIES]` table do, so a run after it reports `PARAMETERS` = `AS DELIVERED`.
  `REPORTING_CCY` is a choice of the run and stays, unless the delivered `[CURRENCIES]` does not
  list it: then it is `EUR` again and a message says so. The confirmation names what is rewritten
  and has **Cancel** as its default button. `M_Setup.RestoreParameters` does the work and returns
  the message.
- The documents quote the milestone titles as renamed on December 19, 2026, in the form
  `vX.Y.Z - Title` (#613): v0.1.0 - Repository foundation, v0.4.0 - Complete calculation engine
  and v0.5.0 - Guided workbook workflow. The roadmap records the new due dates of v0.6.0
  (February 26, 2027) and v0.7.0 (March 26, 2027), which let the COREP work of v0.8.0 start
  after v0.7.0, and marks v0.2.0 closed in its plan. Dated records keep the names in effect
  when they were written.

### Fixed

- Two findings of the first full Excel check with the user flow stage (#600). A run looked out of
  date at once in Excel: the check of the state read the hidden fingerprint on `Results` only by
  its formula, which Excel may not return for a hidden formula on a protected sheet; it now reads
  the value first and the formula after, as LibreOffice needs. The round trip failed on
  `CORE_Staging`, because the VBE writes the constant `1000000000000000#` as `1E+15`; the source
  now writes it that way, and `tools/vba_lint.py` rejects a number with sixteen digits or more.
  When the state differs from the one expected, the user flow check reports the kept and the
  current fingerprints.
- With manual calculation, `Cover` kept the status, the total and the last run it showed before a
  run or a change of the state of the outputs (#600, #627). Writing the state, which ends every
  command that changes the outputs, now calculates `Cover`. The user flow of the Excel check runs
  with manual calculation and no longer calculates the application before it reads `Cover`.
- With manual calculation, the notice of `Cover` about disabled macros stayed visible after the
  workbook opened with macros, and a file saved without a calculation could keep it hidden
  (#600, #628). Setting the name the notice reads, at open and around a save, now calculates
  `Cover`.
- With manual calculation, `Cover` kept the reporting currency and the entity and classification
  of its footer after a change on `Control` that leaves the state of the outputs as it was
  (#600, #629). Showing `Cover` now calculates it.
- The row *Does not cover* of `Home` no longer lists CSR securitization, the correlation trading
  portfolio and the securitization DRC, which the engine calculates since #538, #539 and #540
  (#598). It lists the profiles other than the EU CRR3, the pricing of sensitivities and of the
  risk weight of a tranche, and the COREP reporting templates; *Calculates* says that
  securitizations are included, and a test checks the row against the risk classes of the
  contracts.

- The production workbook no longer offers a regression test it does not have (#597). It has no
  test modules, so **Run regression test** on `Control`, on `Test_Expected` and on the ribbon raised
  a Visual Basic error. `M_Main.RegressionTestAvailable` runs a probe of `TEST_Regression`: without
  it, the build adds no test button, the ribbon hides the **Test** group, and the command says that
  the test is in the development workbook. `Control` and `Test_Expected` say so too, and the Excel
  check verifies both workbooks.
- `docs/contracts.md` lists `CSR_SEC_CTP` among the risk classes of `[VEGA_RW]`, `Results`,
  `Out_RiskClass` and `Out_Buckets`, counts twenty-one rows on `Results` and sixty-three on
  `Out_RiskClass`, and gives `TOTAL_BEFORE_MULTIPLIER` as the SBM after its multiplier plus the
  whole `DRC` plus `RRAO`, as the code computes it (#592).

v0.5.0 is a prototype. Its LibreOffice reconciliation with the independent reference and its
desktop Excel checks on one host are recorded; the tag publishes no workbook, and regulatory
certification is not claimed.

## [0.4.0] - 2026-12-17

The second tagged version. It closes v0.4.0 — Calculation engine completion: the engine on the EU
CRR3 profile, securitizations, the benchmarks against independent implementations, the
traceability matrix, the input and output contracts and the calculation separated from worksheet
access. The tag carries the whole tree, so this section also holds the work done ahead of plan for
v0.5.0 — Workbook and user workflow (the CSV import, the table of currencies) and v0.7.0 —
Operational hardening (#534) ([closeout record](docs/evidence/2026-12-17-v0.4.0-closeout.md), #586).

### Added

- The closeout record of v0.4.0 — Calculation engine completion
  ([`docs/evidence/2026-12-17-v0.4.0-closeout.md`](docs/evidence/2026-12-17-v0.4.0-closeout.md),
  #586): it reconciles the milestone's issues and the v0.5.0 and v0.7.0 issues the tag carries,
  lists the Excel and hosted evidence, and states the exit condition of the roadmap.
- A report, on every run, of the parameters that differ from the delivered CRR3 values (#534). The
  build keeps a copy of `[SETTINGS]` and of every parameter table on a hidden, protected sheet,
  `Delivered`. Every run and every **Validate inputs** compare the tables with it, on the columns the
  run reads, and log one `WARN` line for each row that differs (`PARAM-MODIFIED`, with the key, the
  value and the delivered value), is not delivered (`PARAM-ADDED`) or is missing (`PARAM-REMOVED`);
  `REPORTING_CCY` is not compared. A new `Out_Summary` item, `PARAMETERS`, is `AS DELIVERED`,
  `MODIFIED` or `NOT COMPARED`. The run goes on. A workbook without the sheet runs with one
  `PARAM-DELIVERED-MISSING` warning. The reference implementation applies the same comparison, and
  the tests compare its findings with the Log line by line; the contracts, the methodology and the
  workbook guide describe it. The invalid-row variant of the acceptance checks now has two warnings:
  it switches on `FX_CURVATURE_DIVISOR`, off in the template.
- A check of the GIRR cross-currency basis over its own currency (#533). A `GIRR` `XCCY` row of
  `In_Delta` or `In_Vega` whose qualifier is the currency of its own bucket, such as `EUR` over `EUR`,
  is now skipped with the ERROR finding `SBM-GIRR-XCCY-OWN`, whatever `GIRR_XCCY_BASES` holds; before,
  it entered the charge as a basis at 0% with every other risk factor. It is a fixed input check, not a
  parameter. A basis of another currency over `EUR` or `USD` is unchanged. The reference implementation
  applies the same rule; the contracts, the methodology, the workbook guide and the notes of the
  `Qualifier` column describe it.
- A table of the currencies a run accepts, `CURRENCIES` on `P_General` (#532): the active currencies
  of ISO 4217 (List One published on 2026-09-17) without fund codes, precious metals, units of account
  and test codes, and `BGN` and `HRK`, which Annex II of Delegated Regulation (EU) 2022/2058 still
  names among the most liquid pairs; another code is added as a row. A `GIRR` or `FX`
  row whose bucket is not in the table is now skipped with `SBM-BUCKET-INVALID` in delta, vega and
  curvature, where any three-character text was a bucket before, so a mistyped code no longer becomes
  a bucket of its own. The run stops when a code of the table is not three letters, or when the
  reporting currency or a currency of `GIRR_SPECIFIED_CCY`, `GIRR_XCCY_BASES`, `GIRR_GAMMA_PAIRS`,
  `FX_RW_PAIRS` or `FX_SPECIFIED_PAIRS` is not in it. The reference implementation applies the same
  rules; the contracts, the methodology and the workbook guide describe them.
- The commands of the CSV import, where a person finds them (#529). The ribbon tab has a **CSV import**
  group: an **Import CSV** menu with one entry per file, **Validate staging**, enabled when a staging
  sheet holds rows, **Commit import**, enabled when every staging sheet with rows is `VALID`, and a
  **CSV templates** menu that saves the header line of a file (`M_Main.WriteCsvTemplate_Silent`). The
  states follow the statuses of the staging sheets, which an import, a validation and a commit refresh;
  a command still checks again when it runs. Each staging sheet has the buttons **Import ... file**,
  **Validate staging** and **Commit import**, with the pressed look of the other buttons, and a note on
  its `Status` label that says what each status means. `docs/csv/templates` holds the blank template
  and `docs/csv/examples` the sample portfolio of each kind, written and checked by
  `tools/csv_contract.py`; the sample test now imports the committed examples. The workbook guide has
  the flow and the statuses, `docs/ribbon.md` the commands and `docs/contracts.md` the entry points and
  the findings of a CSV file. Four new icons. The full profile of the Excel check has a CSV import stage:
  in a copy of the development workbook it imports, validates and commits the six examples after Clear
  inputs and requires the sample total (`CSV_IMPORT`), and compares the templates the workbook writes with
  `docs/csv/templates` (`CSV_TEMPLATES`).
- The commit of the validated staged rows, third step of the CSV import (#528). `M_Main.CommitStaging_Silent()`
  and the command `CommitStaging`, which first asks with Cancel as the default and names each input
  sheet with its rows replaced or left as it is, refuse unless the validation is current. Each staged
  text becomes the value a person types in its column: a number, a flag, a numeric bucket as a number,
  or a text after an apostrophe, never a formula. The rows of each input sheet with staged rows are
  replaced in one write that keeps the format and the data validation, except that a cell of the text
  format that takes a number gets the General format, then read back; an error at the write or the
  read-back puts every input sheet back, formats included, and verifies it. The committed staging sheets become
  `COMMITTED`, and an edit of their rows makes them `EDITED`; a second commit needs a new validation. The
  outputs are cleared. The outcome is `RESULT=COMMITTED`, `REFUSED` or `FAILED; rollback=...`, with the
  `Log` codes `IMPORT-COMMIT-*`. `TEST_Staging` now makes 353 checks, and a test commits the sample
  exported to CSV and gets the regression total.
- The validation of the staged rows, second step of the CSV import (#527). `M_Main.ValidateStaging_Silent()`
  and the command `ValidateStaging` check the rows of every staging sheet with the checks of a field
  of a file, since a cell may have been corrected by hand, then give the rows without such a finding
  to the rules of the run, with the parameters and the settings of the workbook: a staged row the
  run would skip is an error with the code the run logs. Each finding is a line of `Log` with the
  new origin `IMPORT`, the staging sheet and its row, the CSV line, a link to the staged cell and the
  field; the cell is marked with the fail or the warning color. A warning does not block the commit.
  Each staging sheet with rows becomes `VALID` or `INVALID` and keeps a fingerprint of the
  validation, which covers the staged rows, the input sheets, the parameters and the settings: any
  change after it makes the status `OUT OF DATE`. A parameter that would stop a run is one
  `IMPORT-PARAMETERS` error. The outcome is `RESULT=VALID`, `INVALID`, `REFUSED` or `FAILED`; nothing
  reaches an input sheet. `TEST_Staging` now makes 277 checks.
- The credit spread risk of securitizations not in the alternative correlation trading portfolio,
  the risk class `CSR_SEC_NCTP`, for delta, vega and curvature (#538; CRR Articles 325am to 325ao).
  The new sheet `P_CSR_SEC` holds the 25 buckets and risk weights of Table 7
  (`CSR_SEC_NCTP_BUCKETS`) and the correlations (`CSR_SEC_NCTP_PARAMS`): 40% between two tranches,
  80% between two vertices, 99.9% between a bond and a CDS curve, 0% across buckets. The qualifier of
  a row is the tranche; the bucket, which follows the credit quality and the sector of the tranche,
  is an input. Bucket 25, the other sector, takes the sum of the absolute weighted sensitivities and
  is added to the requirement of the risk class outside the square root while `OTHER_ADDED` is
  `TRUE`, for vega and curvature too; `Out_Buckets` marks it `ADDED`. `VEGA_RW` weighs the class at
  100%. The sample has six delta, one vega and two curvature rows of the class, and the in-workbook
  regression test has 64 items. The readings are the seventh
  [interpretation](docs/methodology.md#interpretations-and-simplifications-to-review).
- The credit spread risk of securitizations in the alternative correlation trading portfolio, the
  risk class `CSR_SEC_CTP`, for delta, vega and curvature (#539; CRR Articles 325ak and 325al). A
  row stands for one issuer of an underlying exposure, bond or CDS, at the vertices of
  `CSR_TENORS`; the bucket is an input. `P_CSR_SEC` gains three tables: `CSR_SEC_CTP_BUCKETS`, the
  18 buckets and risk weights of Table 6 with a rating group and a sector group each;
  `CSR_SEC_CTP_PARAMS`, the correlations of 35% between names, 65% between tenors and 99% between
  a bond and a CDS curve; and `CSR_SEC_CTP_GAMMA_RATING`, the rating factor across buckets, 50%
  between buckets 1-10 and 11-17. The sector factor is `CSR_GAMMA_SECTOR` of `P_CSR`. Bucket 18,
  the other sector, takes the sum of the absolute weighted sensitivities and stays inside the square
  root with 0% to every other bucket. `VEGA_RW` weighs the class at 100%; a tranche without an
  implied volatility has no vega row. The rule `SBM-CLASS-NOT-IMPLEMENTED` is gone: every risk
  class of the drop-down is calculated. The sample has six delta, one vega and one curvature row of
  the class, and the in-workbook regression test has 73 items. The readings are the eighth
  [interpretation](docs/methodology.md#interpretations-and-simplifications-to-review); the index
  treatment of Article 495t is not implemented.
- The default risk charge of securitizations, outside and inside the alternative correlation
  trading portfolio (#540; CRR Articles 325z to 325ad). The new input sheet `In_DRC_SEC` takes one
  row per position: the portfolio (`NCTP` or `CTP`), the pool, the tranche, the bucket, the product
  (`TRANCHED` or `NON_TRANCHED`), the risk weight of the tranche in the non-trading book, the credit
  quality of a non-tranched product, the market value, the maturity and a cash flag. The gross
  jump-to-default is the market value, scaled by maturity as for the non-securitizations, and
  positions net within one portfolio, pool, tranche and product. A tranche weighs `RW_FACTOR` (8%)
  times its risk weight, a non-tranched product of the ACTP the weight of its credit quality in
  `DRC_RW`; outside the ACTP, a tranche whose positions are all cash is capped at its fair value.
  Outside the ACTP the buckets are the 45 of `DRC_SEC_BUCKETS` on `P_DRC`, each floored at zero and
  added; in the ACTP each index is a bucket, the hedge benefit ratio spans the whole portfolio and
  a negative bucket counts at `ACTP_NEGATIVE_FACTOR` (0.5). The new output sheet `Out_DRC_SEC`
  shows the groups and the buckets; `Out_Summary` and `Results` show `DRC_SEC_NCTP`, `DRC_SEC_CTP`
  and `DRC`, the sum of the three parts with no diversification, which enters the total. Twelve
  `DRC-SEC-*` rules log every rejected row and group. The sample has ten rows, which add 298,543 to
  the DRC, and the in-workbook regression test has 76 items. The readings are the ninth
  [interpretation](docs/methodology.md#interpretations-and-simplifications-to-review). A sixth
  kind of CSV file, `DRC_SEC`, loads `In_DRC_SEC`: its records are staged on the new sheet
  `Import_DRC_SEC` by `ImportDrcSecCsv` or `ImportCsv_Silent`, with the ribbon and the navigation
  bar pointing to it. The `HEADER_NOTES` acceptance check now covers the notes of `In_DRC_SEC`.
- Five staging sheets, `Import_Delta`, `Import_Vega`, `Import_Curvature`, `Import_DRC` and
  `Import_RRAO`, and the staging step of the CSV import (#526). `CORE_Staging` writes the records the
  reader holds on the sheet of their kind, every value as text in cells set to the text format first,
  with the line of each record in the file; it reads every cell back and compares it with the file,
  and on any error puts the rows, their formulas and numbers and the block above the table back. The
  block holds the file name, the time, the count, the status and a fingerprint of the staged rows; an
  edit is found from the rows, without event code. `M_Main.ImportCsv_Silent(kind, path)` returns
  `RESULT=LOADED`, `REJECTED`, `REFUSED` or `FAILED` and never replaces edited rows; the commands
  `ImportDeltaCsv` to `ImportRraoCsv` ask for a file and ask before they replace edited rows. The
  sheets have a purple tab, a CSV IMPORT section in the navigation bar and the **Go to** menu, and the
  protection of the input sheets. `TEST_Staging`, run in LibreOffice by `tests/test_staging.py`,
  makes 180 checks. The fingerprint is kept in a locked cell of the block, not in a workbook name,
  because the test host does not keep a text in a name. Desktop Excel does not run the test yet (#529).
- The reader of the CSV files in the workbook, second step of the CSV import (#525).
  `CORE_CsvReader` reads a file of an input sheet as bytes (strict UTF-8, the quoting rules, the
  header by name, each field by its type) and keeps in memory the text of every record in the column
  order of the sheet, its physical line and the sorted findings. It converts no value and writes no
  sheet; it takes the size of a file before opening it and refuses one above the limit.
  `M_Main.ReadCsv_Silent(kind, path)` returns the outcome as one line: `RESULT=ACCEPTED`,
  `RESULT=REJECTED` with the first finding, or `RESULT=FAILED`. `CORE_CsvSchema`, the format for the
  reader, and `TEST_CsvData`, the cases with what the reference reader finds in them, are generated
  by `tools/build_csv_modules.py`, and the repository check fails when they are not current.
  `TEST_Csv`, run in LibreOffice by `tests/test_csv_reader.py`, reads the 62 cases of
  `tests/csv/cases.json` (eleven are new: the range of a number, UTF-8 sequences, the order of the
  header findings), each as written, with a byte order mark and with CRLF line ends, from an array
  and from a file: the findings, the kept values, the lines and the messages are those of the
  reference reader. The messages of a read that fails are in `docs/csv/contract.json` under
  `failures`. `tools/vba_lint.py` now knows the file statements and hexadecimal literals. Desktop
  Excel does not run the test yet (#529).
- The format of the CSV files that will load the five input sheets, first step of the CSV import
  with staging, validation and commit (#524). [`docs/csv/CSV_CONTRACT.md`](docs/csv/CSV_CONTRACT.md)
  fixes the encoding, delimiter, quoting, header, numbers, limits and the findings of reading a
  file; `docs/csv/contract.json` is generated from the input contracts by `tools/csv_contract.py`,
  which also holds a reference reader. `tests/test_csv_contract.py` runs 51 cases through it, each
  as written, with a byte order mark and with CRLF line ends; the VBA reader will have to give the
  same findings.
- **Clear inputs**, a command on the ribbon tab next to **Load sample data** (#516). After a
  confirmation it deletes every row of the five input sheets, also below the 200 pre-formatted
  rows, and empties the outputs; headers, header notes, formats, data validation, settings and
  parameters stay. Until now the sample rows had to be deleted by hand on each sheet, and a row
  left behind was added to the result without a warning. `M_Main.ClearInputs` does the same
  without a dialog, and the stage `RIBBON_COMMANDS` of the full Excel check runs it.
- `tools/Update-Workbook-ASA.cmd`, a double-click launcher that updates the checkout to a branch of
  origin (`main` by default) with a fast-forward pull, stops on local changes to tracked files,
  copies an existing `dist\K-FRTB-ASA.xlsm` with a timestamp in its name, and builds a development
  workbook with `Build-Workbook.ps1 -RunTests -Force` (#520). It runs from a copy in the temporary
  folder, because switching the branch can rewrite the launcher while it runs.
- The benchmark of the CRR3 profile ([record](docs/evidence/2026-12-15-benchmark-crr3.md), #488).
  Both adapters take `--regime crr`: the Python implementation runs its EU regime with the two
  multipliers of Delegated Regulation (EU) 2026/1221 set to 1, and the Rust engine its CRR2
  jurisdiction, which now also takes the two securitization classes. The case adds
  `TOTAL_WITHOUT_MULTIPLIERS` to its summary and a `crr3-coverage` variant with rows for the CRR3
  provisions the sample leaves untouched. Neither implementation has a CRR3 parameter set; the
  record gives, area by area, what each compares. No difference is a bug on my side: the others are
  departures on the other side (the securitization correlations and bucket 25, the ACTP
  other-sector bucket, the DRC maturity), parameter sets older than CRR3 (the CSR weights and γ,
  bucket 3a, the vega table), treatments the EU regime lacks (ERM II, one inflation factor per
  currency, the 20 CSR buckets) and two interpretations already recorded.
- The first benchmark against an independent implementation, a Python project under the MIT
  license ([record](docs/evidence/2026-12-11-benchmark-python-mit.md), #445).
  `tools/benchmark_python_mit.py` translates the benchmark case into its inputs, runs it at a pinned
  commit in its own environment and reads its results back; `tools/compare_benchmark.py` compares
  two results files with the tolerance of [`docs/benchmark.md`](docs/benchmark.md);
  `tests/test_benchmark_adapter.py` tests both without the other implementation. On the sample, GIRR,
  commodity, FX, every vega and curvature charge, DRC and RRAO match; the CSR non-securitization and
  equity delta charges differ because my engine adds the other-sector buckets outside the square
  root, a bug on my side (#458). On the invalid-row variant, the DRC risk weight of an obligor with
  two credit qualities differs too: I keep the worst one (#142), an interpretation.
- The second benchmark, against an independent Rust engine with Python bindings under the GNU GPL v3
  ([record](docs/evidence/2026-12-11-benchmark-rust-gpl.md), #446).
  `tools/benchmark_rust_gpl.py` translates the benchmark case into its risk table and reads its
  measures back, with the engine pinned in `tools/benchmark_rust_gpl_requirements.txt` in its own
  environment; `tests/test_benchmark_adapter_rust.py` tests the translation without the engine. No
  difference is a bug on my side. Three departures from the MAR text are on the other side: its
  CSR sector correlation table does not match MAR21.57 Table 5, it reports `S_b` of bucket 16 as
  `K_b`, and it does not floor or cap the DRC maturity (MAR22.15-18). With my CSR correlations and
  the floored and capped maturity (`--diagnostic`), the sample matches at every level but that
  `S_b`. On the invalid-row variant, the engine divides only the GIRR tenor weights by sqrt(2)
  (MAR21.44) and takes the first credit quality of BANK_A (#142): two interpretations I keep.
- The full Excel check of `b5186f0`, the merge of #560 into main, through the self-hosted runner
  ([record](docs/evidence/2026-12-16-excel-check-b5186f0.md), #564): 37 of 37 PASS, with
  `RIBBON_TAB_SHOWN` not run by design and the Trust Center error path not requested. Excel
  reproduces the sample total 3,308,488.78 and the variant's 3,491,900.75 of the reference with
  the securitizations, the regression test passes its 76 items, and both round trips find the 24
  and 16 modules of the commit, with the CSV and staging modules. The run does not import a CSV
  file (#529).
- The full Excel check of `10734ba` through the self-hosted runner, the first of the EU CRR3
  engine ([record](docs/evidence/2026-12-14-excel-check-10734ba.md), #487): 37 of 37 PASS, with
  `RIBBON_TAB_SHOWN` not run by design and the Trust Center error path not requested. Excel
  reproduces the sample total 2,910,216.20 and the variant's 3,093,628.16 of the reference, the
  regression test passes its 55 items, and both round trips find the 18 and 13 modules of the
  commit, with the four that #475 added.
- The full Excel check of `92f6bc1` through the self-hosted runner
  ([record](docs/evidence/2026-12-11-excel-check-92f6bc1.md)): 37 of 37 PASS, with
  `RIBBON_TAB_SHOWN` not run by design and the Trust Center error path not requested. Excel
  reproduces the sample total 3,794,088.06 and the variant's 3,833,596.34 after #458, and the
  regression test passes its 52 items.
- The [traceability matrix](docs/traceability.md) (#473): 73 requirements of the scope, each with
  its CRR article or delegated act, the MAR paragraph it corresponds to, its formula, its
  parameters, the VBA procedure, the reference function, the tests and the items of `Test_Expected`.
  The rows are in `docs/traceability.json`; `tools/traceability.py` writes the document from them
  and fails on a name that does not exist, on a row that is not covered and names no issue, on a
  parameter table, `Code | Value` parameter or item of `Test_Expected` that no row names, and on a
  document that no longer matches. The repository check runs it, and
  `tests/tooling/test_traceability.py` tests it with one deliberate defect of each kind. All 73 rows
  are covered. The check reads names: it does not prove that a procedure implements its formula or
  that a test exercises its row. Writing and reviewing the matrix showed requirements without a
  hand-calculated test, which `tests/test_reference.py` now has: the sum of the absolute values in
  the other-sector buckets for equity delta and for vega, the vega aggregation across buckets, the
  scenario total over the risk classes and components, the largest scenario and the reported one on
  a tie, the curvature aggregation across buckets with the squared correlation in each scenario and
  with psi, two repo rates of an index bucket (decision O4), the tenors off the vertices, the LGD of
  each seniority and of a row (decision O7), the JTD at its floor and cap, and a negative RRAO
  notional. `test_branches_outside_the_sample_reconcile` runs the VBA in LibreOffice on the branches
  the sample does not reach and reconciles them with the reference. No test found a difference.
- The [input and output contracts](docs/contracts.md) (#474): every column of the five input sheets
  with its type, unit, sign, accepted values, default and cell rule; the 55 rules that reject or
  keep a row, each with its `Log` code, level, field, message and effect; the 29 tables of settings
  and parameters of `Control` and the `P_*` sheets, each with its columns, its keys and the 65 rules
  that stop the run with their messages (38 before the guards of #491); every column of `Results`, `Out_Summary`, `Out_RiskClass`,
  `Out_Buckets`, `Out_DRC` and `Log`, the 13 items of `Out_Summary` and the rows of `Results`; the
  lines of the run and the state of an empty or failed output. The contracts are in
  `docs/contracts.json`, with 109 example rows that break a rule, 18 that look unusual and are
  accepted, 101 example edits of a table that stop the run (66 before #491) and 16 that are
  accepted.
  `tools/contracts.py` writes the document from them and fails on a `LogMessage` call of the source
  that no contract names, or names with another level, field or message, on a rule the source does
  not log, on a column or a row the workbook does not have, on a table, a header or a key that the
  template does not show or a loader does not read as the contract says, and on an error the source
  raises whose message is not a rule that stops the run, or the other way round. The repository
  check runs it, and `tests/tooling/test_contract_check.py` tests it with one deliberate defect of
  each kind. `tests/test_contracts.py` runs every example row through the reference and, in
  LibreOffice, through the VBA engine: the `Log` shows each row with its code, field and message and
  nothing else, the engine agrees with the reference, and **Validate inputs** logs the same lines.
  It runs every example of a table in one LibreOffice session on the default workbook: a table that
  breaks a rule stops the run and **Validate inputs** with the message of the rule and leaves the
  outputs empty, and an accepted shape finishes and agrees with the reference. No example has a
  third outcome: the 15 shapes of a table that the run neither rejected with a message of its own
  nor gave a meaning now stop it (#491, under Changed). The reference now reads a table as the VBA does in two places where it differed: a table
  ends at a blank first cell or at the next tag, and the first row of a repeated key is used. The
  workbook guide and the methodology point to the contracts for the columns, the keys and the rules;
  `tests/test_numeric_contract.py` keeps the numeric text and the look of the empty outputs, and the
  stops it tested are examples of the contracts.
- The [map of worksheet access](docs/sheet-access.md) of the calculation modules, the first step of
  the separation of the calculation from the sheets (#475). `tools/sheet_access.py` reads
  `src/modules` and finds the procedures that reach a worksheet: their code names an object of
  Excel, declares something `As Object` or reads a member that is not one of a `Collection` or of
  `Err`, or they call a procedure that does. `docs/sheet-access.json` lists the 56 procedures of
  `CORE_DRC`, `CORE_Params`, `CORE_RRAO`, `CORE_SBM` and `CORE_Util` that do today, each with what
  it reads or writes and the step of the plan that moves it to the input layer, the output layer
  or the sheet layer; `CORE_Config` has none. The repository check fails on a new access in a
  calculation module and on a procedure of the list that no longer reaches a worksheet, so the list
  only shrinks; `tests/tooling/test_sheet_access.py` tests it with one deliberate defect of each
  kind. No VBA changes: the plan has nine steps, and this is the first.
- A check of the preview image (#501). `tools/social_preview.py` compares every figure and scenario
  bar of `docs/assets/FRTB_social_preview.html` with the expected values of the sample in
  `M_Setup` and its version with `APP_VERSION`, and checks that `FRTB_social_preview.png` is
  1280 x 640 and was rendered from the HTML as it is: the render, `--render`, stores the SHA-256 of
  the HTML in the PNG. The repository check runs it, and `tests/tooling/test_social_preview.py`
  tests it with one deliberate defect of each kind.

### Changed

- The workbook reports version `0.4.0` (`APP_VERSION`, the README sheet, the Log start lines and the
  preview image), the version of the tag (#586).
- The COREP reporting templates of the alternative standardized approach are in the v1.0 scope
  (#548), and milestone v0.8.0, until now a reserve, brings them by April 30, 2027; the due dates
  of v0.9.0 and v1.0.0 do not change. The roadmap lists the new milestone and the new name of
  v1.0.0, "First certified release". The workbook fills no template yet.
- Securitizations are in the v1.0 scope (#537), revising the decision of December 11, 2026 (#471):
  CSR securitization not in and in the correlation trading portfolio (#538, #539) and their default
  risk charge (#540) come in v0.4.0. The scope records two choices: the default risk weight of a
  securitization (CRR Article 325aa(1)) is an input per position, not a parameter, and the residual
  risk of the correlation trading portfolio (Article 325u(2)(b)(ii)) is entered on `In_RRAO` under
  `OTHER`. The workbook does not change yet: securitization rows are still rejected.
- The roadmap links the milestones after v0.4.0, created on GitHub on December 14, 2026 (v0.5.0,
  v0.6.0, v0.7.0, v0.9.0 and v1.0.0, with their due dates), and records that the CSV import of
  v0.5.0 (#524 to #529) is integrated through `release/v0.4.0` (#523).
- The main command is **Run FRTB-ASA**, the name of the workbook, instead of **Run FRTB-SA** (#519):
  the ribbon button and its screentip, the buttons on `Control` and `Results`, the note the output
  sheets show before a run (`No results yet: press Run FRTB-ASA.`), the steps on `Home`, `README` and
  `Test_Expected`, the contracts and the guides. The macro is still `RunFRTB`. Where the text speaks
  of the method, FRTB-SA stays.
- The preview image and the website page show the CRR3 engine (#501). The image had the figures of
  the Basel MAR engine, total 3,877,793; it now shows the sample under the EU CRR3: total
  2,910,216, the SBM of the three scenarios, the SBM after the 0.9 multiplier, DRC 188,543, RRAO
  77,500 and the five risk classes of the low scenario, with the label EU CRR3 and the version of
  the workbook. On `index.html` the formula names the 0.9 multiplier of the SBM, the note names
  the EU CRR3 and the tag `basel-mar-final`, and the parameter sheets are described with their CRR
  article references.

- `release/v0.4.0` is the active integration branch, for v0.4.0 — Calculation engine completion and
  repository maintenance (#451). It starts at the commit tagged `v0.3.0`. Dependabot, the integrity
  check, the Excel check launchers, the branch verifier, the PR template and the current documents
  name it; `release/v0.3.0` is obsolete and is deleted under the release-branch lifecycle.
- The scope v1.0 will certify is decided ([scope](docs/SCOPE.md#v1-scope-decisions), #471):
  securitizations are excluded, the regulatory profile is the EU CRR3 only, and the certified
  engine is the Excel/VBA workbook, with the Python reference kept as an independent source of
  expected values. The CRR3 legal sources are listed in the scope. The engine, its parameters and
  every recorded result still follow Basel MAR21-MAR23 until #472.
- The [CRR3 differences](docs/crr3-differences.md) register where the CRR3 profile differs from the
  engine, provision by provision, with the article for each and its class (#472). The main ones:
  20 CSR buckets instead of 18, a split carbon bucket and no 0-year tenor in commodity, the
  202 currency pairs of Delegated Regulation (EU) 2022/2058 in place of the first-order crosses,
  DRC risk weights by credit quality step (an AA exposure moves from 2% to 0.5%), the √2 divisors
  for specified currencies and pairs required instead of optional, and the mandatory transitional
  rules of Delegated Regulation (EU) 2026/1221, such as the 0.9 multiplier on the SBM. The engine
  does not change yet. I decided its nine open points on December 12, 2026: among them, a spot
  commodity sensitivity moves to the 0.25-year vertex, the Danish krone keeps its ±2.25% ERM II
  band, the mandatory transitional rules are always on, and the engine offers the optional reliefs
  of Articles 495q and 495v.
- The archive tag `basel-mar-final` keeps the last Basel MAR21-MAR23 state of the engine, `c8131e7`
  on main, before #472 moves it to the EU CRR3 ([releasing](RELEASING.md#-version-convention)).
  Archive tags `basel-*` are annotated, sit on a main commit and are protected like the version tags
  ([settings](docs/REPOSITORY_SETTINGS.md)). The [benchmark](docs/benchmark.md#after-the-move-to-crr3)
  records of #445 and #446 compare that state; from the first engine change of #472 they are no
  longer directly comparable, and the CRR3 profile gets a benchmark of its own before v1.0.
- CSR non-securitization follows CRR Articles 325ah-325aj (#472, first area). `P_CSR` holds the 20
  buckets of Table 4 with their rating group (steps 1 to 3, steps 4 to 6, any step for bucket 1, the
  other sector, investment-grade and high-yield indices), the sector groups of Table 5 and bucket 18
  as the other sector. Bucket 10 has a risk weight per credit quality step, so its delta rows name
  the sub-bucket `10A` (step 1, 1.5%) or `10B` (steps 2 to 3, 2.5%); both are aggregated in bucket
  10, and a delta row in bucket 10 without the step is rejected (`SBM-CSR-SUBBUCKET`). γ(rating) is
  a parameter matrix by rating group, `CSR_GAMMA_RATING`, in place of the scalar `GAMMA_RATING`: it
  follows Article 325aj with decision O3, 50% between the index buckets 19 and 20, and between
  bucket 1 and either index bucket. The sample moves to the CRR buckets (2 to 3, 3 to 4, 11 to 13,
  16 to 18, 17 to 19): the CSR delta charge rises from 42,464.09 to 45,205.07 (medium scenario) and
  the total from 3,794,088.06 to 3,795,972.08. The reference, the independent defaults, the expected
  values, the acceptance data, the input validation (which reads the sub-buckets from `P_CSR`) and
  the template are updated; the other areas still follow MAR.
- GIRR and FX delta follow CRR Articles 325l, 325ae-325ag, 325q and 325av-325aw (#472, second area),
  all as parameters. The two sqrt(2) settings on `Control` are on by default, since the CRR makes
  the divisions mandatory: `GIRR_SPECIFIED_CCY` holds the most liquid currencies of Delegated
  Regulation (EU) 2022/2058, Annex I, and `FX_SPECIFIED_PAIRS` the 202 most liquid pairs of its
  Annex II; the first-order crosses of MAR21.88 count only with `FIRST_ORDER_CROSSES` on `P_FX`, off
  by default. GIRR inflation is one risk factor per currency (`INFLATION_RISK_FACTOR` = `CURRENCY`
  on `P_GIRR`; `CURVE` keeps one per curve), for delta and vega. A GIRR cross-currency basis row
  names the currency its basis is over, from `GIRR_XCCY_BASES` (EUR, USD): the sample row D010
  now names EUR, and a row with another qualifier is rejected (`SBM-GIRR-XCCY-BASE`). The ERM II
  treatment is two tables with a date and a source on each row: `GIRR_GAMMA_PAIRS` (a correlation
  per pair of currencies; the euro and the Danish krone at 80%) and `FX_RW_PAIRS` (a weight or a
  divisor per pair; EUR/DKK at 2.25%), whose pairs are not divided by sqrt(2) as well. On the
  sample the GIRR delta charge falls from 56,980.23 to 40,291.11 and the FX delta charge from
  396,465.64 to 280,343.54 (medium scenario), both by sqrt(2), and the total from 3,795,972.08 to
  3,652,068.39. The reference, the independent defaults, the expected values, the acceptance data
  and the template are updated; commodity, vega, curvature, DRC and RRAO still follow MAR.
- Commodity delta follows CRR Articles 325p and 325as-325au (#472, third area), all as parameters.
  `COM_BUCKETS` and `COM_GAMMA` on `P_COM` hold the buckets by label: bucket 3 is electricity (60%),
  `3A` EU ETS carbon trading (40%) and `3B` other carbon trading (60%); the three share the 40%
  commodity correlation and count among buckets 1 to 10 (decision O5). The new column
  `RHO_TENOR_DIVISOR` divides the tenor correlation of a bucket: 99.1% for `3A` until December 31,
  2029 (Delegated Regulation (EU) 2026/1221, Article 495r), 100% elsewhere. `COM_TENORS` starts at
  0.25 years (Article 325p(2)); a delta row with a tenor of 0 goes to the vertex `SPOT_VERTEX`
  names, 0.25 years, with a warning in the log (`SBM-COM-SPOT-VERTEX`, decision O6). The input
  validation accepts the text labels it reads from `P_COM`, and its bucket rule now matches the
  listed labels in one text to stay within 255 characters. Bucket labels sort by their number and
  then by text (3, 3A, 3B, 4). The sample row D031, spot gold, is entered at 0.25 years; no sample
  result changes. The reference, the independent defaults, the acceptance data and the template are
  updated; vega, curvature, DRC and RRAO still follow MAR.
- Vega risk weights follow CRR Article 325ax(2) (#472, fourth area), as a parameter table. `VEGA_RW`
  on `P_General` holds the weight of each risk class and bucket: 100%, and 77.78% for equity large
  cap and indices; a row with the bucket `*` covers every bucket without a row of its own. It
  replaces the key `RW_SIGMA` and the liquidity horizons of `VEGA_LH`, which the CRR does not have;
  a run without a row for a risk class stops with "No vega risk weight". The sample's equity vega
  falls from 348,369.33 to 348,361.51 (medium scenario), the SBM from 2,937,978.99 to 2,937,970.73
  and the total from 3,652,068.39 to 3,652,060.13. The vega, curvature and equity parameters, the
  same in value, cite their CRR articles (325g, 325o, 325ap-325ar, 325ax, 325ay), and the FX
  curvature divisors Article 325q(5) and (6). The workbook's guide sheet now gives the commodity
  tenors as 0.25 to 30 years. The reference, the independent defaults, the expected values, the
  acceptance data and the template are updated; DRC and RRAO still follow MAR.
- The default risk charge and the residual risk add-on follow CRR Articles 325u and 325w-325y (#472,
  fifth area), all as parameters. `DRC_RW` on `P_DRC` holds the credit quality steps `CQS1` to
  `CQS6` of Article 325y(1) with `UNRATED` and `DEFAULTED`, in place of the rating bands `AAA` to
  `CCC`, and `ZERO_RW`, the 0% of Article 325y(2); a row of `In_DRC` that names a rating band is
  rejected. The new key `EQUITY_ANY_MATURITY` of `DRC_PARAMS`, FALSE by default, lets a cash equity
  take any maturity (Delegated Regulation (EU) 2026/1221, Article 495q(a)); a run without the key
  stops. `RRAO_RW` on `P_RRAO` has a new column, `Multiplier`: 1 for `EXOTIC` and `OTHER`, 0 for
  the new categories `REALIZED_VOL`, `BERMUDAN` and `CMS_SPREAD` (Article 495p, until December 31,
  2029) and `EXOTIC_HEDGE` and `OTHER_HEDGE` (CRR Article 325u(4a), with permission, until December
  31, 2032). `Out_Summary` has a new row, `RRAO_BEFORE_MULTIPLIER`, before `RRAO`, and `Results`
  the row "Residual risk add-on before multipliers"; the rows below them move down by one. The
  sample enters credit quality steps: the regional bond J008 moves from 2% to 0.5%, the DRC falls
  from 636,589.40 to 613,939.40 and the total from 3,652,060.13 to 3,629,410.13. The DRC and RRAO
  sheets, notes, messages and code comments cite the CRR. The reference, the independent defaults,
  the expected values, the acceptance data and the template are updated; the regression test still
  has 52 items. The adapter of the first benchmark sends each credit quality step as the rating
  band with the same weight, and `ZERO_RW` with its zero-weight flag; no benchmark run covers this
  yet. The adapter of the second benchmark still passes the credit quality through as it is.
- The aggregation follows CRR Articles 325c(2) and 325h with the two multipliers of Delegated
  Regulation (EU) 2026/1221 (#472, sixth area), both as parameters. The new table `AGGREGATION` on
  `P_General` holds `SBM_MULTIPLIER`, 0.9: the multiplier of the result of the sensitivities-based
  method until December 31, 2029 (Article 495s(1)). The new setting `MARKET_RISK_MULTIPLIER` on
  `Control`, 1 by default, holds the optional bank-specific multiplier of Article 495v, which the
  institution calibrates outside the workbook; the cell takes a number greater than zero. A run
  stops when either is missing, not a number, zero or negative, so a workbook built before this
  change needs both. `Out_Summary` has two new rows: `SBM_AFTER_MULTIPLIER` after `SBM`, which
  stays the largest scenario total, and `TOTAL_BEFORE_MULTIPLIER` before `TOTAL`; `TOTAL` is now
  (`SBM` x `SBM_MULTIPLIER` + `DRC_NONSEC` + `RRAO`) x `MARKET_RISK_MULTIPLIER`. `Results` has the
  rows "SBM capital after the multiplier" and "Total before the multiplier", and the rows below
  them move down. On the sample the SBM enters the total as 2,644,173.66 instead of 2,937,970.73,
  and the total falls from 3,629,410.13 to 3,335,613.06. The regression test has 55 items, from
  52: `SBM_AFTER_MULTIPLIER`, `RRAO_BEFORE_MULTIPLIER` and `TOTAL_BEFORE_MULTIPLIER` are new, and
  `regression_items` of the Excel evidence policy follows. The correlation scenarios and the
  summary items cite CRR Article 325h. The reference, the independent defaults, the expected
  values, the acceptance data and the template are updated. The benchmark adapters still report
  the other implementations' totals without the multipliers.
- The code, the workbook and the documents cite the CRR articles in place of the MAR paragraphs
  (#472), with no change of behavior or of any result. In the VBA modules and the reference, the
  comments on the aggregation, the risk factors, the curvature and the other-sector buckets cite
  Articles 325f to 325h, 325l to 325q, 325ai to 325ar and 325ax to 325ay. In the workbook, the
  `ReadMe` and `Home` texts, the subtitles of the input and output sheets, the header notes and the
  references of `VERTICES` cite the articles, so the template is rebuilt. The README, the
  methodology, the validation document, the scope, the workbook guide, the issue forms and
  `AGENTS.md` name the EU CRR3 as the framework; the README badge and the validation badge follow. A
  MAR paragraph stays where a reading comes from a Basel FAQ (the inflation and cross-currency basis
  vega of MAR21.8 FAQ4, the curvature shocks of MAR21.99, the vega correlations of MAR21.94 and
  MAR21.100, the tie of the curvature scenarios of MAR21.5(3)), for the first-order crosses of
  MAR21.88, in the BIS check of the methodology, which is the record of the Basel prototype, and in
  the benchmark records. The column "Engine today" of the [CRR3
  differences](docs/crr3-differences.md) is now "Engine before #472". The sensitivity shifts in the
  input notes are described as before: the consolidated text shows the formulas of Articles 325r and
  325s as images, and I did not compare them one by one.
- The run stops on the shapes of a table of settings or parameters that it did not check, each with
  a message that names the table and its sheet (#491). Before, such a shape finished with a value
  the table does not state, or stopped with an error text of the host that names neither the table
  nor the sheet. A workbook with one of these shapes ran before and stops now; the parameters the
  workbook ships with have none, and their results are the same. The guards are in the loaders of
  `CORE_Params` and in `CORE_Util.KVBool`:
  - A switch whose value is neither blank nor `TRUE`, `YES`, `Y`, `1`, `-1`, `FALSE`, `NO`, `N` or
    `0` stops the run with `Invalid flag parameter`; it read as `FALSE`, also for the two divisions
    the CRR requires. The switches are the four of `[SETTINGS]`, `FIRST_ORDER_CROSSES` of
    `FX_PARAMS` and `EQUITY_ANY_MATURITY` of `DRC_PARAMS`. A blank switch is still `FALSE`.
  - A blank `REPORTING_CCY` stops the run; the run went on without a reporting currency.
  - A key on two rows stops the run: the risk class and bucket of `VEGA_RW` and the tenor of
    `GIRR_RW` (the first row was used), the bucket of `EQ_BUCKETS` (the last row was used) and of
    `EQ_GAMMA`, and the key of `DRC_RW`, `DRC_SENIORITY`, `DRC_BUCKETS`, `RRAO_RW`,
    `CSR_GAMMA_SECTOR` and `CSR_GAMMA_RATING` (the host's error).
  - A table without rows stops the run with its own message: `GIRR_RW`, `CSR_BUCKETS`,
    `CSR_GAMMA_SECTOR`, `CSR_GAMMA_RATING`, `EQ_BUCKETS` and `DRC_BUCKETS`.
  - `GIRR_RW` needs a row for every vertex of `GIRR_TENORS` and no risk weight below zero; a vertex
    without a row stopped the run only when a delta row used it.
  - A correlation matrix needs a column for each of its rows (`CSR_GAMMA_SECTOR`,
    `CSR_GAMMA_RATING`) or for each bucket number (`EQ_GAMMA`). A bucket of `EQ_BUCKETS` is a whole
    number from 1 to 999999999 and has a row in `EQ_GAMMA`, and a row of `EQ_GAMMA` is a bucket of
    `EQ_BUCKETS`; a bucket without a row had a correlation of zero with every other bucket.
  - `MIN_MATURITY` above `MAX_MATURITY` in `DRC_PARAMS` stops the run.

  The [contracts](docs/contracts.md#settings-and-parameters) have each rule with its message and an
  example, and no shape is left without a rule: `tools/contracts.py` no longer reads a list of
  shapes that are not guarded and fails on a table that has one. `tests/test_contracts.py` runs the
  101 example edits in LibreOffice: each stops the run and **Validate inputs** with the message of
  its rule and leaves the outputs empty, and the default workbook gives the same results afterwards.
  The reference is unchanged: it refuses no table, as for the earlier stops, and reads every table
  the run accepts as the run does. An error value in a parameter cell still has no example, because
  LibreOffice does not pass it to the VBA as Excel does.
- The two sovereigns of the sample, J001 (Italy) and J002 (Germany) in `In_DRC`, enter with the
  credit quality `ZERO_RW` (#497); they were steps 3 and 1. They are central governments of Member
  States in their domestic currency, 0% under the standardized approach for credit risk (CRR
  Article 114(4)), so they take the 0% of Article 325y(2). Only the sample changes, not the
  calculation or the parameters: its sovereign bucket, 425,396.86 before, is 0, the DRC falls from
  613,939.40 to 188,542.54 and the total from 3,335,613.06 to 2,910,216.20; on the invalid-row
  variant the total falls from 3,519,025.02 to 3,093,628.16. The expected values, the acceptance
  data and the template are regenerated from the reference.
- The run keeps its log in memory and writes the `Log` sheet once, at the end (#475, step 2 of the
  [plan](docs/sheet-access.md)). `CORE_Util.LogMessage` adds a line to the lines of the run and no
  longer reaches a worksheet; the new module `CORE_Output` is the output layer, and its `WriteLog`
  clears the `Log`, writes the header and the lines as one block, formats them and colors the level
  of each error and warning. `M_Main` calls it when a run or **Validate inputs** ends, also when one
  fails. The ID of a row that a line names without a reference is read from the input sheet when the
  `Log` is written. The `Log` shows the same cells, formats and order as before; until it is written
  the sheet stays as the start left it, cleared by a run and unchanged by **Validate inputs**. Five
  procedures leave the list of the map, which has 51: `ResetLog`, `LogMessage` and `RowReference` of
  `CORE_Util`, and `ValidateCommon` and `IsNameSubType` of `CORE_SBM`, which reached a worksheet
  only through the log. A workbook needs the new module: build it from the source, or import
  `src/modules/CORE_Output.bas` with the other modules.
- The residual risk add-on is calculated on an array, and `CORE_RRAO` no longer reaches a worksheet
  (#475, step 3 of the [plan](docs/sheet-access.md)). The new module `CORE_Input` is the input
  layer: `ReadInputRows` reads the rows of an input sheet at once, up to the first row whose first
  two cells are blank, as before. `M_Main` reads `In_RRAO` with it and passes the rows to `RunRRAO`,
  which now takes them as arguments; a finding names the sheet row and the ID of its row, which
  `CORE_Util.RowId` gives as the text the `Log` showed before. The results and the `Log` are the
  same. `RunRRAO` leaves the list of the map, which has 50 procedures. A workbook needs the new
  module `CORE_Input` too.
- The default risk charge is calculated on an array, and `CORE_DRC` no longer reaches a worksheet
  (#475, step 4 of the [plan](docs/sheet-access.md)). `M_Main` reads `In_DRC` with
  `CORE_Input.ReadInputRows` and passes the rows to `RunDRC`, which now takes them as arguments and
  keeps the obligor rows and the bucket rows of the run in memory (`DrcObligorRows`,
  `DrcBucketRows`). The new `CORE_Output.WriteDrcOutput` writes `Out_DRC` from them, each table in
  one write and not cell by cell; `WriteBucketHeader` and `FormatBucketRows` moved to `CORE_Output`
  with it. A finding of a row names the sheet row and the ID of its row. The results, `Out_DRC` and
  the `Log` are the same. The four procedures leave the list of the map, which has 46 procedures.
- The sensitivities-based method validates arrays, and `CORE_SBM` no longer reads an input sheet
  (#475, step 5 of the [plan](docs/sheet-access.md)). `M_Main` reads `In_Delta`, `In_Vega` and
  `In_Curvature` with `CORE_Input.ReadInputRows` and passes the rows to `RunSBM` and `ValidateSBM`,
  which now take them as arguments. `ReadInputRows` takes the column of a flag: there a number that
  its cell shows as TRUE or FALSE, as a workbook saved by LibreOffice stores a Boolean, becomes that
  flag, and a plain 1 or 0 stays a number that the row check rejects (#144). `IsBlankOrBoolCell`
  and `CellBool` of `CORE_Util`, which read the cell, are gone; `CORE_SBM` tells the flag from its
  value. A finding of a row names the sheet row and the ID of its row. The results, the output
  sheets and the `Log` are the same. Six procedures leave the list of the map, which has 40
  procedures.
- The sensitivities-based method keeps its bucket rows in memory, and `CORE_SBM` no longer reaches
  a worksheet (#475, step 6 of the [plan](docs/sheet-access.md)). `RunSBM` writes no sheet:
  `CORE_SBM.SbmBucketRows` and `CORE_SBM.SbmRiskClassRows` return the rows of the last run, and
  `CORE_Output.WriteSbmBucketOutput` and `CORE_Output.WriteSbmRiskClassOutput`, which `M_Main`
  calls after `RunSBM`, write `Out_Buckets` and `Out_RiskClass` in one pass each, where `CORE_SBM`
  wrote `Out_Buckets` cell by cell. The results, the output sheets and the `Log` are the same.
  The seven procedures of `CORE_SBM` leave the list of the map, which has 33 procedures.
- The total has a calculation module, `CORE_Total`, and `M_Main` no longer calculates or writes a
  result (#475, step 7 of the [plan](docs/sheet-access.md)). `CORE_Total.RunTotal` finds the
  binding scenario, applies the multiplier of the sensitivities-based method, adds the three
  components and applies the multiplier of the total, where `M_Main.WriteSummary` did;
  `TotalScenario`, `TotalSbm`, `TotalSbmAfterMultiplier`, `TotalBeforeMultiplier` and
  `TotalRequirement` return the figures. `CORE_Output.WriteSummaryOutput` and
  `CORE_Output.WriteResultsOutput` write `Out_Summary` and `Results`, with the helpers that
  `M_Main` held for them. The check of the map covers `CORE_Total`, which does not reach a
  worksheet. The results, the output sheets and the `Log` are the same; the list of the map still
  has 33 procedures.
- The input layer reads the tables of settings and parameters, and `CORE_Params` no longer reaches
  a worksheet (#475, step 8 of the [plan](docs/sheet-access.md)). `CORE_Input.ReadParameterTables`
  reads the 29 tagged tables of `Control` and the `P_*` sheets that
  `CORE_Params.ParameterTableNames` lists, before a run or a validation loads them;
  `LoadAllParameters` and the nine loaders take the tables as an argument and read them with
  `CORE_Util.ParameterTable` and `CORE_Util.ParameterKeyValues`, where they called
  `CORE_Util.ReadTable` and `CORE_Util.ReadKeyValues`. A problem met while a table is read (a
  missing sheet or tag, a blank key, a blank row inside a table) stays with the table and stops
  the run when a loader asks for it, so the problem reported is the first in load order, with the
  same message as before. `FindTagRow` moved to `CORE_Input`. The results, the output sheets and
  the `Log` are the same. Thirteen procedures leave the list of the map, which has 20 procedures,
  all of them sheet helpers of `CORE_Util`.
- No calculation module reaches a worksheet (#475, step 9 of the [plan](docs/sheet-access.md)).
  The sheet helpers of `CORE_Util` moved, unchanged, to a new module, `CORE_Sheet`: `SheetExists`,
  `GetSheet`, `TableCell`, `ClearTableArea`, the formatting of the tables (`WriteTableHeader`,
  `WriteHeaderNotes`, `FormatDataRows`, `FormatBorders`, `ExtendPrintArea`),
  `WriteOutputPlaceholder` and the write windows of the protection (`BeginWrite`, `EndWrite`,
  `CloseWriteWindows`, `LiftSheetProtection`, `RestoreSheetProtection`, `AllowShapeChanges`), with
  the state of the windows. `CORE_Util` keeps the parameter tables in memory, the conversions, the
  lists, `HeaderCaption` and the log. The list of the map is empty, so `tools/sheet_access.py`
  fails when any procedure of `CORE_Config`, `CORE_Util`, `CORE_Params`, `CORE_SBM`, `CORE_DRC`,
  `CORE_RRAO` or `CORE_Total` reaches a worksheet. The source of an error these procedures raise
  names `CORE_Sheet`; no message and no `Log` line shows the source. The results, the output
  sheets and the `Log` are the same.

### Fixed

- **Commit import** on the ribbon stays enabled when a staging sheet holds a CSV file with a header only
  (#579). Such a file leaves its sheet `LOADED` without rows; `CORE_Staging.StagingCanCommit` now skips a
  sheet without rows, as the commit itself does, so a valid file of another kind can be committed.
  `TEST_Staging` stages a header-only RRAO file after the validation and checks the command. The
  automated review of the integration PR #578 found it.
- The Excel check follows an instance that is still running ten seconds after `Quit` until it
  ends, and logs when it ended, from its exit event (`EXCEL_QUIT_LATE`, #571). In the full
  profile the instance of `SHEET_PICTURES` ends 166 to 168 seconds after `Quit` and the first one
  of `SYNC_DEVELOPMENT` 60 seconds after, each a few seconds after a later instance of the check
  starts or closes; the cause is not known, and neither is left at the end of the run. A wait of
  thirty seconds before `EXCEL_NOT_QUIT` (#569) did not remove the two lines, so the wait is ten
  seconds again. An error of this diagnostic is logged and never stops the check, and a `RUN`
  failure now names the line of the script.
- The workflow that removes milestones from pull requests runs again on every pull request event
  (#470). Since December 4, 2026 GitHub blocks `pull_request_target` in public repositories by
  default, so each event ended in a startup failure and only the daily run removed a milestone, up
  to a day later. A repository Actions policy now allows `pull_request_target`, `push`, `schedule`
  and `workflow_dispatch` for `.github/workflows/pr-milestones.yml` only;
  `docs/REPOSITORY_SETTINGS.md` records it and `docs/CI.md` explains the cause.
- The Excel check no longer leaves an Excel instance open after `ACCEPTANCE`, `PICTURES`,
  `SHEET_PICTURES` and `RIBBON_CALLBACKS` (#514). Each of these stages kept a sheet or a cell in a
  variable of `tools/Check-FRTB-Excel.ps1` (`$ws`; `$girr` and `$cell`; `$sheet`; `$resultsSheet`,
  `$logSheet` and `$inputSheet`), and Excel does not end while a COM object of it is held, so `Quit`
  left the instance running: one in the smoke profile, which runs only the acceptance stage in the
  script, and four in the full profile on `b5186f0`, until the end of the run closed them (#509).
  The full check of `10734ba` counted five; the fifth is not explained. `Close-Excel`
  now releases every COM object a variable of the script holds, wholly, collects twice, and logs
  `EXCEL_NOT_QUIT` with the stage when the instance is still running ten seconds after `Quit`.
- The website page and the documents no longer understate the Excel evidence (#515). `index.html`
  said that one desktop Excel run is recorded, `docs/EXCEL_EVIDENCE.md` that five sessions are,
  without the record of `15bcf82` in its list, and `RELEASING.md`, `docs/SCOPE.md`, `docs/CI.md`
  and `docs/validation.md` gave counts from earlier records. They now name the runs without a
  count, and `docs/validation.md` says that the Excel check workflow runs Excel on my host through
  a self-hosted runner.
- A failed write of a staging sheet puts back a formula of the `CSV line` column too (#561). The
  rollback wrote the formulas back from the second column on, so a formula a user had put in the
  line column, unlocked since #541, was lost. `TEST_Staging` checks it and makes 195 checks.
- The figures of the social preview in `docs/assets/README.md` are those of the image again (#558):
  total 3,308,489, with the DRC of the securitizations, in place of the 2,910,216 before them.
- A whole staged record can be sorted on a staging sheet (#541). Excel refuses a sort on a protected
  sheet when the range has a locked cell, and the `CSV line` column was locked; it is now unlocked
  and filled as the other columns of the table from the first staged row down. The line is in the
  fingerprint, so a sort or a changed line number counts as an edit.
- The input sheets accept a portfolio longer than the 200 pre-formatted rows (#517). Only the cells
  in the input fill were unlocked, so on a protected sheet Excel refused a row typed or pasted below
  row 205. The table columns are now unlocked down to the last row of the sheet, and the frame and
  the header stay locked; the build, **Load sample data**, **Clear inputs** and the first command in
  a workbook with every cell locked apply it, and the Excel check `PROTECTION` reads it.
- The Excel check leaves no Excel open (#509). An instance that did not quit could stay on the
  host, and the next job on the self-hosted runner then waited ten minutes for it and failed. At
  the end of the run, also after a failure, `tools/Check-FRTB-Excel.ps1` gives the Excel instances
  that automation started during the run ten seconds to go, forces the ones still there to close
  and writes their number to the log (`EXCEL_LEFT_OPEN`); an Excel opened by hand stays open. On
  the runner, `tools/ExcelRunnerLock.ps1 -Acquire` notes in the lock that the host was free of
  Excel, and `-Release` then forces every Excel process to close before the lock goes: each one
  was started while the job ran. A job that never got the host free of Excel closes none.
- The descriptions of `GIRR_SPECIFIED_CCY_DISCRETION` and `MARKET_RISK_MULTIPLIER` on `Control` fit
  their column again (#495). They had grown to 181 and 184 characters with the CRR3 profile, and
  the Excel check `ACCEPTANCE_CONTROL_DESCRIPTIONS` failed: the Description column is 125.25 wide
  and the texts needed 129.50. Both are shorter now, 168 and 162 characters, and say the same; the
  column keeps its width and the template is rebuilt. The check runs in Excel only: the Excel
  smoke check of the release branch shows whether the texts fit.
- The other-sector buckets (CSR non-securitization bucket 16, equity bucket 11) stay inside the
  square root of the aggregation across buckets, with a gamma of 0% to every other bucket
  (MAR21.4(5), MAR21.57 Table 5, MAR21.80(2)), instead of being added outside it (#458). Only bucket
  25 of non-CTP securitizations, out of scope, is added outside (MAR21.71). The fix is in `CORE_SBM`
  and in the reference, for delta, vega and curvature; within the bucket, `K_b` is still the simple
  sum of MAR21.56 and MAR21.79. The old rule overstated the CSR and equity charges whenever the
  other-sector bucket and another bucket held risk factors: on the sample, the total falls from
  3,877,792.81 to 3,794,088.06, and CSR HIGH no longer needs the alternative `S_b`. The alternative
  `S_b` now applies to every bucket, as MAR21.4(5)(b) says. The expected values of `M_Setup` and
  `TEST_AcceptanceData` and the template are regenerated; three hand-calculated tests cover delta with
  bucket 16 (one of them where it removes the alternative `S_b`) and curvature with bucket 11. Found
  by the benchmark of #445; run again after the fix, the sample matches the independent
  implementation at every level ([record](docs/evidence/2026-12-11-benchmark-python-mit.md)).

v0.4.0 is a prototype. Its LibreOffice reconciliation with the independent reference, its
benchmarks and its desktop Excel checks on one host are recorded; no workbook is published, and
regulatory certification is not claimed.

## [0.3.0] - 2026-12-11

The first tagged version. It holds every change since the repository setup: the v0.1.0 setup
baseline, the v0.2.0 ASA prototype and the v0.3.0 workbook and tooling work, none of which was
tagged before ([closeout record](docs/evidence/2026-12-11-v0.3.0-closeout.md), #448).

### Added

- The closeout record of v0.3.0 — Regulatory baseline and certification scope
  ([`docs/evidence/2026-12-11-v0.3.0-closeout.md`](docs/evidence/2026-12-11-v0.3.0-closeout.md),
  #448): it reconciles the milestone's issues, lists the Excel and hosted evidence, and states that
  the exit condition of the roadmap is not reached. The benchmarks #445 and #446 move to v0.4.0 —
  Calculation engine completion, whose integration branch is `release/v0.4.0`.
- `tools/export_benchmark_case.py` writes a portfolio and my results as a neutral benchmark case
  (#444): the input rows the run accepts, every parameter and the reference results per risk class,
  component and scenario, per bucket, for DRC and in the summary, as CSV files with a manifest that
  lists the rows left out. [`docs/benchmark.md`](docs/benchmark.md) describes the case and the
  method that compares it with independent implementations (#445, #446): scope, adapters, levels,
  tolerance and the classes of a difference. `tests/test_benchmark_case.py` checks that the case
  equals the reference run and that its inputs alone give the same results.
- The sheet buttons and the triangles of the navigation bar look pressed when clicked (#436): the
  first statement of every button macro, `M_Main.PressFeedback`, moves the clicked shape 1.5 pt
  down and right with a darker fill (lighter on a dark fill) for about 0.12 s and puts it back
  before the operation starts; it does nothing in silent mode or when the macro is not run from a
  shape. A second click while a button is shown pressed does nothing (`ButtonBlocked`, the second
  statement of every button macro), and the first click after the workbook is opened again
  protects the sheet for the interface only again (`CORE_Util.AllowShapeChanges`), since that
  option is not saved in the file. Three acceptance checks, in every profile, cover them in Excel: `BUTTONS` reads the macro
  and the place of every button and triangle, `BUTTON_CLICKS` runs each one's macro by name as its
  click does and checks what it changed, the application state and the active sheet, and
  `PRESS_FEEDBACK` presses and releases each shape. `tests/test_press_feedback.py` holds the rules
  in the source.
- `TEST_Performance.Test_MeasureRunSizes` times the run on synthetic portfolios of about 68, 1,000,
  5,000 and 20,000 input rows, made of 1, 15, 74 and 294 copies of the sample (#438). It prints one
  `RUN_TIMING` line per size with the seconds, the status, the total capital and its ratio to the
  sample's times the copies, which must be 1, then puts the sample back. It runs in desktop Excel by
  hand, from the Immediate window, and never saves the workbook.
- The record of the unattended Excel check of December 6, 2026 on `bc73dd9`
  ([`docs/evidence/2026-12-06-excel-check-bc73dd9.md`](docs/evidence/2026-12-06-excel-check-bc73dd9.md),
  #428): 35 of 35 PASS with the full profile, the first on my interactive host with the notes and
  bars of #425, the synchronization that stops when another Excel has the workbook open (#428) and
  the build that makes a new workbook from the template (#427). It took 12 minutes 16 seconds
  instead of 13 minutes 52 on `425b49a`. Of its 23 sheet pictures, 21 equal those of `425b49a` byte
  for byte; the new picture of `In_DRC`, with the wider **Credit quality** column of #417, is added
  as `docs/assets/screenshots/check-bc73dd9-in-drc.png`. The README, the scope, the validation
  record, the repository structure, the Excel evidence guide and the documentation index name the
  run.
- The record of the unattended Excel check of December 4, 2026 on `425b49a`
  ([`docs/evidence/2026-12-04-excel-check-425b49a.md`](docs/evidence/2026-12-04-excel-check-425b49a.md),
  #346): 35 of 35 PASS with the full profile, the first with the 30 pt header rows, the notes on
  the input headers, the code, field and origin of each finding, the ribbon tab in every build and
  the wider input columns (#411 to #415), and with `HEADER_NOTES` and `RIBBON_COMMANDS`. It compares
  the time of each stage with the runs of `6b10581` and `4bfe3ed`: the check now takes about three
  minutes more, for a cause not yet established. Its 23 pictures are added as
  `docs/assets/screenshots/check-425b49a-<sheet>.png`; the README gallery uses four of them. The
  README, the scope, the validation record, the repository structure, the Excel evidence guide and
  the documentation index name the run.

- The **FRTB-ASA** ribbon tab is in every workbook, with the commands the reference template has on
  its tab that this workbook can offer (#346). `tools/ribbon_template.py` writes the custom UI part
  and its icons into the committed template, and `Build-Workbook.ps1` adds them after every save,
  so `-Ribbon` changes nothing any more. New commands: **Validate inputs** (`ValidateInputs`) reads
  the parameters and every input row as a run does, through `CORE_SBM.ValidateSBM` and
  `CORE_DRC.RunDRC` with `validateOnly`, and rewrites `Log` without calculating; **Load sample
  data** and **Reset parameters** ask for a confirmation first; **Export results** writes
  `Results`, the `Out_*` sheets and `Log`, as values with their formats, into a new macro-free
  workbook next to this one; and a **Go to** menu lists every sheet in the order and the sections
  of the navigation bar. Five icons of their own, in the style of the first four. The full Excel
  check gains `RIBBON_COMMANDS`, which runs the validation, the export and Go to in Excel.

- Three columns on `Log`, as the findings of the reference template (#346): `Code`, a stable name
  of the rule a row broke, such as `SBM-GIRR-TENOR` or `DRC-SENIORITY-UNKNOWN`; `Field`, the caption
  of the input column the finding is about; and `Origin`, the part of the run that found it (`SBM`,
  `DRC`, `RRAO`, `PARAM` or `RUN`), the part of the code before its first hyphen. Each of the 46
  calls of `LogMessage` names its code and field through two new optional arguments (where one check
  reads two columns, the field is the one that failed, and it is written as the caption the sheet
  shows); the messages,
  the `Source` text and the first five columns are unchanged. Tests check that every finding of the
  invalid-row variant has the three, in LibreOffice.

- A note on each column header of the five input sheets, as the reference template has (#346): what
  the column holds and which values the run accepts, with the MAR paragraph it follows. The 40
  notes are in `M_Setup.InputNotes`; `BuildInputSheet` writes them through `CORE_Util.WriteHeaderNotes`,
  which opens a protected sheet for them, so **Load sample data** writes them again. LibreOffice
  saves notes with an empty VML drawing, so `tools/template_presentation.py` writes one box per note
  into the template. A new Excel acceptance check, `HEADER_NOTES`, reads every note after **Load
  sample data**; it is in the smoke profile, and the full check has seventeen acceptance checks.
  Tests pin the notes, their boxes and that the tenor notes list the vertices of `P_General`. The template build in Excel keeps the boxes of the notes: `RemoveSheetShapes` skips shapes of type
  `msoComment`.

- The record of the unattended Excel check of November 28, 2026 on `6b10581`
  ([`docs/evidence/2026-11-28-excel-check-6b10581.md`](docs/evidence/2026-11-28-excel-check-6b10581.md),
  #346, #353): 33 of 33 PASS with the full profile, the first with the ribbon stage, the realigned
  sheet frame (#398 to #402) and the sheets protected for the interface only (#403). It tells how
  the failures of the full runs on `db9e3c9` and `e1d656a` were fixed (#404, #405) and where the ten
  minutes of the check go. Its 23 pictures are added as
  `docs/assets/screenshots/check-6b10581-<sheet>.png`; the README gallery uses four of them. The
  README, the scope, the validation record, the repository structure, the Excel evidence guide and
  the documentation index name the run.

- A smoke profile of the Excel check, for every change as it is made. `Check-FRTB-Excel.ps1 -Smoke`
  is the quick profile without the three acceptance checks that take most of the time:
  `NUMERIC_TEXT`, `DATA_VALIDATION` and `KEY_HIGHLIGHTS` took 10, 38 and 21 of the 100 seconds of the
  sixteen in the full check of `6b10581` (the last two rewrite every parameter sheet, and Reset
  parameters takes about 20 s). The summary lists the checks left out as one `ACCEPTANCE_LEFT_OUT`
  line. `-Checks NAME,NAME` runs only the checks named, for a change to one area, and a name that is
  not a check is a FAIL; `TEST_Acceptance.Test_RunAcceptanceSubset_Silent` is the macro behind both.
  `tools\Check-FRTB-Excel-Smoke.cmd` runs it with nobody at the keyboard: no prompt, no wait for a
  key, and the exit code of the check. The self-hosted runner now runs the smoke profile on a push to
  `main` or a release branch, and the manual run offers smoke, quick and full; `Verify-FRTB-Branch.cmd`
  takes `smoke` as its second argument. The profile has not run in Excel yet, so its duration is an
  estimate (a development build with the regression test of about 20 s, plus about 30 s of checks).

- The seconds each acceptance check takes, in column F of the `Acceptance` sheet and in `check.log`
  as `ACCEPTANCE_SECONDS`, so that the quick profile is cut by what the checks cost and not by a
  guess: the acceptance stage takes 1 min 29 s of the 10 min 20 s of a full check, and nothing
  said which of its sixteen checks does. The summary lines are unchanged.

- Icons of their own for the four commands of the ribbon tab (#353): a play triangle, an eraser, a
  checklist and a window with its column of links, each on a navy tile with a white glyph, in
  `src/ribbon/icons` as `.svg` sources and 64 px `.png` files. `Add-RibbonTab.ps1` writes them to
  `customUI/images` with the relationships of the part and the `png` content type, and the
  ribbon stage of the Excel check counts them after Excel saves the workbook. A test checks the
  files, the part and the contract.

- A ribbon stage in the full profile of the unattended Excel check (#353). It builds with
  `-Ribbon -RunTests`, compares the control ids of the part in the file with
  `src\ribbon\customUI14.xml`, opens the workbook in Excel and runs the callbacks of the tab that
  hold work (the navigation toggle, **Clear outputs**), saves it and finds the part still in the
  file, exports the VBA and compares it, and synchronizes the modules into a copy. The summary
  gains `BUILD_RIBBON`, `RIBBON_CALLBACKS`, `RIBBON_KEPT_BY_EXCEL`, `RIBBON_ROUND_TRIP` and
  `RIBBON_SYNC`, and `RIBBON_TAB_SHOWN` as `NOT_RUN`: the tab on the screen and a click on each
  command need a person. The stage has not run in Excel yet.

- Launchers for the workbook and the checks. `tools\Sync-FRTB-VBA.cmd`, started without a
  workbook, builds a fresh development workbook from the template as
  `test-results\K-FRTB-ASA-Development.xlsm`; with a workbook it takes `P` or `D` as a second
  argument, or asks, and passes the mode to the script. `tools\Verify-FRTB-Branch.cmd` takes a
  branch and `quick`, or asks for them, and runs `Check-FRTB-Excel.ps1`. Tests pin both launchers
  (#386).

- A workflow that runs the unattended Excel check on a self-hosted runner
  (`.github/workflows/excel-check.yml`). A push to `main` or to a `release/**`
  branch runs the quick profile, and a manual run can ask for the full one; the
  job shows `summary.txt` and uploads nothing, because the bundle records the
  computer name and local paths, and the checkout keeps it between runs. The
  runner runs the code of the commit on my computer, so the workflow has no
  `pull_request` trigger, runs only for my pushes, uses no secret and reads the
  repository only.
  `.github/actionlint.yaml` declares the label `excel`, and
  `docs/EXCEL_EVIDENCE.md` says how to register the runner and what it exposes.
  The step runs in `cmd` and starts `tools/Run-Excel-Check-CI.ps1` with
  `-ExecutionPolicy Bypass`, because the host's execution policy refuses the
  temporary script that the runner writes for a PowerShell step.

- A quick profile of the unattended Excel check (#274).
  `tools\Check-FRTB-Excel-Quick.cmd`, or `tools\Check-FRTB-Excel.ps1 -Quick`, runs
  one development build with the regression test and the acceptance checks,
  and leaves out the production build, the round trips, the pictures, the
  builds from source and as a template, the ribbon tab, the Trust Center check and the
  synchronization, which the summary lists as `NOT_RUN_IN_QUICK`. It asks
  nothing, writes no recorded run and is not evidence; the full check stays the
  one to record. Tests check the script's text, and the PowerShell parse test
  runs in CI.

- An optional FRTB-ASA ribbon tab (#353). `tools\Build-Workbook.ps1 -Ribbon`
  adds `src/ribbon/customUI14.xml` to the saved workbook with
  `tools\Add-RibbonTab.ps1`, because Excel's object model saves no custom UI
  part. The tab has **Run FRTB-SA**, **Clear outputs**, **Run regression test**
  and a toggle for the navigation bar, each with a screen tip; the three
  commands are disabled while a run is busy. The callbacks in `M_Main` each call
  one procedure, `M_Setup.SetNavigationVisible` shows and hides the bar, and
  `docs/ribbon.md` is the contract, which `tests/test_ribbon.py` checks against
  the part and the code. The sheet buttons stay and a build without `-Ribbon` has
  no tab. Desktop Excel has not opened a workbook with the tab: the issue stays
  open until it does.

- A catalogue of the 52 regression items on `Test_Expected` (#352). Each row
  has four more columns after `Status`: `Area`, `Description`, `Source` and
  `Source status`. The source names the MAR paragraphs of
  `docs/methodology.md` and the independent reference, and the status says that
  the parameters were checked against the BIS text and that the reading is not
  independently reviewed (#29). `tools/test_catalogue.py` describes an item,
  `tools/update_expected.py` writes the rows with the expected values, and an
  item it cannot describe raises, so none lacks a row; `tests/test_test_catalogue.py`
  checks the template. The subtitle says that agreement with the reference does
  not prove the reading of the regulation. The regression result line, the 52
  values and the PASS or FAIL marker per item are unchanged. The sheet pictures
  and the README gallery are refreshed with the next Excel run.

- A repeated key is highlighted, and `Log` names the row and the reference of
  every finding (#350). A key that repeats in the first column of a Key |
  Value table, which the run ignores with a warning, shows in red: the rule is
  conditional formatting on the ten tables that `CORE_Params` reads that way,
  written into the template by `tools/key_highlights.py` and applied by
  `M_Setup` when Excel builds or resets a sheet, with the formula in the
  language of the Excel that runs it (the unattended check showed the rule
  missing after **Reset parameters** on an Italian Excel). `Log` gains `Row` and
  `Reference` columns after `Message`: the sheet row and the ID of a rejected
  input row, the obligor of an obligor finding and the key of a repeated key.
  `LogMessage` takes them as optional arguments and derives them from a source
  such as "In_Delta row 7", so no message changes. The Excel check gains
  `KEY_HIGHLIGHTS`. The levels were already shown in color, and I decided
  against a line on `Results` that says whether it matches the inputs. The
  sheet pictures and the README gallery are refreshed with the next Excel run.

- Protection of the sheets and the workbook structure, without a password
  (#349). The cells in the input fill are unlocked and everything else is
  locked: headers, tags, outputs, `Log`, `Test_Expected`, `Home` and `README`.
  The five input sheets also allow inserted rows, sorting and the autofilter,
  and the structure is locked, so a sheet cannot be added, renamed or moved.
  The commands lift the protection while they write and restore it, also
  after an error, through `BeginWrite` and `EndWrite` in `CORE_Util`; a
  password of the user's own stops a command with a message that names the
  sheets. A workbook made before the protection, or updated by the sync, has
  every cell locked: its first command unlocks the cells in the input fill
  before it protects the sheets. `ManagedSheets` moves from `M_Setup` to `CORE_Config` so that the
  core modules can use it. `tests/test_template.py` asserts the locked and
  unlocked cells and the actions, and the Excel check gains `PROTECTION`. The
  workbook guide says that there is no password and how to remove the
  protection. The sheet pictures and the README gallery are refreshed with
  the next Excel run.

- A start sheet and a navigation bar on every sheet (#347). `Home` is the
  first sheet and the one the workbook opens on: it says what the workbook
  does, gives the steps of a run and lists every sheet once, with its role and
  a link. `README` moves to the end and refers to `Home` for the sheet map.
  Column A of every sheet is 22 wide, the brand and title bars start in it,
  and `M_Setup.AddNavigationBars` adds a bar of links in it after
  `FinishWorkbook`: the current sheet is the marker and the other 22 are
  links, under five section headings. The bar is made of shapes, so only
  `tools/Build-Workbook.ps1` in Excel adds it and the template stays
  shape-free. The Excel check gains `NAVIGATION`. The sheet pictures and the
  README gallery are refreshed with the next Excel run.

- The record of the unattended Excel check of November 26, 2026 on `6777292`
  ([`docs/evidence/2026-11-26-excel-check-6777292.md`](docs/evidence/2026-11-26-excel-check-6777292.md),
  #350, #352, #374, #386): 28 of 28 PASS, with the full profile, the first after every VBA module
  was reformatted in the house style. It tells how the failures of the run on `15bcf82` and of the
  run on `d8ff9b5` were fixed (#368, #384, #388). Its 23 pictures, `Test_Expected` included, are
  added as `docs/assets/screenshots/check-6777292-<sheet>.png`; the README gallery uses four of
  them. The README, the scope, the validation record, the repository structure, the Excel evidence
  guide and the documentation index name the run.

- The record of the unattended Excel check of November 20, 2026 on `15bcf82`
  ([`docs/evidence/2026-11-20-excel-check-15bcf82.md`](docs/evidence/2026-11-20-excel-check-15bcf82.md),
  #347, #349, #350, #352): 27 of 28 PASS, with the full profile (builds, round trips,
  pictures, synchronization). The failed check, `KEY_HIGHLIGHTS`, found that
  Reset parameters removed the duplicate-key rule on the nine `P_*` tables; the record
  tells how #368 fixed it and how #384 fixed the freeze that followed, and gives the
  quick run on `fcf25c3` that passes. Its 22 pictures show the dark navigation bar and
  are added as `docs/assets/screenshots/check-15bcf82-<sheet>.png`; the README gallery
  uses four of them.

- The record of the unattended Excel check of November 20, 2026 on `a7fa207`
  ([`docs/evidence/2026-11-20-excel-check-a7fa207.md`](docs/evidence/2026-11-20-excel-check-a7fa207.md),
  #347, #349, #351): 27 of 27 PASS, with the new `NAVIGATION` and `PROTECTION`
  checks. Its pictures show every 11 pt header fitting and the navigation bar
  on every sheet; the 23 pictures replace the four of the README gallery and
  are added as `docs/assets/screenshots/check-a7fa207-<sheet>.png`. The README, the
  workbook guide, the scope, the roadmap and the documentation index name the run.

- The record of the Excel check of November 20, 2026 on `27eb55a`
  ([`docs/evidence/2026-11-20-excel-check-27eb55a.md`](docs/evidence/2026-11-20-excel-check-27eb55a.md),
  #348, #351): 25 of 25 PASS, with the new `DATA_VALIDATION` check. Its pictures
  showed four 11 pt headers that did not fit; #356 fixes them. The README, the
  workbook guide, the scope, the roadmap and the documentation index name the run.

- Data validation on `Control`, the five input sheets and the parameter
  sheets (#348). A drop-down offers the risk classes, the switches and
  flags, and the keys of the `P_DRC` and `P_RRAO` tables; formula rules
  check the bucket and the sub-type of each risk class and the numbers.
  The run's validation stays the authority and its messages do not change.
  `tools/input_validation.py` defines the 92 rules once and
  `tools/build_template.py` writes them into the template. The unattended
  Excel check gains `DATA_VALIDATION`, which reads every rule back. A
  `-FromSource` build has no rules. The workbook guide lists the rules and
  the columns that have none. **Load sample data** and **Reset parameters**
  clear the contents and formats of the sheets they rewrite, not their
  rules, and the Excel check runs both before it reads the rules back.

- The v0.2.0 prototype closeout record
  ([`docs/evidence/2026-11-16-prototype-closeout.md`](docs/evidence/2026-11-16-prototype-closeout.md),
  #32). It binds the Excel evidence of `308cbc6` to main at `be73867`,
  whose workbook sources and template are the same, and records a
  fresh-checkout run and the hosted checks. It reconciles the milestone's 96
  issues, updates the interim evaluation's risks, limits and scope, and
  leaves the platform decision to v0.3.0. The milestone guide, roadmap,
  governance, scope and documentation index link it.

### Changed

- The workbook reports version `0.3.0` (`APP_VERSION`, the README sheet, the Log start lines), the
  version of the tag (#448).
- Every VBA module is back in the house style (#440): a blank line after each signature, centered
  procedure titles, the nine header fields in every public and long procedure, `On Error` in
  `INITIALIZE` and the clean exit in `EXIT PROCEDURE` where moving them changes nothing, lines of at
  most 120 characters, `vbNullString` for the empty string and an explicit compare mode in `InStr`.
  Nothing a module does changes. Three places keep their layout: `M_Main.ShowMessageLater`, whose
  handler only covers `Application.OnTime`; `TEST_Acceptance.CheckButtonClicks`, which reads the
  active sheet only in Excel; and the expected values that `tools/update_expected.py` writes into
  `M_Setup.WriteExpectedRows`.
- The message at the end of **Run FRTB-SA** and **Run regression test** opens through
  `Application.OnTime` at the first whole second at least a quarter of a second after the macro
  has returned (`OnTime` rounds its time to the closest second), so Excel has been idle long enough
  to draw the pressed button back in place behind it (#436). Closing the workbook before the message
  opens cancels it (`Auto_Close`), so Excel does not open the workbook again to show it. A run clears the outputs through the private `ExecuteClear`, so the button is pressed
  once; `ClearOutputs` is the button's macro. The acceptance checks are now twenty.
- A build from the template makes a new workbook from the copy of the template
  (`Workbooks.Add`) instead of opening the copy (`Workbooks.Open`) (#427). Excel 16.0 build 20729
  adds and changes shapes about four times more slowly in a workbook opened from a file than in a
  new one, whatever the file: the template saved by Excel itself, saved again as `.xlsm`, or
  opened without its notes, with AutoRecover off, with the printer off or with every sheet
  activated was as slow. On the self-hosted runner the bars of a build from the template took
  8.7 s opened and 2.2 s added (median of three builds of each), against 3.9 s in a build from
  source. A list of every sheet's shapes with their names, places, sizes, texts, fonts, fills,
  links and actions, of the notes, names, protection, view settings and formulas is the same for
  both builds, in memory and after a save and reopen. `WriteHeaderNotes` now treats a note it
  cannot read as one that differs, so it also removes a note from a header that needs none.

- Two changes for the time of a build and of the Excel check (#425). `WriteHeaderNotes` reads the
  note of each input header first and writes only a note that is missing or differs, so **Load
  sample data** no longer clears and adds the 40 notes again, and it lifts a sheet's protection
  only for a change. `AddNavigationBar` adds each shape of a sheet's bar with its name, place,
  caption, link and strip color, then sets the lines, fills, margins, alignment and fonts of all
  its headings and of all its entries through one `ShapeRange` each, not shape by shape; the
  bar looks as before, which `NAVIGATION` and the sheet pictures confirm in Excel.
  `NavigationShapeNames` returns its names as an array of String, which `Shapes.Range` needs: with
  an array of Variant it refused the call (1004), and the toggle fell back to one call per shape.
  `HEADER_NOTES` now runs **Load sample data** and requires every note to keep its shape. On the
  self-hosted runner with Excel build 20729 the bars of a build take about as long as before:
  most of that time is `Shapes.AddShape` itself, which costs several times as much in a workbook
  opened from the template as in one built from source and now and then stops for about half a
  second. A copy of the bar through the clipboard was quicker in one build and slower in the
  others, and emptied the clipboard of whoever ran it, so the bar is still built on each sheet.

- Table header rows are 30 points high instead of 42, as in the reference template: room for the
  two lines of an 11 pt header (#346). `HEADER_ROW_HEIGHT` in `CORE_Config` holds the value, which
  `WriteTableHeader` applies; the first table of `Home` keeps the 46 pt of its lead row. The test
  that every header fits its cell in two lines is unchanged and passes; a test pins the height.

- In Excel the sheets are protected for the interface only (`Protect UserInterfaceOnly:=True`): the
  user still cannot change a locked cell, and a macro writes without unprotecting anything. A write
  window used to unprotect and protect 23 sheets, which is most of the time the navigation toggle
  took. The first window of a session protects each sheet that way (Excel does not save the option, so
  a workbook opens protected as before), and a window after it opens only the workbook structure; a
  sheet made inside a window is protected when the window closes. A host that does not keep the option, such as LibreOffice, still unprotects and protects around each
  window: `KeepsInterfaceOnly` tells the host by reading `ProtectionMode` back, not by the name, which
  LibreOffice gives as Excel's. `PROTECTION` now requires `ProtectionMode` on every sheet and a
  script's write to a header to be accepted, where it required it refused, and
  `Test_TimeNavigationToggle` reports the first and the second window and toggle (#349, #353).

- The Normal style of the template is Aptos 11 pt with a 15 pt default row (it was Arial 10 pt and
  12.8 pt, the headless build's), so an empty cell, a new sheet and a row without a height of its
  own take the workbook's font. The first row of text of `Home` and `README` is 46 pt
  (`LAYOUT_LEAD_ROW_HEIGHT`) whatever it wraps to. Row 4, the thin spacer under the subtitle, stays
  9.95 pt, and the header rows of `Control`, `P_*` and `Test_Expected` stay as they are.
  `Test_TimeNavigationToggle` times an empty write window and the two toggles of the navigation bar,
  to show which of the two takes the time (#353).

- The navigation bar closes and opens faster. `SetNavigationVisible` sets the visibility of the bar's
  shapes of a sheet in one call, through a range of their names (`NavigationShapeNames`), instead of
  reading the name of every shape of 23 sheets and setting about fifty of them one by one; a sheet
  that lacks a name still goes shape by shape. The toggle triangle sits 2 px further right in B1.
  `NAVIGATION` reports how long the two toggles took (#353).

- The navigation bar has START and Home at the top of column A, in the rows that stay in view, and
  the other sections below the frozen rows. A grey triangle at the left of B1 of every sheet hides
  the bar (it points left) and, with the bar hidden, shows it again (it points right):
  `NavToggleHide` and `NavToggleShow`, which run `M_Main.ToggleNavigationBar` and refresh the ribbon.
  The title bar of row 2 starts in column B again, so B2 is blue and A2 stays black. `NAVIGATION`
  checks the triangles, the place of START and the states of the shapes after the toggle (#353).

- The sheet frame is narrower on the left. Column A is 18 wide (was 22) and column B a
  gutter 2 wide (was 4); the product name and the title of the sheet sit in column C, with the
  subtitle and the tables, where they were in column B, flush left with no indent. Columns A and B
  are frozen on every sheet, and no other column, so the navigation bar stays in view when a sheet
  scrolls sideways: the input, output and Log sheets no longer freeze column C. On row 2 columns A
  and B are black and the blue title bar starts in column C. The committed template, the
  acceptance data and the tests follow (#353).

- The sheet command buttons are rounded rectangles with their macro assigned, named `btn_` and the
  macro: navy with white text for **Run FRTB-SA**, light blue
  with a navy line and navy text for **Clear outputs** and **Run regression test**, Aptos 11 pt
  bold. They replace the form-control buttons, move with their cells (`xlMove`), and so follow
  column A when the navigation bar is hidden, which `SetNavigationVisible` no longer does by hand.
  `NAVIGATION` counts the `btn_` shapes (#353).
- The write window (`BeginWrite` and `EndWrite`) holds screen updating off from the moment it
  unprotects the sheets to the moment it protects them again, so **Clear outputs**, the navigation
  toggle and every other command that writes no longer flicker. The navigation toggle gives the
  `Saved` flag of the workbook back.

- The four test modules follow the house style for VBA, the last steps of #374: `TEST_Numeric` and
  `TEST_Regression`, `TEST_Acceptance` and `TEST_AcceptanceData`. They get the same header and
  documentation blocks, locals in PascalCase and `DECLARE` / task sections. `TEST_AcceptanceData` is
  generated, so `tools/build_acceptance_data.py` writes the new layout. Library calls stay without the
  `VBA.` prefix, which the LibreOffice tests do not resolve. `tests/test_excel_evidence.py` reads the
  continued result line of `TEST_Regression` and its renamed local. They change no behavior.
- `M_Setup` follows the house style for VBA, the ninth step of #374: the same header and
  documentation blocks on its 63 procedures, group banners for the build, the navigation bar, the
  buttons, the sheets and the parameters, locals in PascalCase and one statement per line. The block
  that `tools/update_expected.py` regenerates keeps its form. Library calls stay without the
  `VBA.` prefix, which the LibreOffice tests do not resolve. `tests/test_tooling.py` and
  `tests/test_key_highlights.py` read the text of the module and follow its new layout. It changes no
  behavior.
- `CORE_Params` follows the house style for VBA, the seventh step of #374: the same header and
  documentation blocks on its 52 procedures, the loaders in `DECLARE` / task sections, locals in
  PascalCase, one statement per line and `vbNullString`. The `ReadKeyValues` calls that
  `tools/key_highlights.py` reads stay on one line each. Library calls stay without the `VBA.`
  prefix, which the LibreOffice tests do not resolve. It changes no behavior.
- `CORE_SBM` follows the house style for VBA, the sixth step of #374: the same header and
  documentation blocks on its 31 procedures, the long loaders and the risk class calculation in
  `DECLARE` / `INITIALIZE` / task sections, locals in PascalCase, one statement per line and a
  `Case Else` on every `Select Case`. Library calls stay without the `VBA.` prefix, which the
  LibreOffice tests do not resolve. It changes no behavior.
- `CORE_Util` follows the house style for VBA, the fifth step of #374: the same header and
  documentation blocks on its 52 procedures, group banners for each family, locals in PascalCase,
  one statement per line and `vbNullString`. Library calls stay without the `VBA.` prefix, which the
  LibreOffice tests do not resolve. It changes no behavior.
- `M_Main` follows the house style for VBA, the fourth step of #374: the same header and
  documentation blocks, `ExecuteRun` in `DECLARE` / `INITIALIZE` / `RUN` / `CLEAN UP` / `EXIT PROCEDURE` /
  `ERROR HANDLER` sections with its error flow unchanged, and locals in PascalCase. Library calls stay
  without the `VBA.` prefix, which the LibreOffice tests do not resolve. It changes no behavior.
- `CORE_DRC` follows the house style for VBA, the third step of #374: the same header and
  documentation blocks, a `DECLARE` / `INITIALIZE` / task layout for `RunDRC` in seven sections, one
  declaration per line, locals in PascalCase and `vbNullString`. It changes no behavior; the
  reference reconciliation gives the same results.
- `CORE_RRAO` and `M_Dev` follow the house style for VBA, the second step of #374: the same
  header and documentation blocks, locals in PascalCase (`RunRRAO`, `Dev_ExportModules`), one
  declaration per line, `vbNullString` and `VBA.Left$`. They change no behavior. `tools/vba_lint.py`
  accepts the `VBA.` qualifier.
- `CORE_Config` follows the house style for VBA, the first step of #374: a header with nine
  fields, a documentation block on each procedure, aligned declarations with a comment, one
  statement per line and `vbNullString` for the empty string. It changes no value and no behavior.
  The tools that read constants from the module accept the aligned form.
- The navigation bar and the command buttons get a dark style (#347). Column A is black on every sheet; the bar is a stack of dark entries
  (`262626`, `D9D9D9` Aptos 9 pt) under amber section labels, with a strip in the
  sheet's tab color at the left of each entry, and the current sheet is a blue
  entry with white bold text and an amber strip. START, with `Home`, ends the
  bar. The buttons sit in the title bar in Aptos 11 pt, 19.5 pt high, and each
  output sheet has **Clear outputs**; `Test_Expected` has **Run regression
  test**. `NAVIGATION` counts the buttons. The workbook guide describes both; the
  sheet pictures and the README gallery are refreshed with the next Excel run.

- Table headers are 11 pt bold, and data rows stay at 10 pt (#351).
  `CORE_Config.HEADER_FONT_SIZE` sets the header size for the input and
  parameter tables, the output tables and the placeholder headers that
  **Clear outputs** rewrites. `P_DRC` columns D and E are 12 wide so that the
  header "Description" fits. Subtitle rows stay 30 pt high and sheets stay at
  100% zoom; `tests/test_template.py` pins all of these. The Excel check of
  `27eb55a` showed that 11 pt headers were cut: the second line of "Option
  maturity (years)", "Underlying maturity (years)" and "References reporting
  ccy" ran under the filter arrow, and "Reference" broke mid-word. Those
  columns of `In_Vega` and `In_Curvature`, column H of `Out_RiskClass` and
  column E of `P_CSR`, `P_EQ` and `P_COM` are wider, and a test estimates the
  wrap of every header. The Excel check of `9390788` showed two more capitals
  that broke mid-word, "SectorGroup" on `P_CSR` and "RHO_NAME" on `P_EQ`,
  because the estimate counted every character as 7.5 px. It now counts a
  capital as 9.4 px and an underscore as 7, flags exactly those two, and both
  columns are wider. The navigation bar's last section heading, which Excel cut
  to "TESTS AND", reads "TESTS & REFERENCE".

- `release/v0.3.0` is the only active integration branch, for milestone 3
  and repository maintenance, since milestone 2 closed on November 16, 2026
  (#342):
  - **Dependabot:** all three entries target `release/v0.3.0`, and the
    integrity gate requires it. Version updates follow once the
    configuration reaches main.
  - **Excel check:** `tools\Check-FRTB-Excel.cmd` and
    `Check-FRTB-Excel.ps1` check out `release/v0.3.0` by default.
  - **Documents:** the PR template, README, INSTALLATION, CONTRIBUTING,
    SECURITY, RELEASING, governance, scope, roadmap, labels, CI, Excel
    evidence, settings evidence and the website name `release/v0.3.0`.
    `release/v0.1.0` and `release/v0.2.0` are obsolete and are deleted
    under the release-branch lifecycle.

- Security settings now match the template baseline (#334):
  - **`SECURITY.md`:** states best-effort targets for a private report:
    acknowledgement within 5 business days, a first assessment within 10,
    and a status update at least every 14 days. They are not a service
    level.
  - **CodeQL:** a versioned workflow replaces GitHub's default setup. It
    analyzes Actions, JavaScript/TypeScript and Python with the
    `security-extended` suite, so the label scripts are analyzed too and
    the configuration can be rebuilt from a commit.

- Repository automation now matches the template baseline (#330):
  - **PR milestones:** the workflow reads each PR back after removing its
    milestone, fails if one remains, and lists the removals in the job
    summary.
  - **Labels:** label reconciliation declares `pull-requests: read`. A
    dry run lists the deletions still used by an issue or PR, and both the
    dry run and the refusal name up to ten of those issues and PRs.
  - **Dependabot:** version updates wait 14 days after a release, and the
    integrity gate requires it.

- The unattended check of November 15, 2026 on `308cbc6` passed 24 of 24 in
  desktop Excel, with the formatting review of every sheet and its fixes
  (#206). Its record is `docs/evidence/2026-11-15-excel-check-308cbc6.md`. The 22 sheet
  screenshots are in `docs/assets/screenshots/`, four of them in the README,
  and the status documents name the run.

- The unattended Excel check makes Microsoft Print to PDF the default
  printer for the run and restores the operator's default printer at the
  end, also when the run fails, so Excel does not wait on a slow printer
  whenever a workbook sets its page setup. Without Microsoft Print to PDF
  the default printer is not changed, and the log names no printer of the
  operator (#304).
- The documentation is checked against the code and the current state on
  November 11, 2026 (#288). The README, CONTRIBUTING, RELEASING, SCOPE,
  ROADMAP, SECURITY and the v0.2.0 guide name the unattended Excel check and
  say that it has not yet run in desktop Excel; the test, workbook and
  structure indexes list its modules, tests and tools; `validation.md` lists
  every change no Excel run has seen. Stale steps (Pages setup, the traffic
  App migration and legacy replay) are described as done, wrong statements
  are corrected (#95's rename, PR assignments, squash-merged synchronization,
  Boolean-formatted numbers and blank sub-types), and GOVERNANCE and the
  CHANGELOG no longer name a review app or other repositories.
- The repository, the project and the workbook are renamed K-FRTB-ASA
  (#261). Every link to the repository and to the website, whose address
  GitHub does not redirect, uses the new name, links in dated records
  included; dated records keep their wording. The workbook brand bar, the
  default build paths (`dist\K-FRTB-ASA.xlsm`), the tools, the tests, the
  social preview and two market-risk diagrams follow. The Excel evidence
  policy requires `danielep71/K-FRTB-ASA` and still accepts the former name
  for records made before the rename, such as the `323260b` run. The export
  format identifier `k-frtb-sa-vba-export-1` is unchanged. The wiki pages
  use the new name (wiki commit `ede036d`).
- Milestone 2 is titled v0.2.0 — ASA prototype, after the rename to
  K-FRTB-ASA. The current documents, the PR template and the documentation
  index use the new title and stage name; dated records and the CHANGELOG
  history keep the old one (#268).
- The documentation no longer contradicts itself or the configuration.
  Milestone due dates are planning targets, not release promises; the website
  is no longer listed outside the prototype scope; Issue triage also runs on
  milestone events; the curl step collects traffic and `traffic_history.py`
  merges it and writes the alerts; the README, CONTRIBUTING, the website and
  the traffic page state that the files listed in
  `docs/licenses/THIRD_PARTY_NOTICES.txt` stay under the MPL-2.0; the
  integrity check is strict on main and release branches; the governance
  example of release synchronization is the merge-commit PRs #243 and #244,
  and the fast-forward after #13 is marked as historical; SECURITY covers
  `release/v0.3.0`; governance states which form asks for the area and
  which for the document and section, and lists the `test/` branch prefix;
  LABELS cites #117 for milestone 2 and copies four label descriptions from
  the catalogue; the settings evidence no longer calls its annotated baseline
  verbatim and marks the security-update row as superseded by #191; the
  tools, tests and structure indexes list every tool and test file. The
  changelog has one Changed section, and superseded entries name the change
  that superseded them (#249).
- The workbook texts, Log messages and docs name the column captions the
  workbook shows (`References reporting ccy`, `Alternative Sb used`,
  `Risk class`) instead of the engine keys, which stay in brackets where
  they help. One MAR reference per rule: MAR21.8-MAR21.14 for one curvature
  risk factor per issuer or commodity (was MAR21.100, a correlation
  paragraph) and MAR22.11-MAR22.13 for the gross JTD. The guide and the
  README say that Run regression test works in development builds only, the
  `Results` description adds the binding scenario and the tie note (#138),
  and the README sheet subtitle reads "Version 0.2.0-prototype" (#250).
- `tests/requirements.txt` pins colorama 0.4.6, the Windows-only dependency
  of pytest, with its marker and hashes, so the hashed install also works on
  Windows; `tests/tooling/test_requirements_platforms.py` fails when a
  Windows-only dependency of pytest is missing. `INSTALLATION.md` and
  `tools/README.md` install the three requirements files and name the
  quality gates they run, the documented compile command matches the one
  each file records, Python 3.12 or newer is stated throughout, and
  `integrity-report/` is ignored (#246).
- The README, scope, structure, releasing, contributing, validation,
  methodology, roadmap, governance, CI, milestone and documentation-index
  pages and the website state the current status: one desktop Excel run is
  recorded on `323260b`, on one host, with the remaining manual checks in
  #28, #72, #85 and #206; the six #29 interpretations are decided and
  implemented, not independently reviewed, and reviewed for the certified
  scope in v0.3.0. The validation record lists #203, #209 and #210 as
  changes no Excel run has seen and says that the reconciliation variant
  enables three discretions, with `FX_CURVATURE_DIVISOR_ALL` in a separate
  run; the README says that securitization DRC must not be entered, since
  `In_DRC` cannot identify one. Dated records are unchanged (#248).
- The wiki describes the first recorded desktop Excel run, with its exact
  candidate, one-host scope and remaining manual checks (#32). The update
  was prepared as a patch and published with the rename on November 11,
  2026 as wiki commit `ede036d`; the patches are removed from the
  repository.
- The label sync and drift scripts build their API requests from
  `GITHUB_API_URL`, with trailing slashes removed, and fall back to
  `https://api.github.com` when it is unset, so they also run on a GitHub
  Enterprise host (#234).
- When the label sync refuses to prune, it names every planned deletion
  that is still used, in one message, instead of stopping at the first one,
  so one run shows every label to migrate (#235).
- The traffic alert reads the history commit its own collection published,
  or the unchanged commit when nothing changed, instead of the
  `traffic-history` branch: `traffic_publish.py` writes it to the step
  outputs, the export job exposes it as `history-sha`, and the alert checks
  its format before checking it out. A re-run or an outside push to the
  branch no longer changes the data an alert reads (#233).
- The required integrity check runs Ruff (pyflakes, import order and a
  complexity limit of 15), mypy in strict mode with `warn_unreachable`, and
  actionlint on every workflow. Their versions are pinned with hashes or a
  verified checksum, and in CI a missing tool fails the check. The tooling
  and the tests are annotated to pass them (#219).
- SECURITY lists what each entry point reads, writes and deletes, the host
  settings the scripts need and the data rules, and adds a good-faith
  research clause. Governance and the PR template require checks and review
  on the final head SHA, renewed after a content push, and `docs/CI.md`
  states that CodeQL runs as the default setup (#223).
- The bug, feature and documentation forms require a target end date, and
  offer an optional workaround or recovery (bug) and alternatives (feature).
  Issue triage reports an issue in a closed milestone and a missing,
  impossible or late target date, the body's planning line taking precedence
  over the form field, and it now also runs on milestone events. Traffic
  alerts write their schedule as `**Target completion date:**` planning
  lines, so triage reads their date (#221).
- `tools/check_repository.py` checks the `#fragment` of every local Markdown
  link against the anchors of its target, GitHub heading slugs and HTML ids,
  and rejects duplicated explicit anchors. A new weekly and manual workflow,
  `link-check.yml`, requests the external links and separates verified,
  unverifiable and broken ones, outside the required checks (#218).
- CI is reproducible: the integrity gate runs on exact Python and Node.js
  versions, both requirements files pin every package by hash and install
  from wheels only, each integrity run uploads a report bound to its commit,
  run and attempt, push runs are no longer canceled by later pushes, and
  PR milestone events have one concurrency group per PR (#220).
- GIRR vega takes inflation and cross-currency basis risk factors along the
  option maturity only (MAR21.8 FAQ4): `In_Vega` accepts the sub-types
  `YIELD` (the default), `INFLATION` and `XCCY`, and rejects an underlying
  maturity on the last two or any other sub-type. Their correlations are the
  option maturity correlation times the delta correlation of the
  corresponding risk factors (MAR21.94). The sample results and the 52
  regression values are unchanged (#209).
- The methodology records my review of the 59 FAQs of MAR21-MAR23 in the
  Basel Framework MAR standard. The curvature input contract states the
  relative commodity shock and the permitted CSR floor at zero, and the input
  conventions, on the README sheet too, state that every variant of a
  currency is one FX risk factor. The one gap the review found, GIRR vega
  for inflation and cross-currency basis, is #209 (#210).
- The first desktop Excel run is recorded in
  `docs/evidence/2026-10-31-excel-run-323260b.md`, on `323260b`. Both builds,
  both compiles, the regression test (52 of 52) and both round trips passed,
  and the validator reports PASS. The checks by eye, the host and the log
  digests are in the record, with five screenshots under
  `docs/assets/screenshots/`. The README badge, the website note and
  `docs/validation.md` now state this evidence and what it leaves untested
  (#28).
- `tools\Record-FRTB-ExcelRun.cmd` records the Excel run in one step. It
  reads the environment from Excel and the registry into `session.log`,
  builds, compiles, exports and compares both workbooks, and calls
  `tools/record_excel_run.py`, which writes `host.json` from the logs only and
  validates it. The manual procedure stays; only the checks a person must
  judge are left by hand (#199).
- Dependabot security updates are on. The settings document, its evidence and
  CI record the change and how a security update PR, which opens against
  main, is retargeted to the active release branch (#191).
- GOVERNANCE, LABELS, CI, SECURITY, the Code of Conduct and the v0.2.0
  milestone guide state my roles and decisions in the first person, and the
  label table matches the catalogue descriptions. Dated evidence and closed
  records are unchanged (#187).
- The traffic history moves to CSV files: views and clones per day, one
  snapshot per collection day with the repository's stars, forks, watchers
  and open issues, and the top referrers and paths. The workflow adds the
  repository request to the App-token curl step, merges with
  `tools/traffic_history.py`, publishes atomically with
  `tools/traffic_publish.py`, writes three README badges, and opens a
  traffic alert issue when traffic spikes, stars or forks grow, or a new
  referrer appears. `import-legacy` replays the former JSON snapshots (#185).
- `.gitattributes`, `.gitignore` and `.editorconfig` are the complete file
  baseline: Git attributes for PDFs, all Office packages, fonts, media and
  archives; ignore rules for Office and Access locks, coverage, packaging and
  Node caches; editor indentation for every text type. Every tracked file
  keeps the same Git attributes, nothing is renormalized, and the template
  stays the only tracked Office package. No regulatory text is stored; the
  files state the rule for a byte-for-byte copy (#179).
- Migrate traffic collection to an isolated GitHub App token and curl-only
  API step; retain validated atomic publication with the workflow token (#181).

- The issue forms ask for the affected area, the validation evidence and the
  dependency status in the form Issue triage checks; the bug form also asks
  for the full commit SHA, a sourced expected value and the Excel or
  LibreOffice environment, and the feature form for the compatibility impact.
  The outdated branch history is removed from their opening note. The labels
  and the assignee are unchanged (#177).
- The settings evidence, the Excel evidence guide and the market-risk diagram
  notes describe only this repository, and the #168 entry below links to
  `AGENTS.md` instead of restating its rules (#174).
- The settings document names the default-branch ruleset "Protect main", as it
  is live, states that the traffic-history rule blocks deletion and force
  pushes while direct pushes stay allowed for the traffic workflow, and
  records the security features: Dependabot alerts, private vulnerability
  reporting, secret scanning and push protection on, Dependabot security
  updates off (#167). (superseded by #191)
- Six label descriptions are reworded in the first person, and P1 now reads
  "Confirmed calculation bug: wrong results for valid inputs", used only with
  `bug`, consistently in the catalogue, the PR template, the issue forms,
  LABELS and GOVERNANCE. Closed issues #45 and #48 and their PRs #46 and #49,
  about invalid inputs, move from P1 to P2 (#162).
- The PR milestone reconciliation runs only for PR events, the schedule, or a
  push or dispatch on the default branch, so a dispatch on another branch no
  longer runs that branch's workflow with `pull-requests: write`;
  `tools/check_repository.py` requires the condition (#160).
- The label catalogue uses schema 2, a single `labels` list without overlays,
  and the unused label policy file is removed. The label scripts are replaced
  by schema-2 versions that keep the guard against pruning a used label and
  write one summary when the final check fails. Live reconciliation runs only
  from the default branch, and the validation job has a 5-minute timeout
  (#158).
- `FX_CURVATURE_DIVISOR` divides only the FX CVRs of options that do not
  reference the reporting currency, which a new `RefReportingCcy` column on
  `In_Curvature` marks (MAR21.98). The new `FX_CURVATURE_DIVISOR_ALL` divides
  every FX CVR: the alternative that needs supervisory approval, labeled as
  such. An unrecognized flag rejects the row. The sample's USD/EUR row is
  flagged; with both switches off, the sample results are unchanged.
  Compatibility: the column moves `Comment` on `In_Curvature` one column to
  the right, so a workbook built earlier needs a rebuild or an inserted
  column; until then its comments are rejected as flags, never applied
  (#144, from the #29 decisions).
- The methodology states the curvature input contract the upstream pricing
  must follow: shock sizes (MAR21.98, MAR21.99), the delta deduction, the
  loss-positive sign, entry before the FX divisor, and no position on the
  sqrt(2) discretions for curvature shocks. It also records that a `P_CSR`
  override of the covered-bond risk weight applies to the whole bucket. The
  `In_Curvature` and `P_CSR` bucket 8 descriptions follow; no calculation
  changed (#140, from the #29 decisions).
- Import the shared repository-settings target and separate local/historical
  evidence, recording verified live alignment and PR-based synchronization (#149).
- The PR template, the release procedure, the v0.2.0 milestone guide and the
  governance controls table describe release-branch synchronization through a
  reviewed merge-commit PR from main, without a direct fast-forward or a
  ruleset bypass (#151).
- `release/v0.3.0`, created on October 28, 2026 from `69e3df3`, is the
  integration branch for milestone 3, starting with the methodology
  decisions of #29. `release/v0.2.0` keeps the prototype closeout,
  repository maintenance and Dependabot. Governance, contributing and the
  roadmap name both lines (#132).
- The prototype milestone guide names its assignee directly and limits the
  input-validation statement to the required-parameter cases covered by the
  recorded regression evidence (#32).
- The social preview image shows "PROTOTYPE 0.2.0", rendered again from its
  HTML source with the figures unchanged, and the root README navigation links
  the wiki after the website (#126).
- Dependabot version updates for GitHub Actions and both pip directories target
  `release/v0.2.0`; activation requires this configuration on `main` (#118).

- Milestones contain issues only. Historical PR assignments are removed;
  trusted metadata automation reconciles future PRs and bot changes. The PR
  checklist, contribution rules and Dependabot entries follow the same policy,
  with offline regression coverage (#104).

- The workbook reports version `0.2.0-prototype`, matching milestone v0.2.0 —
  SA prototype: `APP_VERSION`, the README sheet, the Log start line, the
  committed template and the README badge and status callout (#113).
- Prototype and maintenance work integrates on `release/v0.2.0`, created on
  October 27, 2026 from `0eb819b`; `release/v0.1.0` is superseded and is
  deleted under the release-branch lifecycle once milestone 2 is closed.
  Governance, contributing, installation, the README, security, scope,
  roadmap, releasing, CI, settings, the PR template and the issue forms
  follow; the Dependabot targets moved under #118 (#117).
- The documentation names the milestones as renumbered on October 27, 2026:
  v0.1.0 — Repo setup (first v0.0.1), v0.2.0 — SA prototype and v0.3.0 —
  Regulatory baseline and certification scope (#112).
  - The roadmap moves every later milestone one step: engine v0.4.0,
    workbook v0.5.0, independent validation v0.6.0, hardening v0.7.0, one
    reserved v0.8.0, release candidate v0.9.0, first certified release
    v1.0.0.
  - Releasing, scope, installation, contributing, governance, CI, settings,
    Excel evidence, the directory READMEs, the PR template and the issue
    forms follow; the methodology decisions (#29) belong to v0.3.0.
  - `release/v0.1.0` keeps its name. Dated records and earlier changelog
    entries keep the names in effect when they were written; the setup guide
    notes the renaming.
- The README names the milestones by their titles after the renumbering of
  October 27, 2026 (v0.1.0 — Repo setup, v0.2.0 — SA prototype, v0.3.0 —
  Regulatory baseline and certification scope), states that pull requests
  carry no milestone (#104), and lists the export, comparison and evidence
  tooling, the Excel evidence document, the market risk diagrams and the
  wiki (#110).
- The market risk framework diagram is a map of approaches, without project
  names (#102).
  - Market risk: the IMA for approved desks (expected shortfall,
    non-modellable risk factors, default risk charge) and the SA for the
    other desks (SBM, DRC, RRAO).
  - CVA risk: BA-CVA, reduced or full; SA-CVA, delta and vega; the MAR50.9
    alternative.
  - Below each approach, the earlier Basel 2.5 (2009) or Basel III (2011)
    rule; the total is RWA = 12.5 × K for each requirement.
  - The other four diagrams are unchanged.
- The repository is renamed from MKT-FTRB-SA, whose name transposed the
  letters of FRTB, to K-FRTB-SA, the workbook's name (#95).
  - Every link, clone command, label search and label command uses
    `danielep71/K-FRTB-SA`, dated records included; their content is
    unchanged.
  - The Excel evidence policy requires `danielep71/K-FRTB-SA` as the record's
    repository.
  - The label scripts identify themselves as `k-frtb-sa-…`.
  - GitHub redirects the old URLs.

- Maintenance audit: refresh the roadmap's dated issue inventory and remove
  unnecessary third-person wording from current guidance, forms and the PR
  template. Approval requirements and historical evidence are preserved (#93).

- Comments in the non-Markdown files now describe this repository (#87).
  - The sync script no longer claims that the tests change the input
    sheets: the regression test writes only to `Test_Expected`.
  - Module headers drop the unmaintained `UPDATED` date. `TEST_Numeric`
    follows the common header layout, and every COMPATIBILITY section names
    Excel and LibreOffice, except `M_Dev`, which needs Excel.
  - The prototype-checks workflow describes the whole suite it runs.
  - `.editorconfig`, `.gitattributes` and `.gitignore` cover only this
    repository's file types, with the same effect on every tracked file.
  - The label scripts identify themselves by this repository's name.
  - The social preview says "Excel / VBA workbook" instead of "toolkit".

- Removed `AGENTS.md` at the owner's request. Its rules duplicated the
  governance, contribution, scope and CI documents, which remain
  authoritative; CONTRIBUTING now also states the US English convention
  (#68). (superseded by #168)

- Release branches are deleted once obsolete: milestone closed, head
  integrated into main, no PR, updater or workflow targeting them and a
  repository-wide search finding no current guidance that names them as
  active. Governance defines the conditions and the
  owner's exclusion-based deletion procedure; the rulesets are unchanged and
  keep protecting active branches (#66).

- The owner deleted the setup branch `release/v0.0.1` after the v0.0.1
  closeout. Its head `b4d6c02` is on main, and the closed milestone and the
  closeout record remain the setup baseline. The release deletion ruleset
  excluded the branch only for the deletion and was then restored. Branch
  guidance, the PR template and the issue forms no longer describe the branch
  as retained (#62).

- After setup closeout, repository maintenance and all Dependabot version
  updates use `release/v0.1.0`, milestone 2, under the owner decision in #51.
  Consolidate the duplicate Actions coverage and retain both CI-parser and
  prototype pip manifests. Align current branch guidance, forms and templates;
  reject duplicate, retired, missing or incorrectly assigned updater entries
  in the integrity gate. `release/v0.0.1` stayed historical and protected,
  closed to new work, until the owner deleted it (#62). (superseded by #117)

- The roadmap records the owner-approved milestone plan from the closed
  v0.0.1 setup to v1.0.0, the first certified release, with each milestone's
  objective and exit condition; the old unversioned phases are replaced, and
  the methodology decisions (#29) move to v0.2.0 (#55).
- Settings, governance, CI, roadmap, traffic and contribution documents and
  the issue forms now record the required `Repository integrity` check,
  automatic Codex review on PR open and active traffic collection, and no
  longer describe them as pending (#2, #23, #8).
- Synchronized main setup controls into the prototype line, preserving its
  template and module layout. Shared guidance and forms describe both active
  milestones; prototype tests install the separate CI parser dependency (#31).


- Repository files consistently use the MIT license; removed external-project
  references and superseded license files at the owner's request (#5).
  (superseded by #158)

- GitHub About description and topics identify the FRTB-SA project and its
  setup-stage maturity (#3); the owner later updated them to describe the
  Excel/VBA prototype (#8).
- Main, release branches, and version tags have active protection rules;
  workflow action SHA pinning and the available public-repository security
  controls are enabled. The required integrity gate was added later under #2.
- Documentation uses the correct display name FRTB-SA while retaining the
  existing MKT-FTRB-SA repository identifier and URLs (#3). (superseded by
  #95)

### Fixed

- The Excel check no longer runs together with another Excel job on the runner host: the job
  takes the host's Excel runner lock after its checkout (`tools/ExcelRunnerLock.ps1`), waits
  while another job holds it, takes over a lock whose job is gone, and releases it in a last
  step that always runs. A job that finds Excel open waits and then fails without closing it.
  Its timeout grows by 100 minutes, the longest wait for the lock. On 2026-12-05 an Excel job
  on the host crashed with RPC 0x800706BE while a second runner drove Excel.
- `tools/Sync-FRTB-VBA.ps1` stops, without saving and keeping its safety copy, when the workbook is
  open in another Excel instance, even where Excel holds no lock on the file (#428). Excel 16.0
  build 20729 opens a local workbook without locking it, so a second Excel no longer got it
  read-only, and the synchronization saved over a workbook the user still had open. That
  instance's next save would then have written back the old modules. The script now looks for the
  workbook's path among the running objects of the Windows session, where Excel lists each workbook
  it has open, before it starts its own Excel. The read-only test stays for a session whose running
  objects cannot be read. `SYNC_FAILURE`, which failed in every full run through the self-hosted
  runner, tests this path.

- **Export results** keeps a text that looks like a number as text. It wrote the values into the new
  workbook before pasting the formats, so a value landed in a General cell and was read as typed: an
  ID such as `007` in the `Reference` column of the `Log` became 7. It now pastes the formats and the
  column widths first (#418).

- "Credit quality" on `In_DRC` clears its filter arrow: its column is 18 wide instead of 14. The full
  Excel check of `425b49a` showed it as the one header that still touched the arrow after #415.
  `test_headers_fit_their_cells` missed it because it measured columns in the pixels of Calibri 11;
  since #402 the Normal style is Aptos 11, and a stored width w spans about 8w pixels, as the
  column borders in the pictures of that check measure. With that width the test flags exactly this
  header on the template before the fix.

- The filter arrow no longer covers the end of a one-line header on the input sheets. With the
  30 pt header rows of #411, a centered line sits within reach of the arrow, and the full Excel check
  of `4bfe3ed` showed it over "Risk class" and "Bucket". Thirteen columns of the input sheets are
  wider, so that each such header leaves the width of the arrow free on both sides: risk class 16,
  bucket 12, tenor 10, seniority 15, market value 18, DRC maturity 14, RRAO category 14 and gross
  notional 20. `test_headers_fit_their_cells` now checks one-line headers of a filtered table too.

- The template built in LibreOffice protects `Home` again. Since #403, the first closing window
  found that LibreOffice takes the protection for the interface only and does not keep it, opened
  the sheet where it found out, `Home`, and protected only the sheets after it the old way.
  `SetProtection` now protects that sheet the old way too. Excel keeps the option and was not
  affected; the template committed before this change had not been rebuilt since #403.

- The template build deletes the shapes in a macro, `RemoveSheetShapes`, and no longer from the
  script. The sheets are protected for the interface only, which covers a macro and not a call
  from outside the workbook, so `Build-Workbook.ps1 -Template` stopped with "The specified value is
  out of range" in the full Excel check. `OpenWriteWindow` and `CloseWriteWindow`, which only that
  script used, are gone.

- `NAVIGATION` counts the name of each sheet in column C of Home from the first table down. The
  title of Home sits in C2 since the frame moved to column C, so counting the whole column found
  `Home` twice.

- A repeated key is highlighted again after **Reset parameters**. The full check found no rule on
  nine tables (`KEY_HIGHLIGHTS`, "0 rules"). The cause I found is that Excel refuses
  `FormatConditions.Add` on a sheet that is protected for the interface only, even from a macro, and
  the rule's own error handling hid the refusal. `MarkDuplicateKeys` opens the sheet with `LiftSheetProtection`, adds the rule and protects
  the sheet again with `RestoreSheetProtection`. The check's message names the number of rules of
  the cell. The change is not yet shown in Excel.

- Column A, the black column of the navigation bar, stays black below the banner of the output
  sheets. `ClearTableArea` cleared columns 1 to 60 from the header row down, and the engines call it
  on every run and **Clear outputs** calls it too, so the bar was left on white on `Results`, the
  `Out_*` sheets and `Log` after the first run. It now clears columns 2 to 60, and `CLEAR_OUTPUTS`
  reads the fill of column A on all six sheets; the old code fails it in LibreOffice too.

- The navigation bar toggle of the ribbon hides column A with the bar, and shows it again at the
  width it had, and moves the sheet buttons by that width, because they do not follow the cells. It
  hid the shapes of the links and left the black column in place, which is what #353 found on the
  host. The acceptance check `NAVIGATION` toggles the bar and reads column A, every shape and the
  first button of all sheets.

- The round trip of the development workbook passes again (#374). `TEST_Numeric` had a trailing comment
  that touched its code, and the VBE puts a space before it on export, so the exported module
  differed from the source. The comment is spaced, and a test fails when one touches its code.

- The duplicate-key rule no longer freezes Excel (#368). `M_Setup.LocalFormula` translated the
  formula in the last cell of the sheet, which stretched the used range to the last row and column, so
  the acceptance checks that walk `UsedRange` cell by cell did not end. It now uses `BH1` and reads the
  used range afterwards. A test pins that the scratch cell is not the last cell.
- Two tools now match the template baseline (#332):
  - **Issue triage:** the audit reports a dependency section that is empty
    or holds only `_No response_`.
  - **Traffic history:** each daily metric and each day's snapshot record the
    newest collection that observed them, besides the one that last changed
    them. A collection replayed out of order no longer replaces values a
    later collection observed. Earlier files are read with the new columns
    blank and upgraded on the next merge.

- `M_Setup` compiles in desktop Excel again. #326 declared two module
  constants after the first procedures, which Excel rejects ("Only comments
  may appear after End Sub") and LibreOffice accepts. They now stand in the
  module constants. `tools/vba_lint.py` reports any module-level code after
  a procedure (#327).

- The sheet review in desktop Excel (#206) found these faults, now fixed:
  - **Fonts and alignment:** a run or **Clear outputs** left the rewritten
    output cells in Arial at the bottom of the cell, the template's Normal
    style. Every cell is again Aptos and vertically centered.
  - **Headers:** output tables have the same navy header as the other
    sheets.
  - **Input formats:** amounts showed a trailing decimal separator in Excel
    (`5.000.000,`). They now show two decimals, and tenors and maturities
    in years one to three.
  - **Wrapped descriptions:** the bucket descriptions of `P_CSR` and `P_EQ`
    lost their second line in Excel. Their rows now get the height of the
    lines they need, counted the same way on every host.
  - **Results and outputs:** the "Capital requirement" rule spans its table;
    the binding scenario is right-aligned with the amounts, and its SBM
    total is navy rather than red. The flags of `Out_RiskClass` and the
    buckets of `Out_Buckets` are centered, and the bucket table of
    `Out_DRC` is centered vertically before a run.
  - **Divisor:** `SPECIFIED_DIVISOR` shows four decimals.

- The unattended Excel check no longer reports a wrapped Trust Center
  message as missing: it matches the message in the log whatever line
  breaks the console put inside it. A sheet picture whose paste came out
  empty is copied again, up to four times, and is reported as not taken if
  it stays blank, so a blank picture is never counted. The check of
  November 15, 2026 on `7aaa47e` showed both faults (#324).

- `tools\Build-Workbook.ps1` turns Excel alerts off again after the
  workbook's macros have run and before it saves. The macros turn alerts
  back on when they finish, so the `-Template` save as `.xlsx` waited on a
  hidden question about dropping the VB project, and the build hung in
  desktop Excel (#302).
- The unattended Excel check reads the exit code of each synchronization
  launcher. It started them with `Start-Process` and never read the process
  handle, so the exit code was empty and both launchers were reported as
  failed, although their logs show they succeeded (#297).
- The workbook build turns Excel's printer communication off while it sets
  the page setup of every sheet, and back on at the end, so Excel applies it
  in one batch instead of querying the default printer for each property
  (#295). It was meant to stop the `-Template` build from hanging in desktop
  Excel; the cause of that hang was the save, fixed by #302.
- The unattended Excel check exits 2 with "NOT STARTED: Excel could not be
  started" when Excel is missing or COM cannot start it, as documented,
  instead of ending with exit code 1 and a raw COM error (#290).
- The Trust Center check of the unattended Excel check no longer reports a
  false failure when a group policy turns the VBA project access on: it
  reports the check as not run, with the reason, and changes nothing. In the
  other cases it restores the user's own setting exactly as found, absent
  included, instead of writing the effective value into it (#283).
- When a synchronization launcher of the unattended Excel check passes its
  3-minute limit, the check ends the launcher's whole process tree and the
  Excel it started through COM, and waits for them, instead of ending only
  `cmd.exe`. An Excel opened by hand is never closed (#279).
- The prototype checks no longer fail when the runner cannot reach the
  ubuntu.com package mirrors: the LibreOffice install tries the runner's
  mirror with short apt timeouts and its own limits, then installs again
  from the kernel.org mirror of the Ubuntu archive over HTTPS with a
  warning. The step limit is 12 minutes and the job limit 25 (#263).
- The Excel run recorder exits 2 when Git or Python is missing, the checkout
  has local changes or the VBA project access is off, so the launcher
  reports NOT RECORDED instead of RECORDED WITH FINDINGS. It checks the VBA
  project access before it creates the bundle. `tools/check_issues.py` takes
  the API root from `GITHUB_API_URL`, with trailing slashes removed, and
  falls back to `https://api.github.com`, as the label scripts do (#247).
- Vega and curvature rows now reject the sub-types MAR21 does not define for
  them, as the delta already did: GIRR curvature for `INFLATION` or `XCCY`
  (MAR21.8), equity vega and curvature for `REPO` (MAR21.12), a CSR sub-type
  other than `BOND` or `CDS`, and any FX sub-type, also in delta. Such rows
  were added to the capital; they are now skipped and logged. The reference
  applies the same rules, the README sheet lists the sub-types each input
  accepts, and the sample results are unchanged (#245).
- The label sync and drift summaries put names, colors, paths and API
  errors in code spans whose backtick fence outlasts any backtick in the
  value, and turn CR, LF and CRLF into spaces, so an API value can no longer
  end its span or break a table row (#217).
- `Results`, `Control`, `Test_Expected` and the `P_*` sheets freeze only
  their header rows, so no frozen line runs through their narrow tables; the
  `In_*`, `Out_*` and `Log` sheets keep their key columns in view. The
  Control Description column is wide enough for every description. Found in
  the first Excel run; no value changes (#203).
- The first recorded Excel run found three faults in the tools. The
  recorder now calls the VBA editor through IDispatch, which Windows
  PowerShell needs for its objects, and records the references before the
  compile. `Export-FRTB-VBA.ps1` records each component's type in
  `export-manifest.json`, and `compare_vba_export.py` takes the document
  modules from it, because the VBE's export of `ThisWorkbook` and the sheets
  has no `VB_Base` line (#201).
- `RefReportingCcy` on `In_Curvature` accepts only TRUE, FALSE or blank, as
  documented. Aliases such as YES, NO, Y, N, 1 and 0 were read as flags; they
  now reject the row, in the VBA and the reference. A cell that LibreOffice
  saves as a number formatted TRUE or FALSE is read as the flag it shows. The
  LibreOffice variant logs four rejected flags (#144).
- A DRC obligor whose positions name different buckets is logged as an error
  and skipped with all its positions, instead of taking the first position's
  bucket (MAR22.22). When its positions differ in credit quality, the worst
  one, with the highest risk weight, applies with a warning, instead of the
  first one (MAR22.24). The reference, the methodology and the tests follow;
  the sample results are unchanged (#142, from the #29 decisions).
- With `GIRR_SPECIFIED_CCY_DISCRETION` on, the sqrt(2) division of MAR21.44
  also applies to the inflation and cross-currency basis risk weights of a
  specified currency or the reporting currency, not only to the tenor
  weights. The Control description, the methodology and the reference follow;
  the sample results are unchanged because the discretion is off by default
  (#136, from the #29 decisions).
- A cash-equity DRC position (`EQUITY` seniority) with a maturity between
  three months and one year is rejected and logged instead of being scaled:
  MAR22.16 and its FAQ allow only three months or at least one year. The
  `In_DRC` description, the methodology and the reference follow; the
  sample results are unchanged (#134, from the #29 decisions).
- The LibreOffice installation step of the prototype checks stops after 8
  minutes, so a hung package mirror fails the job early instead of holding it
  for the whole 20-minute limit (#124). (superseded by #263)
- MAR paragraph references now cite the paragraph that holds each rule
  (#115): netting of sensitivities MAR21.4(2) (In_Delta subtitle, CORE_SBM,
  methodology); commodity tenors MAR21.13(1) and vega maturities MAR21.8(4)
  (P_General); the DRC maturity floor MAR22.18 and one-year horizon MAR22.15
  (P_DRC); the RRAO weights MAR23.8(2)(a) and (b) (P_RRAO); the DRC steps in
  CORE_DRC; sensitivity definitions MAR21.19-26 (README sheet, methodology).
  The template is rebuilt; no parameter value or result changes.
- Workbook presentation now survives template generation: the XLSX saves
  hidden gridlines, role-colored tabs, frozen headers and identifiers, and
  landscape print settings. Data-row spacing, table borders, README
  separators, readable display labels and initial output headers follow the
  shared toolkit style. VBA formatting and the headless build are updated
  together, with saved-presentation and regeneration checks (#76).
- **Clear outputs** and a failed run no longer remove the output sheet
  headers. Results, the Out_* sheets and Log return to the template's empty
  state: headers in row 5 and the note in row 6, with "Run failed" on
  Results after a failure. The build, Clear outputs and the failure path
  share one placeholder routine, `CORE_Util.WriteOutputPlaceholder` (#85).

- Tagged parameter tables reject blank keys and internal blank rows rather
  than truncating later matrix data and leaving correlations at zero (#48).

- Required numeric parameters fail with key/source context instead of using
  zero for invalid text. Validation and conversion share a full invariant
  dot-decimal/scientific grammar; comma/grouped/junk/overflow text is rejected
  while actual numeric cells retain their value (#41, PR #39 review).
- Parameter-table values and vertex lists are required numbers: a blank or
  nonnumeric risk weight, correlation, liquidity horizon or DRC/RRAO weight,
  or an invalid, blank or missing `P_General` vertex-list entry, now stops
  the run with the sheet, table and row or list named, instead of becoming
  zero, being dropped or being truncated by `Val`. Every run clears the
  output sheets first and again on failure, so a failed run leaves neither
  earlier nor partial capital and notes the failure on `Results`. The
  reference applies the same numeric-text grammar to inputs (#45).
- Label pruning now checks issue/PR associations against the validated,
  policy-resolved reconciliation plan, respecting selected overlays and
  `prune: false`. Used-label protection also applies to direct CLI runs;
  offline regression fixtures cover the guard without live deletions, including
  exact matching and bounded association scans for comma-containing names (#25).
- Prototype documentation consistency: the v0.1.0 roadmap table renders as
  one table, the repository settings describe both integration branches, and
  the source, template, validation and workbook guides match the lint rules,
  CI triggers, build-time window settings and core worksheet access. Module
  comments in `M_Main`, `M_Setup` and `CORE_Util` were corrected; no code
  changed (#40).
- The structure, validation and README pages describe the VBA sync tools.
  The workbook guide says that `Dev_ExportModules` exports only from a
  workbook in the repository root or `dist\` (#77).
- Post-closeout documentation consistency: milestone names use their live
  titles with the em dash; completed work (#2, #6, #7, #8, #23, #31) is no
  longer described as pending; source archives are described as omitting the
  `export-ignore` paths; the test module and runtime test tables list
  `TEST_Numeric` and `test_numeric_contract.py`; the roadmap shows each
  v0.1.0 issue's state; the structure policy reflects the approved Excel/VBA
  prototype and the existing evidence and milestone directories; and the setup
  closeout record gains a dated addendum on the completed next decisions. No
  code changed (#59).

### Added

- A synchronization pull request needs no new automated review when its head
  is the integration merge commit, its diff against the release branch is
  empty, and the integration's final-head review covered the same tree. Its
  record names that review; the required check still runs. A synchronization
  that changes any file is reviewed as usual (#321).

- `Repository integrity` and `Prototype checks` run on pull requests into any
  branch, so a pull request stacked on another task branch is checked before
  it merges into it. Pushes still run `Repository integrity` only on `main`
  and `release/**`. `tools/check_repository.py` now fails when a workflow's
  branch filter leaves out `main`, the default branch the filters name. It
  also fails when the integrity triggers change or its job gets a condition
  (#320).

- The unattended Excel check helps the review of the sheets (#206, #316).
  After a sample run, `TEST_Acceptance` checks that no cell holds a date,
  in Excel and in LibreOffice, and, in Excel only, that no cell displays
  `####` and that every sheet has its gridlines off and the tab color of its
  group. `Check-FRTB-Excel.ps1` then takes a picture of every sheet, after
  Clear outputs and after a sample run, into the folder `sheets` of its zip.

- `docs/FRTB-SA_methodology_guide.pdf`, a 78-page methodology guide to the
  standardized approach as the workbook implements it (#311). It follows the
  calculation chain:
  - the rules and the architecture;
  - sensitivities and delta aggregation;
  - the five risk classes;
  - vega and curvature;
  - default risk capital and the residual risk add-on;
  - the sample portfolio end to end;
  - the limits, the decided interpretations and the validation.

  Its worked numbers are those of the sample portfolio and match the
  independent Python reference. `docs/methodology.md` stays authoritative. The
  documentation index links the guide.
- The record of the unattended Excel check of November 12, 2026, on
  `1badef1`: 21 of 21 checks passed on one host, and the validator reports
  PASS (#306). It binds the run to the candidate, the logs and the workbooks
  by SHA-256, compares the Excel-built template with the committed one, and
  lists the earlier attempts of the day and their fixes (#296, #298, #303,
  #305). Six screenshots taken by the check are in `docs/assets/screenshots/`.
  The README, CONTRIBUTING, RELEASING, SCOPE, ROADMAP, the v0.2.0 guide,
  `validation.md`, `EXCEL_EVIDENCE.md` and the indexes cite it, and no longer
  say that the check has not yet run in Excel; the remaining Excel review is
  #206.
- `tools\Check-FRTB-Excel.cmd` runs every Excel check of a branch
  unattended. It checks the branch out, records the run with
  `Record-FRTB-ExcelRun.ps1`, and runs `TEST_Acceptance` in Excel: the
  sample run, the failed-run and Clear outputs state (#85), numeric text,
  the rejection of sub-types MAR21 does not define (#245, #276), the frozen
  panes, the autofilters, the Control descriptions (#203) and the
  invalid-row variant (#28). It also
  runs the `-FromSource` and `-Template` builds, the Trust Center error path
  when asked, and the synchronization checks (#72). It then writes a summary,
  pictures and a zip. `TEST_AcceptanceData` holds the variant and its
  expected results, generated from the independent reference by
  `tools/build_acceptance_data.py`; `tests/test_acceptance.py` runs the
  checks in LibreOffice (#274).
- [AGENTS.md](AGENTS.md) holds the editorial and assistant rules. Governance
  and contributing link to it (#168).
- `tools/check_repository.py` fails when a workflow lacks top-level
  permissions, a job lacks a timeout, a checkout keeps its credentials, a job
  outside an explicit list gets a write permission, or the label
  reconciliation is not restricted to the default branch. The current
  workflows already comply; no exception is needed (#165).
- **Issue triage** audits every open issue on issue events: assignee, one
  priority with P1 only on `bug`, a milestone, catalogue labels and a
  dependency section consistent with `blocked`. It is read-only.
  `tools/check_issues.py --check-config`, run by `tools/check_repository.py`,
  checks the issue forms, the label guide and Dependabot against the
  catalogue (#163).
- `Results` shows a note when two or three correlation scenarios give the
  same SBM total, naming the tied scenarios and the one reported. Ties still
  resolve in the order low, medium, high, now recorded as a reporting
  convention; the capital and the sample results are unchanged (#138, from
  the #29 decisions).
- The v0.2.0 — SA prototype milestone guide (`docs/Milestones/v0.2.0.md`)
  and an interim prototype evaluation written before the Excel run
  (`docs/evidence/2026-10-27-prototype-evaluation.md`). The roadmap lists
  the milestone's issues as read back on October 27, 2026; the
  documentation index and governance link both documents (#32).
- Project website with capabilities, workbook setup, methodology and validation
  links, shared site styling, and a root README website link (#100).
- Market risk and CVA method maps (#98): five diagrams in
  `docs/assets/market-risk/`, as SVG masters and PNGs.
  - They cover the FRTB-SA and CVA frameworks, perimeter to RWA: SBM, DRC and
    RRAO; BA-CVA and SA-CVA, with the MAR50.8 carve-out and the MAR50.9
    alternative. The internal models approach and the simplified standardized
    approach are named.
  - `tools/build_market_diagrams.py` regenerates them reproducibly with
    CairoSVG 2.9.1.
  - They are method maps, not the prototype's implemented scope.

- Excel evidence record and validator (#82):
  - `docs/EXCEL_EVIDENCE.md` defines the manual procedure, the `host.json`
    record, the rules, the outcomes and the limits.
  - `.github/excel-evidence-policy.json` lists the required references, the
    regression item count and the ordered stages: build, compile and
    regression, and the round trip in both modes.
  - `tools/check_excel_evidence.py` checks a bundle, offline, against the
    sources and the policy in Git at the candidate commit. It also checks
    the policy against `M_Setup`.
  - Offline tests use synthetic bundles. No Excel run is recorded yet (#28).
    (superseded by #205)
- Excel round-trip tools (#79):
  - `tools/Export-FRTB-VBA.ps1` exports a workbook's VBA read-only, with
    macros disabled, to an empty folder with `export-manifest.json`.
  - `tools/compare_vba_export.py` compares the export with the source of a
    commit, read from Git, in production or development mode. Re-cased
    identifiers are ignored, and document modules must hold no code. It
    reports the export's binding to the workbook as VERIFIED, FAIL or
    UNVERIFIED.
  - The workbook guide describes the round trip that #30 needs. Offline
    tests cover the comparison; no Excel export is recorded yet. (superseded
    by #205)

- VBA synchronization for an existing workbook (#72):
  - `tools/Sync-FRTB-VBA.ps1` replaces the standard modules of an `.xlsm`
    through Excel. A production workbook takes `src/modules`; a development
    workbook adds `tests/modules`. With `-SourceDir`, only the modules found
    in a folder are imported, identified by their `Attribute VB_Name`.
  - The script keeps a safety copy if the synchronization fails, and never
    writes cells or sheets.
  - Launchers: `Sync-FRTB-VBA.cmd` for the checkout,
    `Sync-FRTB-VBA-Downloads.cmd` for a downloads folder, and
    `Build-Workbook.cmd` for a double-click build. They print paths with
    delayed expansion, so `cmd.exe` never runs characters such as `&` that a
    path contains.
  - Offline PowerShell 7 tests cover the script's selection logic. The Excel
    run of the scripts is not yet recorded (#28).

- Release procedure and version convention in `RELEASING.md` (SemVer, `v`
  tags on main, changelog cut on request, evidence by stage) and the v0.0.1
  setup closeout record with the verification readback, including the
  owner's zero-alert security readback, the wiki entry page and the deferred
  `v0.0.1` tag, which has no complete setup-only candidate on main (#8).
- Excel/VBA SA prototype (#20/#22): SBM for five risk classes, DRC
  non-securitization and RRAO; independent Python reference, LibreOffice
  reconciliation and methodology/workbook/validation documentation. Excel
  host evidence remains pending (#28). (superseded by #205)
- Committed macro-free template and template-based builds; production and
  workbook modules under `src/modules`, with test modules under
  `tests/modules` (#30/#34). Generated `.xlsm` workbooks remain local.
- Owner-approved prototype integration branch `release/v0.1.0` alongside
  `release/v0.0.1` for setup.


- Universal Repository integrity check for ordinary PRs and pushes to main
  and release branches; one local entry point for configuration, tracked
  whitespace, local documentation targets and existing maintenance tests.
  Weekly Dependabot version updates cover Actions on both integration lines,
  the CI parser and the existing prototype test packages (#7).

- Owner-requested persistent traffic-history branch, daily/manual main-only
  collection, offline tooling checks, operational documentation, and an
  explicit analytics credential/first-run prerequisite (#23). The collector
  rejects malformed rows and existing empty history before publication.

- Bug, feature, and documentation issue forms with owner/type/priority defaults;
  one PR merge checklist; conduct and security policies with reporting routes;
  default-branch activation and manual milestone triage guidance (#6).
- Navigation glyphs and descriptive MIT/setup/development badges on the
  project entry points and new participation policies.

- Purposeful source, tests, documentation, tooling, and workbook-reservation
  READMEs; repository structure, source/generated-file and evidence policies,
  conditional VBA round-trip requirements, and local setup instructions (#5).

- Contribution walkthrough, detailed v0.0.1 milestone guide, triage and
  closeout procedures, integration verification, and a distinction between
  enforced controls and maintainer procedures (#4).

- Repository editing, ignore, and Git attribute policies, including the approved
  `src/workbook/FRTB_Template.xlsx` path (#5).

- Owner-selected integration branch `release/v0.0.1`, branch governance and
  agent instructions: all task PRs target the release branch; integration
  into main uses a separate owner-requested merge-commit PR (#4).

- Canonical 20-label catalogue, trusted synchronization, read-only drift
  detection, retained evidence, and issue-triage guidance (#1, PR #9).
- Documented repository settings baseline and pending setup dependencies
  (#2, PR #10).
- Project purpose, implementation-status table, scope and decision register,
  source/validation policy, roadmap, and current getting-started commands (#3).

v0.3.0 is a prototype, tagged so that a version names its sources. Its LibreOffice
reconciliation with the independent reference and its desktop Excel checks on one host are
recorded; no workbook is published, and regulatory certification is not claimed.
