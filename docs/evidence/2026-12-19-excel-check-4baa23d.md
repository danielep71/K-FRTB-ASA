# 🪟 Excel check — December 19, 2026, on `4baa23d`

The fourteenth recorded session of K-FRTB-ASA in desktop Excel, and the first
full run with the stage that follows the flow of a user, `USER_FLOW` (#600).
It is also the first full run with the state of the outputs (#596), the
production workbook without the regression test (#597), the restore of the
delivered settings (#598), **Clear portfolio data** (#599), the cover (#611)
and the CSV import stage (#529). The [check of `b5186f0`](2026-12-16-excel-check-b5186f0.md)
is the last full run before them.

I started the full unattended check `tools\Check-FRTB-Excel.ps1` (#274)
through the Excel check workflow on the self-hosted runner twice on December
19, 2026:

1. On `70aac2b` of `release/v0.5.0`, the merge of #622
   ([run 50545770761](https://github.com/danielep71/K-FRTB-ASA/actions/runs/50545770761)):
   `RESULT=FAIL`, 39 of 43. The section [The failed run](#-the-failed-run)
   explains the four failures.
2. On `4baa23d` of `fix/600-excel-check-findings`, the branch of #624 that
   fixes them, from 23:48:10 (UTC+01:00)
   ([run 50549856169](https://github.com/danielep71/K-FRTB-ASA/actions/runs/50549856169)).
   It took 11 minutes 28 seconds. Every check it ran passed: `RESULT=PASS`,
   43 of 43, with `RIBBON_TAB_SHOWN` and `CSV_IMPORT_DIALOGS` not run by
   design (they need a person) and `TRUST_CENTER_ERROR` not requested.

This record is the evidence of the second run. #624 squash-merges the branch
into `release/v0.5.0` with the same tree, so the run stands for the merge
commit.

| | |
| --- | --- |
| Candidate | `fix/600-excel-check-findings` at `4baa23d72e64c0fdd29a528fb49ba1bd72c789ae`, on `70aac2b` of `release/v0.5.0` |
| Template | `src/workbook/FRTB_Template.xlsx`, SHA-256 `4d2b9f7e836819881d0884db6dac3d92956d79b99d5cefae2b942f4a442aef4c` |
| Validator outcome | **PASS**: `tools/check_excel_evidence.py` on the recorded run, on the runner |
| Operator | Daniele Penza, who started the workflow |

On this host, the workbook builds from the template and from source, compiles,
passes its regression test (76 items) and its 20 acceptance checks with the
sheets and the structure protected, and round-trips: the exported modules equal
the source of the commit. The sample total is **3,308,488.78** and the
invalid-row variant's 3,491,900.75, the values of the independent reference.
A user's flow runs from the sample to the cleared portfolio data in 16 steps,
and after each command the state of the outputs, the status on `Cover`, the
commands, the application settings and the protection are as expected. The run
is not regulatory validation, and it says nothing about methodology (#29) or
performance.

The bundle stays on the runner, because it records the computer name and
local paths. This record takes its results from the job's log, which prints
every stage and the summary.

## 🖥️ Host

The self-hosted runner of the Excel check workflow: Excel 16.0, build 20813 as
the check reports it, comma decimal separator.

## 🚦 Recorded run

| Stage | Result |
| --- | --- |
| `build_development` | PASS, exit code 0 |
| `compile_development` | PASS, **Debug → Compile VBAProject** with no error |
| `regression` | PASS, through `-RunTests`: 76 items |
| `round_trip_development` | PASS: 24 modules, 0 differences, binding verified |
| `build_production` | PASS, exit code 0 |
| `compile_production` | PASS, **Debug → Compile VBAProject** with no error |
| `round_trip_production` | PASS: 16 modules, 0 differences, binding verified |

Both round trips also compare the workbook module with
`src/document/ThisWorkbook.cls` (#596, #611).

## ✅ Acceptance checks in Excel

`TEST_Acceptance.Test_RunAcceptanceInExcel_Silent`, in a copy of the development
workbook. The seconds are those of `ACCEPTANCE_SECONDS`:

| Check | Result | Seconds |
| --- | --- | ---: |
| `SAMPLE_RUN` | PASS: total 3,308,488.78, 0 errors, 0 warnings | 1.5 |
| `FAILED_RUN` | PASS: `Results` C6 shows "Run failed (see the Log sheet): Invalid numeric parameter in [GIRR_RW] data row 1, column 2 (P_GIRR): blank" | 1.0 |
| `CLEAR_OUTPUTS` | PASS: headers in row 5 and the note in row 6 on `Results`, the `Out_*` sheets and `Log`; column A stays black | 1.3 |
| `BUTTONS` | PASS: 94 buttons and triangles on 33 sheets at their places, each with its macro of this workbook | 0.2 |
| `BUTTON_CLICKS` | PASS: 34 clicks; each button did what it promises and left the calculation mode, the events and the screen updating as they were | 11.5 |
| `PRESS_FEEDBACK` | PASS: 94 buttons and triangles moved 1.5 pt down and to the right with another fill, and came back | 0.4 |
| `NUMERIC_TEXT` | PASS: rejected as text `0,5`, `1.000,5`, `1,5`; accepted `0.5`, `-1.25e2` and the number 0.5 | 7.9 |
| `UNDEFINED_SUB_TYPES` | PASS: the nine rows are rejected with their messages, and the results are the sample's | 1.4 |
| `FROZEN_PANES` | PASS: 32 sheets frozen as in the template | 1.3 |
| `AUTOFILTERS` | PASS: 12 input and staging sheets filtered as in the template; `In_Delta` filtered on GIRR shows its 10 GIRR rows only | 0.0 |
| `CONTROL_DESCRIPTIONS` | PASS: the Description column is 125.25 wide; its texts need 117.75 | 0.0 |
| `DISPLAYED_VALUES` | PASS: 57,277 cells on 33 sheets after a sample run; none shows `####` | 2.3 |
| `NO_DATES` | PASS: none of these cells holds a date | 1.0 |
| `SHEET_VIEW` | PASS: 33 sheets without gridlines, each with the tab color of its role | 1.3 |
| `DATA_VALIDATION` | PASS: 129 rules on the input and parameter sheets, as in the template, also after **Load sample data** and **Reset parameters** | 22.5 |
| `HEADER_NOTES` | PASS: 52 notes on the headers of the six input sheets, kept in place by **Load sample data** | 6.0 |
| `NAVIGATION` | PASS: 32 sheets, each with a marker and 32 links, and the cover without a bar, all listed on `Home`; the buttons as set; the toggle hides and shows column A and the bar in 2.4 s | 4.0 |
| `KEY_HIGHLIGHTS` | PASS: 14 `Key \| Value` tables after **Reset parameters**: a key is plain, and the same key in the row below is red | 15.6 |
| `PROTECTION` | PASS: 33 sheets and the structure protected without a password; 11,784 unlocked cells, all in the input fill; protected for the interface only | 6.0 |
| `INVALID_ROW_VARIANT` | PASS: total 3,491,900.75, 22 errors and 2 warnings, as the independent reference | 1.0 |

The workbook has 33 sheets (32 on `b5186f0`): `Cover` is new and first (#611).
It has 94 buttons and triangles (76) and 57,277 cells with a value after a
sample run (39,744).

## 🧭 The flow of a user (#600)

`USER_FLOW`: PASS, 16 steps, from the sample run to the portfolio data
cleared. `TEST_Acceptance.Test_UserFlowInExcel_Silent`, in a copy of the
development workbook, loads the sample and runs, changes a parameter and runs
(`PARAMETERS` = `MODIFIED`), restores the delivered values (`AS DELIVERED`),
imports, validates and commits the six example files and runs, changes an
input (`OUT OF DATE`), runs a run that fails and a commit that is refused, runs
again, exports the results and clears the portfolio data. After each command
it checks the state of the outputs and the status on `Cover`, `PARAMETERS`,
that no command is held busy, the screen updating, the events and the
calculation mode, and the protection of the sheets and of the structure. The
questions the ribbon asks first and the file dialogs need a person; the stage
calls the commands below them.

## 🎀 Ribbon, cover and CSV import

| Check | Result |
| --- | --- |
| `COVER` | PASS: the workbook opens on `Cover`; the notice about macros is hidden with macros and shown without; the workbook is saved after the open and after a save; `cover.png` is its picture (#611) |
| `BUILD_RIBBON` | PASS: exit code 0, regression 76 items; controls 73 of 73, icons 15 of 15, the relationship to the part and the VBA project present |
| `RIBBON_CALLBACKS` | PASS: the bar shown at open, hidden by the toggle and shown again; **Clear outputs** changed `Results` |
| `RIBBON_COMMANDS` | PASS: **Validate inputs** logged its end and left `Results` as it was; **Export results** wrote the file; **Go to** opened `P_COM`; **Clear inputs** left no row and no figures, and the sample total came back |
| `RIBBON_KEPT_BY_EXCEL` | PASS: after Excel opened and saved the workbook, controls 73 of 73, icons 15 of 15, the part and the VBA project still there |
| `RIBBON_ROUND_TRIP` | PASS: 24 modules, 0 differences, binding verified |
| `RIBBON_SYNC` | PASS: the modules synchronized into a copy; controls 73 of 73, icons 15 of 15, the part and the VBA project kept |
| `RIBBON_TAB_SHOWN` | NOT_RUN by design: the tab on the screen and a click on each command need a person ([ribbon](../ribbon.md)) |
| `CSV_IMPORT` | PASS: the six example files imported without a finding, `LOADED`, then `VALID` with 95 rows, then `COMMITTED` (48 delta, 12 vega, 12 curvature, 10 DRC, 10 securitization DRC and 3 RRAO rows); the run gives 3,308,488.78, the sample total (#529) |
| `CSV_TEMPLATES` | PASS: the six templates the workbook writes equal `docs/csv/templates` |
| `CSV_IMPORT_DIALOGS` | NOT_RUN by design: the file dialogs, the confirmation of the commit and the state of the commands on the screen need a person |

## 🏗️ Builds, pictures and synchronization

| Check | Result |
| --- | --- |
| `PICTURES` | PASS: the results, the control sheet, the failed run (results, summary and log) and the cleared outputs |
| `SHEET_PICTURES` | PASS: 68 of 68, every sheet before and after a sample run |
| `BUILD_FROM_SOURCE` | PASS: `-FromSource -RunTests`, exit code 0 |
| `BUILD_TEMPLATE` | PASS: `-Template` saved a macro-free template, SHA-256 `29f76ef543a4677b7bbfca89214f67f869e8d83337f2431468521615aac6bab1` |
| `TRUST_CENTER_ERROR` | NOT_RUN: not requested; the workflow does not change the Trust Center of the runner |
| `SYNC_PRODUCTION` | PASS: compiled; total 3,308,488.78 as expected; calculation mode kept |
| `REGRESSION_COMMAND_PRODUCTION` | PASS: no regression test, and no button of it on `Control` or `Test_Expected` (#597) |
| `SYNC_DEVELOPMENT` | PASS: compiled; total 3,308,488.78; regression 76 of 76; calculation mode kept |
| `REGRESSION_COMMAND_DEVELOPMENT` | PASS: the regression test and its two buttons (#597) |
| `SYNC_FOLDER` | PASS: `CORE_Config` replaced from a folder of downloaded modules |
| `SYNC_FAILURE` | PASS: the synchronization stops with exit code 1 while another Excel has the workbook open (#428), keeps its safety copy and leaves the workbook unchanged |
| `LAUNCHER_Sync-FRTB-VBA.cmd` | PASS, exit code 0 |
| `LAUNCHER_Sync-FRTB-VBA-Downloads.cmd` | PASS, exit code 0 |

The run logged `EXCEL_LEFT_OPEN=1, closed at the end of the run`, and four
Excel processes that ended late after their `Quit` (#509, #514).

I did not compare the sheet pictures, `cover.png` or the Excel-built template
with earlier ones: they stay in the bundle on the runner. The check lists the
template's differences in `template-differences.txt` there.

## ❌ The failed run

The run on `70aac2b` failed four checks. Their causes are fixed in #624, and
the run above passes them:

- **`USER_FLOW`**: after every run, the outputs and `Cover` showed
  `OUT OF DATE` instead of `CURRENT`. The check of the state read the hidden
  fingerprint on `Results` only by its formula, a choice made for LibreOffice;
  in Excel the cell's formula is hidden on a protected sheet. It now reads the
  value first and the formula after.
- **`round_trip_development`, `round_trip_production` and
  `RIBBON_ROUND_TRIP`**: one difference each. The report that names it stays
  on the runner; the source holds one line that the VBE rewrites, in
  `CORE_Staging`, which both modes import. The VBE writes the constant
  `1000000000000000#` as `1E+15`, so the exported module differs from the
  source. The source now writes `1E+15`, and
  `tools/vba_lint.py` rejects a number with sixteen digits or more.
- **`SHEET_PICTURES`**: 67 of 68; the chart that takes the picture of
  `Out_RiskClass` stayed empty after four clipboard attempts, the flaky copy of
  #324. Nothing changed for it, and the run above took 68 of 68.

Every other check of that run passed, among them `COVER` and `CSV_IMPORT`.
The LibreOffice tests had not seen the two defects: LibreOffice returns the
formula of the hidden cell, and it keeps the constant as written.

## 🔁 Since the run on `b5186f0`

[That run](2026-12-16-excel-check-b5186f0.md) passed 37 of 37. The changes in
between that this run checks:
- **The state of the outputs (#596):** a run keeps a fingerprint of what it
  read; showing `Results`, `Out_Summary` or `Cover` compares it with the
  workbook. The workbook module holds code, and the round trips compare it.
- **The production workbook without the regression test (#597):**
  `REGRESSION_COMMAND_PRODUCTION` and `REGRESSION_COMMAND_DEVELOPMENT` are new.
- **The restore of the delivered settings (#598), Clear portfolio data (#599)
  and the delivered parameters (#534):** the user flow calls them.
- **The cover (#611):** the `COVER` stage is new, and the acceptance checks
  count the 33rd sheet.
- **The CSV import stage (#529):** `CSV_IMPORT` and `CSV_TEMPLATES` are new.
- **The user flow (#600):** `USER_FLOW` is new.

The run has 43 checks that pass, from 37.
