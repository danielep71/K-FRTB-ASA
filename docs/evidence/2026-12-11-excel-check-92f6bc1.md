# 🪟 Excel check — December 11, 2026, on `92f6bc1`

The eleventh recorded session of K-FRTB-ASA in desktop Excel, and the first full
run since the other-sector buckets moved inside the square root of the
aggregation across buckets (#458). It is also the first with the pressed sheet
buttons and their click checks (#436), the run timing (#438) and the VBA house
style (#440) since the [check of `bc73dd9`](2026-12-06-excel-check-bc73dd9.md).
I started the full unattended check `tools\Check-FRTB-Excel.ps1` (#274) through
the Excel check workflow on the self-hosted Windows runner
([run 48871968211](https://github.com/danielep71/K-FRTB-ASA/actions/runs/48871968211)),
on December 11, 2026, from 21:44:49 (UTC+01:00). It took 6 minutes 1 second.
Every check it ran passed: `RESULT=PASS`, 37 of 37, with `RIBBON_TAB_SHOWN` not
run by design (the tab on the screen and a click on each command need a person)
and `TRUST_CENTER_ERROR` not requested.

| | |
| --- | --- |
| Candidate | `release/v0.4.0` at `92f6bc1fe28f2f8acd68ab84769958bec04fd3c0` |
| Template | `src/workbook/FRTB_Template.xlsx`, SHA-256 `7e35821ee9aebe3eb12be126b3ae136d0edc3d8ba1f8069465d98550db612b3d` |
| Validator outcome | **PASS**: `tools/check_excel_evidence.py` on the recorded run, on the runner |
| Operator | Daniele Penza, who started the workflow |

On this host, the workbook builds from the template and from source, compiles,
passes its regression test (52 items) and its 20 acceptance checks with the
sheets and the structure protected, and round-trips: the exported modules equal
the source of the commit. The sample total is **3,794,088.06** and the
invalid-row variant's 3,833,596.34. These are the values of the independent
reference after #458, which an independent implementation also gives on the
sample ([benchmark](2026-12-11-benchmark-python-mit.md)). The build keeps the
ribbon part, its 43 controls, its 9 icons and its VBA project after Excel saves
it, round-trips and synchronizes. The commands **Validate inputs**, **Export
results** and **Go to** work when a script calls them. The modules synchronize
into an existing workbook, also through the launchers, and the synchronization
refuses a workbook that another Excel has open. The run is not regulatory
validation, and it says nothing about methodology (#29) or performance.

The bundle stays on the runner, because it records the computer name and
local paths. This record takes its results from the job's log, which prints
every stage and the summary.

## 🖥️ Host

The self-hosted runner of the Excel check workflow: Excel 16.0, build 20802 as
the check reports it, comma decimal separator. The workflow takes the host's
Excel runner lock (#431). Two earlier attempts on `92f6bc1`, a smoke run after
the push and a first full run, stopped before any check: an Excel that no job
had started was open on the host, and the lock waits ten minutes for it to
close and never closes it. This run started after it was closed.

## 🚦 Recorded run

| Stage | Result |
| --- | --- |
| `build_development` | PASS, exit code 0 |
| `compile_development` | PASS, **Debug → Compile VBAProject** with no error |
| `regression` | PASS, through `-RunTests`: 52 items |
| `round_trip_development` | PASS: 14 modules, 0 differences, binding verified |
| `build_production` | PASS, exit code 0 |
| `compile_production` | PASS, **Debug → Compile VBAProject** with no error |
| `round_trip_production` | PASS: 9 modules, 0 differences, binding verified |

The development round trip counts 14 modules instead of 13 since
`TEST_Performance` (#438).

## ✅ Acceptance checks in Excel

`TEST_Acceptance.Test_RunAcceptanceInExcel_Silent`, in a copy of the development
workbook. The seconds are those of `ACCEPTANCE_SECONDS`:

| Check | Result | Seconds |
| --- | --- | ---: |
| `SAMPLE_RUN` | PASS: total 3,794,088.06, 0 errors, 0 warnings | 1.1 |
| `FAILED_RUN` | PASS: `Results` C6 shows "Run failed (see the Log sheet): Invalid numeric parameter in [GIRR_RW] data row 1, column 2 (P_GIRR): blank" | 0.4 |
| `CLEAR_OUTPUTS` | PASS: headers in row 5 and the note in row 6 on `Results`, the `Out_*` sheets and `Log`; column A stays black | 1.1 |
| `BUTTONS` | PASS: 57 buttons and triangles on 23 sheets at their places, each with its macro of this workbook | 0.1 |
| `BUTTON_CLICKS` | PASS: 15 clicks; each button did what it promises and left the calculation mode, the events and the screen updating as they were | 7.3 |
| `PRESS_FEEDBACK` | PASS: 57 buttons and triangles moved 1.5 pt down and to the right with another fill, and came back | 0.2 |
| `NUMERIC_TEXT` | PASS: rejected as text `0,5`, `1.000,5`, `1,5`; accepted `0.5`, `-1.25e2` and the number 0.5 | 10.2 |
| `UNDEFINED_SUB_TYPES` | PASS: the nine rows are rejected with their messages, and the results are the sample's | 2.2 |
| `FROZEN_PANES` | PASS: 23 sheets frozen as in the template | 0.6 |
| `AUTOFILTERS` | PASS: five input sheets filtered as in the template; `In_Delta` filtered on GIRR shows its 10 GIRR rows only | 0.0 |
| `CONTROL_DESCRIPTIONS` | PASS: the Description column is 125.25 wide; its texts need 105.75 | 0.0 |
| `DISPLAYED_VALUES` | PASS: 28,199 cells on 23 sheets after a sample run; none shows `####` | 2.1 |
| `NO_DATES` | PASS: none of these cells holds a date | 1.8 |
| `SHEET_VIEW` | PASS: 23 sheets without gridlines, each with the tab color of its role | 0.5 |
| `DATA_VALIDATION` | PASS: 92 rules on the input and parameter sheets, as in the template, also after **Load sample data** and **Reset parameters** | 14.8 |
| `HEADER_NOTES` | PASS: 40 notes on the headers of the five input sheets, kept in place by **Load sample data** | 4.0 |
| `NAVIGATION` | PASS: 23 sheets, each with a marker and 22 links, all listed on `Home`; the buttons as set; the toggle hides and shows column A and the bar in 1.7 s | 3.0 |
| `KEY_HIGHLIGHTS` | PASS: 10 `Key \| Value` tables after **Reset parameters**: a key is plain, and the same key in the row below is red | 9.4 |
| `PROTECTION` | PASS: 23 sheets and the structure protected without a password; 8,596 unlocked cells, all in the input fill; protected for the interface only | 1.5 |
| `INVALID_ROW_VARIANT` | PASS: total 3,833,596.34, 22 errors and 1 warning, as the independent reference | 0.8 |

`BUTTONS`, `BUTTON_CLICKS` and `PRESS_FEEDBACK` are new since `bc73dd9` (#436).
The checks take 61 seconds.

## 🎀 Ribbon stage (#353, #414)

| Check | Result |
| --- | --- |
| `BUILD_RIBBON` | PASS: exit code 0, regression 52 items; controls 43 of 43, icons 9 of 9, the relationship to the part and the VBA project present |
| `RIBBON_CALLBACKS` | PASS: the bar shown at open, hidden by the toggle and shown again; **Clear outputs** changed `Results` |
| `RIBBON_COMMANDS` | PASS: **Validate inputs** logged its end and left `Results` as it was; **Export results** wrote the file; **Go to** opened `P_COM` |
| `RIBBON_KEPT_BY_EXCEL` | PASS: after Excel opened and saved the workbook, controls 43 of 43, icons 9 of 9, the part and the VBA project still there |
| `RIBBON_ROUND_TRIP` | PASS: 14 modules, 0 differences, binding verified |
| `RIBBON_SYNC` | PASS: the modules synchronized into a copy; controls 43 of 43, icons 9 of 9, the part and the VBA project kept |
| `RIBBON_TAB_SHOWN` | NOT_RUN by design: the tab on the screen and a click on each command need a person ([ribbon](../ribbon.md)) |

## 🏗️ Builds, pictures and synchronization

| Check | Result |
| --- | --- |
| `PICTURES` | PASS: the results, the control sheet, the failed run and the cleared outputs |
| `SHEET_PICTURES` | PASS: 46 of 46, every sheet before and after a sample run |
| `BUILD_FROM_SOURCE` | PASS: `-FromSource -RunTests`, exit code 0, regression 52 items |
| `BUILD_TEMPLATE` | PASS: `-Template` saved a macro-free template, SHA-256 `ded970d49f8207dadd7781180bff2eb236e64dbeb8e453e7f08c9a2603d7a0b2` |
| `TRUST_CENTER_ERROR` | NOT_RUN: not requested; the workflow does not change the Trust Center of the runner |
| `SYNC_PRODUCTION` | PASS: compiled; total 3,794,088.06 as expected; calculation mode kept |
| `SYNC_DEVELOPMENT` | PASS: compiled; total 3,794,088.06; regression 52 of 52; calculation mode kept |
| `SYNC_FOLDER` | PASS: `CORE_Config` replaced from a folder of downloaded modules |
| `SYNC_FAILURE` | PASS: the synchronization stops with exit code 1 while another Excel has the workbook open (#428), keeps its safety copy and leaves the workbook unchanged |
| `LAUNCHER_Sync-FRTB-VBA.cmd` | PASS, exit code 0 |
| `LAUNCHER_Sync-FRTB-VBA-Downloads.cmd` | PASS, exit code 0 |

I did not compare the sheet pictures or the Excel-built template with earlier
ones: both stay in the bundle on the runner. The check lists the template's
differences in `template-differences.txt` there; the earlier records explain
the host differences it finds.

## 🔁 Since the run on `bc73dd9`

[That run](2026-12-06-excel-check-bc73dd9.md) passed 35 of 35. The changes in
between:
- **Calculation (#458):** the other-sector buckets (CSR 16, equity 11) stay inside
  the square root with a gamma of 0%. The sample total falls from 3,877,792.81 to
  3,794,088.06, and the variant's from 3,917,301.09 to 3,833,596.34. The
  regression items, the acceptance data and the template were regenerated from
  the reference, and Excel agrees with them.
- **Sheet buttons (#436):** the buttons and triangles look pressed when clicked.
  Three new acceptance checks click them.
- **Run timing (#438)** and **VBA house style (#440).**
- **Benchmark (#444, #445):** the case exporter, the adapter and the comparer
  are Python tools; they change nothing in the workbook.
- The version 0.3.0 (#448) and `release/v0.4.0` as the integration branch (#451),
  and dependency updates of the tooling and the CI (#455 to #457).

## ⏱️ Where the six minutes go

From the times of the job's log, in minutes and seconds:

| Stage | Time |
| --- | ---: |
| Recorded run | 1:07 |
| Acceptance checks | 1:05 |
| Pictures of the runs | 0:12 |
| Sheet pictures | 0:48 |
| Build from source | 0:32 |
| Build of the template | 0:31 |
| Ribbon stage | 0:43 |
| Synchronization | 0:46 |
| Launchers | 0:17 |
| **Total** | **6:01** |

The earlier records time runs started by hand, with Excel build 20527; this
one runs through the runner with build 20802, so I do not compare the times.

## ⏭️ Not covered by this run

- The Trust Center error path, not requested on the runner.
- Typing into a validated cell, and into an unlocked cell of a protected sheet, as a
  person does it; filtering, sorting and inserting rows; a click with the mouse on
  a navigation link, a button, a triangle or a command of the ribbon tab; a note
  opened by pointing at its header.
- The user-password path of the protection: the checks run without a password.
- `Dev_ExportModules`, and printing; other Excel versions, 32-bit Excel and other
  regional settings: this host uses the comma decimal separator only.
- Regulatory correctness and performance on large portfolios.
