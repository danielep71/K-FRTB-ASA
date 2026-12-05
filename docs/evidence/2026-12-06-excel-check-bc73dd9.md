# 🪟 Excel check — December 6, 2026, on `bc73dd9`

The tenth recorded session of K-FRTB-ASA in desktop Excel, and the first full run
on my interactive host since three changes: the header notes and the navigation
bars are written faster (#425), the synchronization stops when the workbook is
open in another Excel (#428), and the build makes a new workbook from the
template instead of opening it (#427). I ran the full unattended check
`tools\Check-FRTB-Excel.ps1` (#274) on my Windows host, through
`tools\Verify-FRTB-Branch.cmd`, on December 6, 2026, from 00:10 (UTC+01:00), and
it took 12 minutes 16 seconds. Every check passed: `RESULT=PASS`, 35 of 35, with
`RIBBON_TAB_SHOWN` not run by design (the tab on the screen and a click on each
command need a person).

| | |
| --- | --- |
| Candidate | `release/v0.3.0` at `bc73dd921c0e410093c671e0affc48f62ecfd9bb` |
| Template | `src/workbook/FRTB_Template.xlsx`, SHA-256 `8bfe0a2b052be4f9d664f6657dcfa2df02f9c39635542de4a3952e031d51e770` |
| Validator outcome | **PASS**: `tools/check_excel_evidence.py` on the recorded run, on the host |
| Operator | Daniele Penza |

On this host, the workbook builds from the template and from source, compiles,
passes its regression test (52 items) and its 17 acceptance checks with the
sheets and the structure protected, and round-trips: the exported modules equal
the source of the commit. The build keeps the ribbon part, its 43 controls, its 9
icons and its VBA project after Excel saves it, round-trips and synchronizes, and
the commands **Validate inputs**, **Export results** and **Go to** work when a
script calls them. The build also reports the Trust Center error, and the modules
synchronize into an existing workbook, also through the launchers. The
synchronization refuses a workbook that another Excel has open. The run is not
regulatory validation, and it says nothing about methodology (#29) or performance.

Like the [check of November 26](2026-11-26-excel-check-6777292.md), this record does
not list the digests of the bundle's logs: the bundle stays with me, because it
records the computer name and local paths.

## 🖥️ Host

The same host as the earlier runs: Excel 16.0, build 20527 as the check reports
it, comma decimal separator.

## 🚦 Recorded run

| Stage | Result |
| --- | --- |
| `build_development` | PASS, exit code 0 |
| `compile_development` | PASS, **Debug → Compile VBAProject** with no error |
| `regression` | PASS, through `-RunTests`: 52 items |
| `round_trip_development` | PASS: 13 modules, 0 differences, binding verified |
| `build_production` | PASS, exit code 0 |
| `compile_production` | PASS, **Debug → Compile VBAProject** with no error |
| `round_trip_production` | PASS: 9 modules, 0 differences, binding verified |

Both builds are new workbooks made from a copy of the template (#427), and the
round trips show their modules equal the source.

## ✅ Acceptance checks in Excel

`TEST_Acceptance.Test_RunAcceptanceInExcel_Silent`, in a copy of the development
workbook. The seconds are those of `ACCEPTANCE_SECONDS` in the check's log (#406),
next to those of the [check of `425b49a`](2026-12-04-excel-check-425b49a.md):

| Check | Result | Seconds | On `425b49a` |
| --- | --- | --- | --- |
| `SAMPLE_RUN` | PASS: total 3,877,792.81, 0 errors, 0 warnings | 1.8 | 2.4 |
| `FAILED_RUN` | PASS: `Results` C6 shows "Run failed (see the Log sheet): Invalid numeric parameter in [GIRR_RW] data row 1, column 2 (P_GIRR): blank" | 0.3 | 0.4 |
| `CLEAR_OUTPUTS` | PASS: headers in row 5 and the note in row 6 on `Results`, the `Out_*` sheets and `Log`; column A stays black | 0.8 | 0.8 |
| `NUMERIC_TEXT` | PASS: rejected as text `0,5`, `1.000,5`, `1,5`; accepted `0.5`, `-1.25e2` and the number 0.5 | 4.3 | 12.9 |
| `UNDEFINED_SUB_TYPES` | PASS: the nine rows are rejected with their messages, and the results are the sample's | 0.9 | 2.7 |
| `FROZEN_PANES` | PASS: 23 sheets frozen as in the template | 1.1 | 2.4 |
| `AUTOFILTERS` | PASS: five input sheets filtered as in the template; `In_Delta` filtered on GIRR shows its 10 GIRR rows only | 0.0 | 0.1 |
| `CONTROL_DESCRIPTIONS` | PASS: the Description column is 125.25 wide; its texts need 105.75 | 0.0 | 0.1 |
| `DISPLAYED_VALUES` | PASS: 28,199 cells on 23 sheets after a sample run; none shows `####` | 1.5 | 4.8 |
| `NO_DATES` | PASS: none of these cells holds a date | 1.0 | 2.8 |
| `SHEET_VIEW` | PASS: 23 sheets without gridlines, each with the tab color of its role | 1.3 | 3.4 |
| `DATA_VALIDATION` | PASS: 92 rules on the input and parameter sheets, as in the template, also after **Load sample data** and **Reset parameters** | 43.2 | 58.9 |
| `HEADER_NOTES` | PASS: 40 notes on the headers of the five input sheets, kept in place by **Load sample data** | 11.8 | 0.0 |
| `NAVIGATION` | PASS: 23 sheets, each with a marker and 22 links, all listed on `Home`; the buttons as set; the toggle hides and shows column A and the bar on all 23 sheets in 6.5 s | 9.7 | 11.6 |
| `KEY_HIGHLIGHTS` | PASS: 10 `Key \| Value` tables after **Reset parameters**: a key is plain, and the same key in the row below is red | 22.7 | 36.9 |
| `PROTECTION` | PASS: 23 sheets and the structure protected without a password; 8,596 unlocked cells, all in the input fill; protected for the interface only: a script writes to a header, the user interface cannot | 1.4 | 5.7 |
| `INVALID_ROW_VARIANT` | PASS: total 3,917,301.09, 22 errors and 1 warning, as the independent reference | 1.1 | 3.2 |

The checks take 103 seconds instead of 149. Since #425, `HEADER_NOTES` also runs
**Load sample data** and checks that the notes stay in place, which accounts for
its 11.8 seconds.

## 🎀 Ribbon stage (#353, #414)

| Check | Result |
| --- | --- |
| `BUILD_RIBBON` | PASS: exit code 0, regression 52 items; controls 43 of 43, icons 9 of 9, the relationship to the part and the VBA project present |
| `RIBBON_CALLBACKS` | PASS: the bar shown at open, hidden by the toggle and shown again; **Clear outputs** changed `Results` |
| `RIBBON_COMMANDS` | PASS: **Validate inputs** logged its end and left `Results` as it was; **Export results** wrote the file; **Go to** opened `P_COM` |
| `RIBBON_KEPT_BY_EXCEL` | PASS: after Excel opened and saved the workbook, controls 43 of 43, icons 9 of 9, the part and the VBA project still there |
| `RIBBON_ROUND_TRIP` | PASS: 13 modules, 0 differences, binding verified |
| `RIBBON_SYNC` | PASS: the modules synchronized into a copy; controls 43 of 43, icons 9 of 9, the part and the VBA project kept |
| `RIBBON_TAB_SHOWN` | NOT_RUN by design: the tab on the screen and a click on each command need a person ([ribbon](../ribbon.md)) |

## 🔁 Since the run on `425b49a`

[That run](2026-12-04-excel-check-425b49a.md) passed 35 of 35. The changes in
between:

- **Credit quality on `In_DRC` (#417):** its column is 18 wide instead of 14, so
  the filter arrow clears the header.
- **Export results (#419):** a text that looks like a number stays text in the
  exported file. `RIBBON_COMMANDS` runs the export.
- **Header notes and navigation bars (#425):** **Load sample data** keeps a note
  that has not changed instead of writing it again, and each bar's common
  properties are set once per sheet.
- **Synchronization (#428):** the script looks for the workbook's path among the
  running objects of the session before it starts Excel, because Excel
  16.0 build 20729 opens a local workbook without locking the file. On this host
  `SYNC_FAILURE` stopped with "The workbook is open in another Excel instance.
  Close it there and try again."
- **Build (#427):** the build makes a new workbook from a copy of the template
  instead of opening the copy, because Excel 16.0 build 20729 adds and changes
  shapes about four times more slowly in a workbook opened from a file.
- **Excel runner lock (#431):** the Excel check on the self-hosted runner takes
  the host's lock; a check run by hand, like this one, does not.
- Dependency updates of the tooling and the CI (#421 to #424, #430).

## 📸 Sheet pictures (#347, #363)

`SHEET_PICTURES` passed: 46 of 46 pictures, every sheet before and after a sample
run, with the sheets protected. The `PICTURES` of the sample run, of the failed run
and of the cleared outputs passed as well.

I compared the 23 pictures after the sample run with those of `425b49a`: 21 are
byte for byte the same, so a workbook made new from the template (#427) looks the
same as one opened from it. The other two differ as expected:
- **`In_DRC`:** **Credit quality** is wider and clears its filter arrow (#417):
  [In_DRC](../assets/screenshots/check-bc73dd9-in-drc.png).
- **`Results`:** only the time of the last run under the table differs.

The other pictures are those of the [check of `425b49a`](2026-12-04-excel-check-425b49a.md#-sheet-pictures-347-363).

## 🏗️ Builds and the Trust Center

| Check | Result |
| --- | --- |
| `BUILD_FROM_SOURCE` | PASS: `-FromSource -RunTests`, exit code 0 |
| `BUILD_TEMPLATE` | PASS: `-Template` saved a macro-free template, SHA-256 `ef02995502cb38a17eb9fca68cea719ab9e8e62c36c075f3b9a1b5ffcc5c8acf` |
| `TRUST_CENTER_ERROR` | PASS: with the VBA project access off, the build exits 1 with a message that names the setting; the access was restored to 1 |

The check compared the Excel-built template with the committed one using
`tools/compare_templates.py`. The differences are the ones the
[check of November 12](2026-11-12-excel-check-1badef1.md) explains, and they come
from the host that saved the file:
- the right margin column of each sheet is 11.53 wide in the committed template and
  9.00 in Excel's;
- the Boolean cells of `Control` and `In_Curvature` are a number with a TRUE/FALSE
  format in LibreOffice and a Boolean in Excel;
- the two square roots of 2 (`P_GIRR`!D28 and `P_FX`!D9) are stored with 15
  significant digits by LibreOffice and in full by Excel.

The comparison does not look at row heights, notes, data validation, conditional
formats, protection or the ribbon part.

## 🔄 Synchronization (#72, #386)

| Check | Result |
| --- | --- |
| `SYNC_PRODUCTION` | PASS: compiled; total 3,877,792.81 as expected; calculation mode kept |
| `SYNC_DEVELOPMENT` | PASS: compiled; total 3,877,792.81; regression 52 of 52; calculation mode kept |
| `SYNC_FOLDER` | PASS: `CORE_Config` replaced from a folder of downloaded modules |
| `SYNC_FAILURE` | PASS: the synchronization stops with exit code 1 while another Excel has the workbook open (#428), keeps its safety copy and leaves the workbook unchanged |
| `LAUNCHER_Sync-FRTB-VBA.cmd` | PASS, exit code 0 |
| `LAUNCHER_Sync-FRTB-VBA-Downloads.cmd` | PASS, exit code 0 |

## ⏱️ Where the twelve minutes go

From the times of `check.log`, in minutes and seconds, next to the full runs of
`6b10581` and `425b49a`:

| Stage | `6b10581` | `425b49a` | `bc73dd9` |
| --- | --- | --- | --- |
| Recorded run | 1:59 | 2:20 | 1:56 |
| Acceptance checks | 1:52 | 2:42 | 1:52 |
| Pictures of the runs | 0:15 | 0:27 | 0:23 |
| Sheet pictures | 0:51 | 1:28 | 1:36 |
| Build from source | 1:11 | 1:19 | 1:20 |
| Build of the template | 1:02 | 1:16 | 1:20 |
| Ribbon stage | 1:03 | 1:27 | 1:31 |
| Trust Center | 0:09 | 0:12 | 0:10 |
| Synchronization | 1:20 | 2:03 | 1:38 |
| Launchers | 0:29 | 0:38 | 0:30 |
| **Total** | **10:11** | **13:52** | **12:16** |

The run is about a minute and a half shorter than on `425b49a`. Most of the
gain is in the acceptance checks and the recorded run, where **Load sample
data** and the builds write the notes and the bars (#425, #427), and in the
synchronization. The other stages take about as long as before.

## ⏭️ Not covered by this run

- Typing into a validated cell, and into an unlocked cell of a protected sheet, as a
  person does it; filtering, sorting and inserting rows; a click on a navigation
  link, on a button, on a triangle or on a command of the ribbon tab; a note
  opened by pointing at its header.
- **Load sample data** and **Reset parameters** through their buttons, with the
  question they ask; the file name **Export results** proposes.
- The user-password path of the protection: the checks run without a password.
- The unlocking of an older workbook that the synchronization updated.
- `Dev_ExportModules`, and printing; other Excel versions, 32-bit Excel and other
  regional settings: this host uses the comma decimal separator only.
- Regulatory correctness and performance on large portfolios.
