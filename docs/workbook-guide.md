# 🗂️ Workbook Guide

[![Model: template plus source](https://img.shields.io/badge/model-template%20%2B%20source-0969da)](#source-of-truth)
[![Build: Excel COM](https://img.shields.io/badge/build-Excel%20COM-217346)](#building-the-workbook-windows-excel)
[![Layout: workbook frame](https://img.shields.io/badge/layout-workbook%20frame-1f3864)](#sheets)

This document is authoritative for **how the workbook is built, laid out and
used**. What it calculates is owned by the [methodology](methodology.md);
what the run reads from each input sheet and writes to each output, column
by column, by the [input and output contracts](contracts.md); what is
checked by the [validation record](validation.md).

## Numeric cells and numeric text

Use actual Excel numeric cells for amounts and parameters; values entered
with Excel's local decimal separator retain their numeric value. Text cells
have a locale-independent contract: optional sign, decimal point and optional
`E` exponent (for example `0.5`, `.5`, `-1.25e2`). The entire trimmed text
must match and fit a VBA Double. Commas, grouping, currency/type suffixes,
embedded whitespace, trailing junk and overflow are rejected rather than
partly converted. Thus text `0,5` is rejected on every host; a numeric cell
containing one half is supported on every host. A setting or a parameter
that is blank, not a number or otherwise against the rules of its table stops
the run, and the `Log` names the sheet, the table and the row, the key or the
list: the [contracts](contracts.md#settings-and-parameters) list every table
of `Control` and the `P_*` sheets with its columns, its keys and the rules
that stop the run (#48, #474). The run also stops on a table it cannot read
in one way only (#491): a switch that is neither blank nor a flag such as
`TRUE` or `FALSE`, a blank `REPORTING_CCY`, a key on two rows of a table of
risk weights, buckets or correlations, a `GIRR_RW`, a table of buckets or a
correlation matrix without rows, a vertex of `GIRR_TENORS` without a row in
`GIRR_RW`, a correlation matrix with fewer columns than it needs, an equity
bucket without a row in `EQ_GAMMA`, and `MIN_MATURITY` above `MAX_MATURITY`.
Before, such a table gave a result from a value it does not state, or stopped
the run with an error text that names no table.
Every run clears the output sheets first and again when it fails, so a
failed run shows "Run failed" on `Results` and leaves neither earlier nor
partial capital behind (#45). **Clear outputs** and a failed run keep the
column headers of every output sheet and put the note in the first data
row, as in a new workbook (#85).

Validation and conversion use the same parser. Blank/error optional values
still use the caller's explicit default; this does not relax required-key
validation. The runtime regression suite covers these contracts (#41).

<a id="source-of-truth"></a>

## 🧩 Source of truth

The exported VBA modules are the source of truth. The macro-free template
`src/workbook/FRTB_Template.xlsx` holds the sheets, styles, default
parameters, sample portfolio and expected results that `M_Setup.BuildWorkbook`
produces, without a VBA project, buttons or personal document properties.
The `.xlsm` workbook is a build output: it is not committed (`/dist/` is
ignored) and is built from the template plus the modules, following the
[template-based build](REPOSITORY_STRUCTURE.md#conditional-excelvba-policy).

The template is generated, never edited by hand: `python3
tools/build_template.py` rebuilds it headless in LibreOffice and normalizes
saved view/print settings and README guide borders through
`tools/template_presentation.py`, and
`tools/update_expected.py` rebuilds it whenever the expected values change.
`tests/test_template.py` fails when the committed template differs from a
fresh build of the modules, in values or layout, or carries VBA, controls or
personal properties.
`tools/Build-Workbook.ps1 -Template` produces the same template through Excel.

```text
src/
  modules/     VBA modules: engine (CORE_*, Option Private Module) and workbook macros (M_*)
  workbook/    macro-free template FRTB_Template.xlsx
tests/
  modules/     VBA test modules imported into development builds (TEST_*)
  *.py         independent reference, reconciliation and tooling tests
tools/         build and sync scripts with their launchers, template builder, LibreOffice runner, VBA lint, expected-value generator
docs/          methodology, workbook guide, validation, assets
```

| Module | Responsibility |
| --- | --- |
| `src/modules/CORE_Config` | Product name, sheet names, layout, palette, risk class codes, components, scenarios |
| `src/modules/CORE_Util` | Lookup in the parameter tables held in memory, conversions, lists, run log kept in memory |
| `src/modules/CORE_Params` | Control settings and `P_*` parameters, loaded from the tables the input layer read; risk weight and correlation accessors |
| `src/modules/CORE_SBM` | Delta, vega and curvature: validation, netting, bucket and cross-bucket aggregation |
| `src/modules/CORE_DRC` | Default risk charge for non-securitizations and for securitizations, outside and inside the ACTP |
| `src/modules/CORE_RRAO` | Residual risk add-on |
| `src/modules/CORE_Total` | Total requirement: `RunTotal` finds the binding scenario and applies the multiplier of the sensitivities-based method and the multiplier of the total |
| `src/modules/CORE_Input` | Input layer: `ReadInputRows` reads the rows of an input sheet into an array for a calculation module, and `ReadParameterTables` the tagged tables of `Control` and the `P_*` sheets |
| `src/modules/CORE_Output` | Output layer: `WriteLog` writes the lines of the run to `Log` when a run or a validation ends, `WriteSbmBucketOutput` and `WriteSbmRiskClassOutput` write `Out_Buckets` and `Out_RiskClass` after the sensitivities-based method is calculated, `WriteDrcOutput` writes `Out_DRC` after the DRC is calculated, `WriteDrcSecOutput` writes `Out_DRC_SEC` after the securitization DRC is calculated, and `WriteSummaryOutput` and `WriteResultsOutput` write `Out_Summary` and `Results` after the total is calculated |
| `src/modules/CORE_Sheet` | Sheet layer: sheet access, table formatting, output placeholders and the write windows that lift and restore the protection |
| `src/modules/CORE_CsvReader` | `ReadCsvFile`, `ReadCsvBytes`: read a CSV file of an input sheet as bytes and keep its records as text, with their lines and the findings of the [CSV import format](csv/CSV_CONTRACT.md); `CsvValue`, `CsvRecordLine`, `CsvFindingText` and the other `Csv*` functions return what was read |
| `src/modules/CORE_Staging` | `ImportCsvFile`, `StageCsvRead`: write the records `CORE_CsvReader` holds, as text, on the staging sheet of their kind, check them and put the sheet back on an error; `RefreshStagingStatus`, `StagingHasEdits`, `StagingFingerprint`, `StagedRowCount`, `ClearStaging`: the rows of a staging sheet against their last load (#526); `StagingRefusal`, `ValidateStagedRows`, `StagingValidationCurrent`: the validation of the staged rows against the format and the rules of the run (#527); `CommitRefusal`, `CommitPlanText`, `CommitStagedRows`: the commit of the validated rows (#528); `StagingCanValidate`, `StagingCanCommit`, `CsvTemplateText`, `WriteCsvTemplate`: the state of the import commands and the blank templates (#529) |
| `src/modules/CORE_CsvSchema` | The CSV import format for the reader, generated by `tools/build_csv_modules.py` from `docs/csv/contract.json` |
| `src/modules/M_Main` | `RunFRTB`, `RunFRTB_Silent`, `ClearOutputs`, `ClearInputs`, `ValidateInputs`, `ReadCsv_Silent`, `ImportCsv_Silent`, the six CSV import commands, `ValidateStaging`, `ValidateStaging_Silent`, `CommitStaging`, `CommitStaging_Silent`, `WriteCsvTemplateAsked`, `WriteCsvTemplate_Silent`, the ribbon callbacks and the button macros |
| `src/modules/M_Setup` | `BuildWorkbook`, `FinishWorkbook`, `AddNavigationBars`, `ResetParameters`, `RestoreParameters`, `LoadSampleData`, `ClearInputData` |
| `src/modules/M_Dev` | `Dev_ExportModules`: export the modules back to their folders |
| `tests/modules/TEST_Regression` | `Test_RunRegression`, `Test_RunRegression_Silent` |
| `tests/modules/TEST_Numeric` | `Test_NumericContracts_Silent`: numeric validation and conversion contracts |
| `tests/modules/TEST_Acceptance` | `Test_RunAcceptanceInExcel_Silent`, `Test_RunAcceptance_Silent`: the acceptance checks of the unattended check (#274) |
| `tests/modules/TEST_AcceptanceData` | The acceptance checks' data, generated by `tools/build_acceptance_data.py` |
| `tests/modules/TEST_Csv` | `Test_CsvReader_Silent`, `Test_CsvReader_Report`: read every case of the CSV import format and compare what `CORE_CsvReader` finds with what the reference reader found (#525) |
| `tests/modules/TEST_Staging` | `Test_Staging_Silent`, `Test_Staging_Report`: stage small CSV files and check every cell, the block above the table, the status, the refusal of an edit and the rollback (#526) |
| `tests/modules/TEST_CsvData` | The cases of `TEST_Csv`, generated by `tools/build_csv_modules.py` from `tests/csv/cases.json` and the reference reader |
| `tests/modules/TEST_Performance` | `Test_MeasureRunSizes`: times the run on 1, 15, 74 and 294 copies of the sample input rows, in desktop Excel by hand (#438) |

Each module opens with a banner (purpose, public surface, dependencies, state
ownership, error policy, compatibility); `tools/vba_lint.py` checks the banner,
the `CORE_`, `M_` and `TEST_` prefixes and `Option Private Module` in `CORE_`
modules.

<a id="building-the-workbook-windows-excel"></a>

## 🏗️ Building the workbook (Windows, Excel)

1. In Excel, enable **File > Options > Trust Center > Trust Center Settings >
   Macro Settings > Trust access to the VBA project object model**.
2. From the repository root:

   ```powershell
   powershell -ExecutionPolicy Bypass -File tools\Build-Workbook.ps1 -RunTests
   ```

   The script makes a new workbook from a copy of
   `src\workbook\FRTB_Template.xlsx` (in a workbook opened from a file, Excel
   adds the navigation bars about four times more slowly, #427), imports
   `src\modules` and `tests\modules`, runs `FinishWorkbook` (sheet buttons
   and reapplication of saved view settings) and `AddNavigationBars` (the bar
   of links on every sheet), the calculation and the regression test, and saves
   `dist\K-FRTB-ASA.xlsm`. `-FromSource` builds every sheet from the modules
   (`BuildWorkbook`) instead of the template; `-Production` leaves out the
   test modules; `-Template` saves a source-built, macro-free template as
   `dist\FRTB_Template.xlsx` for comparison with the committed one; `-Force`
   overwrites an existing file.

   Without a PowerShell prompt, double-click `tools\Build-Workbook.cmd`. It
   asks for a production or a development workbook, and whether to
   overwrite an existing `dist\K-FRTB-ASA.xlsm`. It then runs the same script,
   with `-Production` or with `-RunTests`.

   To update the checkout and build in one step, double-click
   `tools\Update-Workbook-ASA.cmd`, or run it with a branch as its argument.
   It asks for the branch (`main` by default), stops if tracked files have
   local changes, fetches `origin`, switches to the branch and pulls it
   fast-forward only. It then copies an existing `dist\K-FRTB-ASA.xlsm` to
   `dist\K-FRTB-ASA-before-<timestamp>.xlsm` and runs `Build-Workbook.ps1
   -RunTests -Force`. Close the workbook in Excel first.
3. Open the workbook and run **Debug → Compile VBAProject**.

Manual alternative: open a copy of `src\workbook\FRTB_Template.xlsx`, open
the VBA editor (Alt+F11), use **File > Import File** for every `.bas` file of
`src\modules` and `tests\modules`, run `FinishWorkbook` and `AddNavigationBars` (Alt+F8), then save
as `.xlsm`.

<a id="updating-an-existing-workbook"></a>

## 🔄 Updating an existing workbook

When only the VBA changed, update a workbook you already built instead of
building a new one. `tools\Sync-FRTB-VBA.ps1` replaces its standard modules
through Excel and, from the repository checkout, writes the code of the
workbook module from `src/document/ThisWorkbook.cls` (#596). It leaves the cells, parameters, inputs,
buttons, sheets and calculation settings as they are. It needs the same Trust Center setting as the build. Close the
workbook in Excel first.

* **From the repository checkout:** drag the `.xlsm` onto
  `tools\Sync-FRTB-VBA.cmd`, or pass its path. It asks which workbook you are
  updating, or takes the answer as a second argument (`P` or `D`):
  * **P**roduction imports `src\modules`;
  * **D**evelopment also imports `tests\modules`.
* **A fresh development workbook:** double-click `tools\Sync-FRTB-VBA.cmd`
  without a workbook. It builds one from the template, with the modules of
  `src\modules` and `tests\modules`, as `test-results\K-FRTB-ASA-Development.xlsm`,
  and replaces the one it built last. The folder is ignored by Git. Open it, run
  **Debug → Compile VBAProject**, then the regression test.
* **From a downloads folder:** drag the `.xlsm` onto
  `tools\Sync-FRTB-VBA-Downloads.cmd`. It asks for the folder, by default
  `%USERPROFILE%\Downloads`, and imports only the modules found there. The
  repository files are not changed.
  * Each file is identified by the single `Attribute VB_Name` it declares,
    never by its file name. When several files declare the same name, for
    example `CORE_SBM (1).bas`, the newest is taken.
  * A new module whose name starts with `CORE_`, `M_` or `TEST_` is listed
    separately.
  * The list is shown for confirmation before anything is imported. Any
    other module of the workbook stays as it is, and so does the workbook
    module: its code calls `M_Main`, so only a synchronization from the
    checkout writes it.
  * Line endings are converted to CRLF, so modules downloaded from GitHub's
    **Raw** view import correctly.

The script first saves a copy beside the workbook
(`<name>.pre-vba-sync.<time>.xlsm`). It removes the copy after a successful
save and keeps it when the synchronization fails. It stops without saving if
the sheet structure changes, and also if the workbook is open in another Excel
window. Close the workbook in Excel first. Recent Excel builds do not lock an
open workbook file, so the script finds an open workbook among the running
objects of your Windows session (#428). A production synchronization never removes the
test modules of a workbook; to drop them, build a new production workbook.

It exits with 0 on success, 1 on failure (the workbook is not saved) and 2
when canceled (the workbook is not changed).

From PowerShell, the same options are available without the prompts:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tools\Sync-FRTB-VBA.ps1 -WorkbookPath dist\K-FRTB-ASA.xlsm -Mode Development
powershell -NoProfile -ExecutionPolicy Bypass -File tools\Sync-FRTB-VBA.ps1 -WorkbookPath dist\K-FRTB-ASA.xlsm -SourceDir "$env:USERPROFILE\Downloads" -Force
```

`-NoBackup` skips the safety copy and `-Visible` shows Excel while it works.
After a synchronization, open the workbook and run **Debug → Compile
VBAProject**; in a development workbook, run the regression test as well.

A template change needs a new build: a synchronization changes the VBA
only, so a workbook built from an older template keeps that template's
sheets and parameters. `git diff --stat <old-commit> HEAD --
src/workbook/FRTB_Template.xlsx` shows whether the template changed.

<a id="sheets"></a>

## 🎨 Sheets

Every sheet but `Cover` carries the same frame: the product name in gold (`FFC000`) on
a black bar, the title in white on a blue bar (`265A99`), an italic grey
subtitle and tables from column C. Table headers are navy (`1F3864`) on
every sheet, and input cells are cream (`FFF2CC`); PASS and FAIL use green
(`E2EFDA`) and red (`FFC7CE`). Every cell is Aptos and vertically centered,
also after a run or **Clear outputs** rewrites an output sheet, and
gridlines are hidden. Input amounts show two decimals (`#,##0.00`) and
tenors and maturities in years one to three (`0.0##`). A wrapped
description row is as high as its lines need (#206). The palette is defined
once in `CORE_Config`.

The XLSX saves colored tabs, hidden gridlines and frozen panes before any
macro runs. Data rows are 20.1 points high and 10 pt, table headers are 30
points high, room for two lines, and 11 pt bold (#351, #346), and input tables use thin gray borders. The README uses dashed internal
separators. Display titles and column captions use readable words; engine
sheet names, parameter codes and column positions remain unchanged.
Initial output sheets show navy headers and a no-results message, without
invented calculation values. Printing uses A4 landscape, one page wide with
unlimited height, repeated heading rows and an Aptos page-number footer.
Output print areas remain automatic so later runs are not clipped to an
empty template's extent.

| Tab | Sheet | Content |
| --- | --- | --- |
| Navy | `Cover` | The first sheet, where the workbook opens: the name, the version and the scope, the state of the last run, links to start from and the entity and classification of the file ([cover](#cover)) |
| Navy | `Home` | What the workbook does, the steps of a run and every sheet with its role and a link |
| Navy | `README` | How to use and the input conventions; the last sheet |
| Gold | `Control` | Run settings (`[SETTINGS]`, [contract](contracts.md#control-settings-run-settings)) and the buttons Run FRTB-ASA, Clear outputs and Run regression test (development builds only: `-Production` leaves out `TEST_Regression`, and with it the button, #597) |
| Gold | `In_Delta`, `In_Vega`, `In_Curvature` | Sensitivity inputs: the [contracts](contracts.md#inputs) have the columns and the rules, the [methodology](methodology.md#-inputs) the risk factors |
| Gold | `In_DRC` | Default risk positions, one row per position of an obligor ([contract](contracts.md#in_drc-default-risk-positions)) |
| Gold | `In_DRC_SEC` | Securitization default risk positions, one row per position of a tranche or, in the ACTP, of an index, with the risk weight of the tranche ([contract](contracts.md#in_drc_sec-securitization-default-risk-positions)) |
| Gold | `In_RRAO` | Residual risk positions: a category of `RRAO_RW` on `P_RRAO` and a gross notional ([contract](contracts.md#in_rrao-residual-risk-positions)) |
| Purple | `Import_Delta`, `Import_Vega`, `Import_Curvature`, `Import_DRC`, `Import_DRC_SEC`, `Import_RRAO` | Staging sheets of the CSV import: the records of the file loaded last, as text, under a block with the file, the time, the count, the status and the fingerprint of the load; a run does not read them ([format](csv/CSV_CONTRACT.md#staging)); `ValidateStaging` checks them and marks the cells of its findings ([validation](csv/CSV_CONTRACT.md#validation)); `CommitStaging` copies validated rows to the input sheets ([commit](csv/CSV_CONTRACT.md#commit)) |
| Gold | `P_General`, `P_GIRR`, `P_CSR`, `P_CSR_SEC`, `P_EQ`, `P_COM`, `P_FX`, `P_DRC`, `P_RRAO` | Regulatory parameters in tagged tables (`[TAG]` heading, header row, data rows), with CRR article references; the [contracts](contracts.md#settings-and-parameters) have the columns, the keys and the rules of each table |
| Blue | `Results` | Capital by risk class, component and scenario; the binding correlation scenario, SBM, DRC, the RRAO before and after the multipliers of its categories, and the total; the run note, and a note when scenarios tie (#138) |
| Blue | `Out_Summary` | Key/value results used by tests, `PARAMETERS`: whether the settings and parameters of the run are the delivered values, `RESULT_STATUS` and `REJECTED_ROWS`: whether the run left input rows out ([incomplete results](#incomplete-results)), and `COM_SPOT_TENOR` and `OFFSHORE_CCY_MAP`: the treatments the run used (#669) |
| Blue | `Out_RiskClass` | Capital per risk class, component and scenario |
| Blue | `Out_Buckets` | The aggregation of each bucket |
| Blue | `Out_DRC` | Net long and short per obligor; hedge benefit ratio and requirement per bucket |
| Blue | `Out_DRC_SEC` | Net long and short per securitization tranche, its weight and its cap; hedge benefit ratio and requirement per bucket outside the ACTP and per index in it |
| Blue | `Log` | Every rejected input row with the reason, warnings and run status |
| Green | `Test_Expected` | Expected sample results, actual values and PASS/FAIL per item, with the area, description, source and source status of each |
| Hidden | `Delivered` | A copy of `[SETTINGS]` and of every parameter table as delivered, under the same tags, which the build writes and each run compares with ([delivered parameters](#delivered-parameters)); protected, and not listed on `Home` |

The [input and output contracts](contracts.md) name every column of the
input and output sheets, the rows of `Results` and `Out_Summary`, which rows
of an input sheet the run reads, and the rule, the code and the message of
every row it rejects. Invalid rows are skipped and logged on `Log`; check the
error count on `Results` after every run.

`Log` has eight columns, `Level`, `Source`, `Message`, `Row`, `Reference`,
`Code`, `Field` and `Origin`, as the findings of the reference template
(#346). Its [contract](contracts.md#log-log) says what each column holds and
when it is blank, and the [list of codes](contracts.md#log-codes) names every
rule. `ERROR` is red and `WARN` amber in the `Level` column. A code is stable
across versions, for example `SBM-GIRR-TENOR` or `DRC-SENIORITY-UNKNOWN`, and
the messages and the `Source` text are the same as before the codes, so a
filter on them keeps working. `Results` does
not say whether its figures still match the inputs: edit an input, then run
again. A line that said so would need a worksheet event or a fingerprint of
every input cell, which a changed value of the same sum would defeat, and I
decided against both (#350).

A key that repeats in the first column of a `Key | Value` table, which the run
ignores with a warning, is highlighted in red where it is typed or pasted, also in
the row directly below the table, which the run reads too. The
rule is conditional formatting on the eleven tables that `CORE_Params` reads that
way (`SETTINGS`, `CORR_SCENARIOS`, `VEGA`, `VERTICES`, `AGGREGATION`, `GIRR_PARAMS`,
`CSR_PARAMS`, `EQ_PARAMS`, `COM_PARAMS`, `FX_PARAMS` and `DRC_PARAMS`). The keys
are locked on a protected sheet, so a repeat appears only after the sheet is
unprotected or a block is pasted over it. `tools/key_highlights.py` writes the
rules into the template and `M_Setup` applies them when Excel builds or resets
a sheet, with the formula in the language of the Excel that runs it; a workbook
built with `-FromSource` gets them from `M_Setup`. The Excel check
`KEY_HIGHLIGHTS` types a repeat into every table after **Reset parameters** and
checks that it turns red.
<a id="cover"></a>

### 🏁 Cover

`Cover` is the first sheet and the one the workbook opens on (#611). It has
no navigation bar, no row and column headings and no buttons, and it prints
on one A4 page, landscape. Its text sits on the left, in a grid of narrow
columns and low rows; a mosaic fills the right. It shows:

* the product name, the version, a subtitle and the scope of the workbook;
* after a run that rejected input rows, a warning in red:
  `⚠ INCOMPLETE RESULTS - N input rows have been rejected. Capital
  requirements may be understated. Review the Log sheet before using these
  results.` ([incomplete results](#incomplete-results));
* under **STATUS**, the reporting currency, the state of the outputs
  (`Current: the outputs match the workbook`, `Out of date: run again` or
  `No run yet`), the time of the last run, the total capital requirement, the
  errors and warnings of the run and whether the parameters are the delivered
  ones. These are formulas on `Control` and `Out_Summary`, so they follow every
  run and every **Clear outputs** without a macro. The state is that of
  `Out_Summary`, which opening the workbook and showing `Cover` check again
  ([the state of the outputs](#the-state-of-the-outputs)); the time is `LAST_RUN` of
  `Out_Summary` ([contract](contracts.md#out_summary-calculation-summary));
* under **START HERE**, links to `Home`, `Results`, `Out_Summary` and `README`;
* a notice, `Macros are disabled: open the file again and click Enable
  Content.`, in a file opened without macros. A workbook name,
  `FRTB_MacrosEnabled`, is `FALSE` in every saved file; the workbook module
  sets it to `TRUE` when the file opens with macros, back to `FALSE` before a
  save and to `TRUE` after it, and keeps the `Saved` flag as it was, so the
  notice never makes the file ask to be saved;
* under the links and the notice, the entity and the classification of the
  file, in view without scrolling (#670), from the table `[IDENTITY]` of `Control` (`ENTITY` and `CLASSIFICATION`, blank as
  delivered). The run does not read that table; **Reset parameters** keeps it.

The mosaic on the right is fixed: tiles of steel blue, darker to the right,
that fade to white at the edges. A seed gives the same cells in every build,
and `tools/cover_mosaic.py` holds the same values for the tests. The mosaic
uses 23 colors: LibreOffice, which saves the template, merges the colors of a
workbook that uses more than its palette holds, those of the other sheets
included. A workbook
updated with `tools\Sync-FRTB-VBA.ps1` has no `Cover` until it is built again,
and opens on `Home`.

### 📝 Header notes

Each column header of the six input sheets carries a note, shown when the
pointer rests on the header, that says what the column holds and which values
the run accepts: the risk classes, buckets, qualifiers, sub-types and vertices,
the definition of each amount and the CRR article it follows
(#346). `M_Setup.InputNotes` holds the texts and `BuildInputSheet` writes them,
so **Load sample data** writes them again; a protected sheet is opened for the
notes and protected again. LibreOffice saves notes without their boxes, so
`tools/template_presentation.py` writes a box for each note into the template.
The Excel check `HEADER_NOTES` reads every note after **Load sample data**. The
README sheet keeps the same conventions in one place. The `Status` label of
each staging sheet carries one more note, which says what each status means
([CSV import](#-csv-import), #529).

### 🧭 Navigation

The workbook opens on `Cover` ([cover](#cover)); `Home` lists every sheet once with its role and a
link to it. On every sheet but `Cover`, column A (18 wide, black) holds a bar of dark
entries. START, with Cover and Home, sits at the top, in the rows that stay in view when you
scroll; below them come INPUTS, CSV IMPORT, PARAMETERS, OUTPUTS and TESTS & REFERENCE.
Excel cannot fix a shape to the window, and a shape across the line of the frozen
rows would be cut in two when the sheet scrolls, so these sections start below the
frozen rows of the sheet that keeps the most in view (a staging sheet, eleven rows),
at the same height on every sheet: the bar does not move when you change sheet
(`M_Setup.FirstScrollingRow`, #674). A
grey triangle at the left of B1 hides the bar (it points left) and, with the bar
hidden, shows it again (it points right); the **Navigation bar** button of the
ribbon does the same. A strip at the left of each entry has the color of the
sheet's tab; the current sheet is the blue entry with white bold text and an
amber strip, and the others are links. An entry is `262626` with `D9D9D9` Aptos
9 pt text, a section label is amber 7 pt bold and a strip is 2.25 pt wide. The
bar is made of shapes,
which the macro-free template cannot hold: `tools/Build-Workbook.ps1` adds it
through `M_Setup.AddNavigationBars` after `FinishWorkbook`, and the template
save drops it. The macro adds the shapes of each sheet's bar one by one and then
sets the lines, fills, margins and fonts of all its headings and of all its
entries in one call each, not one per shape (#425). A workbook you update with
`tools\Sync-FRTB-VBA.ps1` keeps its bar, and one built before the bar existed
has none until you run
`AddNavigationBars`. The unattended Excel check `NAVIGATION` reads the markers,
the links and the list on `Home` back in Excel.

The command buttons follow the same pattern, in the title bar of the sheet they
act on, right-aligned to the bar; on a sheet whose bar is wider than a laptop
screen the row ends 720 points from the left edge instead, so it is in view
without scrolling (#670). Each is a rounded rectangle with its macro assigned, named `btn_` and
the macro, in Aptos 11 pt bold: navy with white text for **Run FRTB-ASA**, light
blue with navy text for the others. It moves with its cells, so it follows the
navigation bar when you hide it. They are **Run FRTB-ASA**, **Clear outputs** and **Run
regression test** on `Control`; **Run FRTB-ASA** and **Clear outputs** on
`Results`; **Clear outputs** on `Out_Summary`, `Out_RiskClass`, `Out_Buckets`,
`Out_DRC`, `Out_DRC_SEC` and `Log`; **Run regression test** on `Test_Expected`, it
and the one of `Control` in the development workbook only (#597);
**Import Delta file** (and so on for each kind), **Validate staging**,
**Commit import** and **Clear import** on each staging sheet ([CSV import](#-csv-import)). `Load sample
data`, `Clear inputs`, `Clear portfolio data` and `Reset parameters` have no
button, because each overwrites or deletes what you typed; run them from the ribbon tab or the macro list. `NAVIGATION` also counts the buttons of
every sheet and toggles the bar to read where they sit.

A click shows the button pressed before its macro starts (#436): the button, or
the triangle, moves 1.5 pt (two pixels) down and right and takes a darker fill
(a lighter one if its fill is dark) for about a tenth of a second, then goes
back to its place and color before the operation runs, so the press never
delays the work or stays drawn if the macro fails. A second click while a
button is shown pressed does nothing. The message at the end of
**Run FRTB-ASA** and **Run regression test** opens between a quarter of a second
and a second and a quarter after the macro has returned, so the button behind it is already back in place; closing the workbook before it opens cancels it. The unattended check runs
three acceptance checks on them: `BUTTONS` reads the macro and the place of
every button and triangle, `BUTTON_CLICKS` runs the macro of each one as its
click does, in silent mode, and reads what it changed, and `PRESS_FEEDBACK`
presses each one and reads the move, the color and their reversal.

### 🎀 Ribbon tab

Every workbook has an **FRTB-ASA** tab: the template carries it and
`tools\Build-Workbook.ps1` adds it to every file it saves (#346). Its groups:
**Run** (**Run FRTB-ASA**, **Validate inputs**, which lists the findings on
`Log` without calculating, and **Clear outputs**); **Data** (**Load sample
data**, **Clear inputs**, which deletes every row of the six input sheets and
empties the outputs, **Clear portfolio data**, which also empties the `Import_`
sheets and the comparison on `Test_Expected`
([portfolio data in the workbook](#portfolio-data-in-the-workbook)), and
**Reset parameters**, each after a confirmation); **Results**
(**Export results**, a new macro-free workbook with `Results`, the `Out_*`
sheets and `Log` next to this one, after a question when the outputs are
[out of date](#the-state-of-the-outputs)); **Test** (**Run regression test**, shown only
in the development workbook, #597); and
**CSV import** (an **Import CSV** menu with one entry per file, **Validate
staging**, **Commit import**, **Clear CSV import** and a **CSV templates** menu,
[CSV import](#-csv-import)); **View** (the navigation bar toggle and a **Go to**
menu of every sheet, `Cover` first). Each command has a screen tip, and the commands are
disabled while a run is busy; **Validate staging**, **Commit import** and
**Clear CSV import** also wait for the status of the staging sheets.
The sheet buttons stay, so the workbook works where a policy removes custom UI.
[The contract](ribbon.md) lists every control, callback and state, and
`tests/test_ribbon.py` checks that the part, the contract, the template and
`M_Main` agree.

### ✅ Data validation

The template carries data validation rules (#348) that check what you type
into a cell. The run's own validation stays the authority: a pasted value
bypasses a rule, and the run rejects the same rows with the same messages
whatever the rules say.

| Cells | Rule |
| --- | --- |
| `Control` settings | The [contract of `[SETTINGS]`](contracts.md#control-settings-run-settings) says, in its column `Cell rule`, whether the cell of a setting refuses another value or only warns, and, in `Accepts`, what the run reads. The switches have a drop-down of `TRUE` and `FALSE` and accept a blank, and `COM_SPOT_TENOR` a drop-down of `CRR` and `MAR`; the reporting currency warns unless the text has three letters; the multiplier of the total must be a number greater than zero |
| `In_*` columns | The [contract](contracts.md#inputs) of each input sheet says, in its column `Cell rule`, which columns have a rule and whether it refuses another value or only warns, and, in `Accepts`, the values. The rules differ from the run only as described below |
| `P_*` numeric cells | Numbers only. A risk weight below zero and a correlation outside -1 to 1 only warn in the cell. What the run does with each table is in the [contracts](contracts.md#settings-and-parameters) |

A cell rule is narrower or wider than the run in these places:

- The bucket rule of `In_Delta`, `In_Vega` and `In_Curvature` takes any
  three-letter text for `GIRR` and `FX`, and for `CSR_NS`, `CSR_SEC_NCTP`, `CSR_SEC_CTP`, `EQ` and `COM` any
  number of 1 or more or a text label of the class on its parameter sheet. A
  number that is not a bucket of the class passes the rule, and the run
  rejects the row. A bucket number must be typed as a number, not as text.
  A `GIRR` or `FX` bucket must also be a currency of `CURRENCIES` on
  `P_General` (#532): a three-letter text outside the table passes the rule,
  and the run rejects the row. Add a code that ISO 4217 does not assign as a
  row of the table; the reporting currency and the currencies of the GIRR and FX
  parameter tables must be in it too, or the run stops. A code of your systems
  that stands for a currency, such as the offshore `CNH`, or that is a precious
  metal, such as `XAU`, goes to `CURRENCY_MAP` on `P_General` instead: the run
  reads `CNH` as `CNY` and skips a GIRR or FX row of a metal, which belongs to
  commodity bucket 7 (#640, [methodology](methodology.md)). With
  `OFFSHORE_CCY_MAP` = `FALSE` on `Control` it reads `CNH` as a currency of its
  own, which `CURRENCIES` must then list; the metals are skipped either way
  (#669).
- Text lists are case-sensitive in Excel while the run ignores case.
- A value of the `In_DRC` bucket, credit quality and seniority, of the
  `In_DRC_SEC` bucket and credit quality and of the `In_RRAO` category that
  is not yet a key of its table on `P_DRC` or `P_RRAO` only warns, so you
  can add the key to the table afterwards. An `In_DRC_SEC` bucket of the
  ACTP names its index, so the rule accepts any text on a `CTP` row.
- The `ID`, `Qualifier`, `Obligor` and `Comment` columns have no rule: the
  run does not read the ID and the comment, and it reports a blank qualifier
  or obligor itself, as well as a GIRR cross-currency basis whose qualifier
  is not a currency of `GIRR_XCCY_BASES` on `P_GIRR` or is the currency of
  its own bucket.
- A commodity tenor of 0 passes the rule: the run moves it to the vertex
  `SPOT_VERTEX` names and logs a warning, or keeps it at 0 when
  `COM_SPOT_TENOR` on `Control` is `MAR` (#669).

`tools/input_validation.py` defines the rules once. `tools/build_template.py`
writes them into the template after the headless build, and
`tests/test_input_validation.py` pins them, evaluates their formulas in
LibreOffice and compares their vocabularies with what the run accepts;
`tests/test_contracts.py` compares the rule of every input column with its
contract. The
unattended Excel check `DATA_VALIDATION` reads every rule back in Excel. A
workbook built with `-FromSource` has no rules, because it is not made from
the template: build from the template for the workbook you use. **Load sample
data** and **Reset parameters** rewrite their sheets but keep the rules. The rules
reference cells directly, so the workbook defines no names for them, and the
engine keeps reading the tagged tables.

### 🔒 Protection

The sheets and the workbook structure are protected **without a password**
(#349), so that a header, a tag, an output or a sheet name is not overwritten
or changed by accident. It is not a security control: anyone can remove it.

| What | Protection |
| --- | --- |
| Cells in the input fill (cream) | Unlocked on every sheet: the `Control` settings, the six input sheets and the values of the `P_*` sheets |
| Input sheets below the input fill | Unlocked in the table columns down to the last row of the sheet, so a portfolio longer than the 200 pre-formatted rows can be typed or pasted; those rows have no fill and no data validation, and the run reads them all (#517) |
| Headers, tags, outputs, `Log`, `Test_Expected`, `Cover`, `Home` and `README` | Locked |
| `Delivered` | Every cell locked, and the sheet hidden: only the build writes it |
| `In_*` sheets | Also allow inserted rows, sorting and the autofilter |
| `Import_*` sheets | Every column of the table, `CSV line` included, is unlocked from the first staged row down, so a sort moves whole records; the block above the table and the header are locked; inserted rows, sorting and the autofilter are allowed (#526, #541). A sort or a changed line number is an edit |
| Workbook structure | Locked: a sheet cannot be added, deleted, renamed or moved |

To change something locked, use **Review > Unprotect Sheet** or **Protect
Workbook**; no password is asked. In Excel the sheets are protected **for the
interface only**: you cannot change a locked cell, and a command can. The
first command of a session (**Run FRTB-ASA**, **Clear outputs**, **Run
regression test**, **Load sample data**, **Reset parameters**, the build, the
sync, the navigation toggle) protects each sheet that way, which takes a
moment because Excel does not save the option in the file; after that a
command opens only the workbook structure for the time it writes, and the
toggle of the bar takes a fraction of a second. A workbook opens protected as
before, also when a command failed, so a protected workbook runs without
unprotecting anything. A host that does not keep the option (the LibreOffice
runs of the tests) unprotects the sheets for each command and protects them
again. A workbook made before the protection, or updated by the sync,
has every cell locked: its first command unlocks the cells in the input fill
on `Control`, the input sheets and the `P_*` sheets and then protects it. If you protect a sheet or the workbook with a
password of your own, a command stops with a message that names the sheets:
remove the password and run again.

The committed template carries the protection: `M_Setup` and `CORE_Sheet`
apply it, `tools/template_presentation.py` writes what the headless build
cannot (the actions of the input sheets and the locked structure), and
`tests/test_template.py` asserts the locked and unlocked cells. A workbook
built with `-FromSource` gets it from the same code. The unattended Excel check
`PROTECTION` reads it back in Excel and tries a write to a header and to an
input cell; typing and filtering by a person are not part of a run.

## ▶️ Running

* **Run FRTB-ASA** (`RunFRTB`) recalculates everything and rewrites the output
  sheets and the log.
* **Run regression test** (`Test_RunRegression`) compares the last run with
  `Test_Expected`. It is meaningful only with the sample data and default
  parameters and settings: run `LoadSampleData` and `RunFRTB` first. It is in
  the development workbook only. A production workbook has no test modules:
  its build adds no **Run regression test** button, its ribbon hides the
  **Test** group, and the command, if reached, says so instead of raising a
  Visual Basic error. There, compare the outputs with `Test_Expected` by eye
  (`M_Main.RegressionTestAvailable`, #597).
* `ResetParameters` rewrites the `P_*` sheets and the settings of `Control` with the
  delivered values ([restore](#restore-the-delivered-values)).

<a id="incomplete-results"></a>

### Incomplete results

A run never stops on a bad input row: it logs the row as `ERROR` on `Log` and
leaves it out. Its exposure is then missing from the capital requirement, so
the run counts the rows it left out (#640):

* each row that a loader skips, with an `ERROR` ending in `row skipped`, on
  the sensitivity sheets, `In_DRC`, `In_DRC_SEC` and `In_RRAO`;
* each position of an obligor, or of a securitization, whose positions sit in
  several buckets (`DRC-OBLIGOR-SPLIT`, `DRC-SEC-GROUP-SPLIT`): the run drops
  all of them.

`Out_Summary` gives the count as `REJECTED_ROWS` and `RESULT_STATUS` as
`INCOMPLETE` when it is above zero, `COMPLETE` otherwise
([contract](contracts.md#out_summary-calculation-summary)). On an incomplete
run, `Cover` and `Results` (row 4, above the table) show the warning in red,
the figures stay visible, and the message at the end of **Run FRTB-ASA** opens
with the same warning. Both warnings are formulas on `Out_Summary`, so
**Clear outputs** removes them. A warning on `Log` (`WARN`) does not make the
results incomplete: the row is kept.

<a id="delivered-parameters"></a>

### Delivered parameters

Every regulatory value is a cell that can be edited, so a run can leave the
delivered CRR3 values without any sign in its results. The build therefore
keeps a copy of `[SETTINGS]` and of every parameter table on the hidden,
protected sheet `Delivered`, and every run and every **Validate inputs**
compares the tables with that copy once the parameters are loaded (#534):

* each row whose values differ gives one `WARN` line on `Log`,
  `PARAM-MODIFIED`, with the key, each column that differs, its value and the
  delivered value, for example
  `[SETTINGS] row MARKET_RISK_MULTIPLIER: Value is 1.5 (delivered 1)`;
* a row whose key the delivered table does not have gives `PARAM-ADDED`, and a
  delivered row that is missing gives `PARAM-REMOVED`;
* the columns of a correlation matrix follow the order of its rows, so a row of
  a matrix at another position than delivered differs too, even with the same
  values: its warning starts with `position is 1 (delivered 2)`;
* only the columns the run reads are compared: descriptions and references are
  not. Numbers are compared by value, flags by their meaning (`yes` is `TRUE`)
  and texts in upper case without the spaces around them;
* `REPORTING_CCY` is a choice of the run, not a parameter, and is not compared.

`PARAMETERS` on `Out_Summary` is `AS DELIVERED`, `MODIFIED` or `NOT
COMPARED`. A modified profile is a legitimate use: the warnings do not stop
the run. A workbook without the sheet, such as one built before #534 and
updated by the sync, runs with one `PARAM-DELIVERED-MISSING` warning and
`NOT COMPARED`; a new build adds the sheet. `ResetParameters` writes the
delivered values again and leaves `Delivered` as it is.

<a id="the-state-of-the-outputs"></a>

### The state of the outputs

A run writes its results once; an input row, a setting or a parameter changed
after it leaves them as they were. `Results` (I1) and `Out_Summary` (E1)
therefore show the state of the outputs (#596):

* `Outputs: CURRENT` after a run that reaches the end, while the workbook
  still holds what that run read;
* `Outputs: OUT OF DATE` once a row of the six input sheets, a setting or a
  parameter differs from that run. Only what the run reads counts: the
  descriptions and references of the tables do not, and a change undone is
  current again;
* `Outputs: NONE` in a new workbook, after **Clear outputs**, **Clear inputs**,
  **Clear portfolio data** or a run that stops.

A run keeps a fingerprint of what it read in a hidden cell, D1 of `Results`.
**Validate inputs**, **Load sample data**, **Reset parameters** and **Export
results** compare it with the workbook and update the state, and so does
showing `Results`, `Out_Summary` or `Cover`, and opening the workbook: the workbook module (`ThisWorkbook`) runs
`M_Main.OutputSheetShown` when a sheet is activated and `M_Main.WorkbookOpened` when the workbook opens, so a change typed in a
cell is seen when you go to the outputs or to the cover, not on every edit. **Export results** asks before
it exports outputs that are out of date, with **No** as the default button. A
workbook run before #596 has no fingerprint: its outputs show
`OUT OF DATE` until the next run (`M_Main.OutputsState`,
`M_Main.RefreshOutputsState`).

<a id="restore-the-delivered-values"></a>

### Restore the delivered values

**Reset parameters** asks first, with **Cancel** as the default button, and
names what it rewrites (#598). It then writes the nine `P_*` sheets and the
`[SETTINGS]` table of `Control` as the build writes them, so a row that was
deleted or added comes back as delivered, and a run after it reports
`PARAMETERS` = `AS DELIVERED`:

* the switches, the multiplier and the two treatments of `[SETTINGS]` go
  back to their delivered values;
* `[CURRENCIES]` is a parameter table of `P_General` and goes back to the
  delivered list;
* `REPORTING_CCY` is a choice of the run, not a parameter, so it stays. When
  the delivered `[CURRENCIES]` does not list it, for example a currency that
  was added to the table, it goes back to `EUR` and a message says so; a
  blank one is `EUR` too.

The buttons and the validation rules of `Control` stay, and so do the entity
and the classification of `[IDENTITY]`, which `Cover` shows. `M_Setup.RestoreParameters`
does the work and returns the message, which **Reset parameters**
(`M_Main.ResetParametersAsked`) shows; `M_Setup.ResetParameters` runs it
without a message, for the macro list and the Excel check.

## 📥 CSV import

A portfolio can come from CSV files instead of being typed or pasted: one file
per input sheet, with a semicolon between the fields, in the
[CSV import format](csv/CSV_CONTRACT.md). Start from the blank template of a
kind, the **CSV templates** menu of the ribbon or `docs/csv/templates`, or from
the sample portfolio as files, `docs/csv/examples`. A long-format export, one
row per instrument and risk factor, is converted into these files first
([long-format files](csv/LONG_FORMAT.md)). The rows reach an input
sheet in three steps, each on the ribbon (**CSV import** group) and as a button
on every staging sheet:

1. **Import**: **Import CSV** on the ribbon, then the kind, or **Import Delta
   file** (and so on) on its `Import_` sheet. The file is read, its records are
   written as text on the staging sheet of its kind, and the first ten findings
   of the file are shown. A file with a structural finding, such as a missing
   column, is not loaded. Correct a value on the staging sheet or in the file
   and import it again; rows you changed on the sheet are replaced only after a
   confirmation.
2. **Validate staging**: checks the rows of every staging sheet against the
   format and the rules of the run, with the parameters of the workbook, writes
   every finding to `Log` and marks the cells it names. Nothing reaches an input
   sheet.
3. **Commit import**: after a confirmation that names each input sheet and what
   happens to it, replaces the rows of the input sheets of the staged kinds
   with the validated rows, all or nothing, and clears the outputs. An input
   sheet whose staging sheet is empty stays as it is. Then **Run FRTB-ASA**.

To drop a staged file, click **Clear import** on its staging sheet: after a
confirmation, with **Cancel** as the default button, it deletes the rows of
that sheet, empties its file name, time, count and fingerprints and sets its
status back to `EMPTY`; the other staging sheets stay as they are. **Clear CSV
import** on the ribbon does the same for the six staging sheets at once (#671).
Neither touches the input sheets, the outputs, `Log`, the settings or the
parameters: rows already committed stay on the input sheets.

The status in `D8` of each staging sheet, which a note on its `Status` label
explains, says where it stands:

| Status | Meaning | Next step |
| --- | --- | --- |
| `EMPTY` | No row | Import a file |
| `LOADED` | The rows of the file loaded last | Validate staging |
| `EDITED` | The rows changed since the load | Validate staging, or import again |
| `VALID` | The last validation found no error | Commit import |
| `INVALID` | The last validation found errors, listed on `Log` | Correct them, then validate again |
| `OUT OF DATE` | The rows changed since the validation | Validate staging |
| `COMMITTED` | The rows are on the input sheet | Run FRTB-ASA |

**Validate staging** and **Clear CSV import** are enabled when a staging sheet
is not `EMPTY`, and
**Commit import** when one staging sheet is `VALID` and every other one is
`EMPTY`, `VALID` or without rows, such as a sheet of a file with a header only
(#579). The
workbook has no event code, so a status changes when a command runs, not when
you type: after an edit, **Commit import** stays enabled until you click it,
and the commit then finds the change and asks for a new validation. The sheet
buttons are always there; they refuse with a message when their step cannot
run.

<a id="portfolio-data-in-the-workbook"></a>

## 🔐 Portfolio data in the workbook

A workbook with a bank's own portfolio holds confidential data: positions,
sensitivities, issuers, obligors and the capital requirement they give. The
workbook makes no network call and sends nothing anywhere; the data stays in
the file and in the files it writes. These are the places that can hold it:

| Where | What it holds | Emptied by |
| --- | --- | --- |
| `In_Delta`, `In_Vega`, `In_Curvature`, `In_DRC`, `In_DRC_SEC`, `In_RRAO` | The rows of the portfolio, typed, pasted or committed | **Clear inputs**, **Clear portfolio data** |
| `Import_*` sheets | The staged rows of a CSV file and, in the block above them, the name of the file (without its folder), the time of the load, the count of rows and the fingerprints | **Clear portfolio data** |
| `Results`, `Out_Summary`, `Out_RiskClass`, `Out_Buckets` | The capital requirement and its parts, by risk class and bucket; D1 of `Results` keeps the fingerprint of what the run read, a hash from which the rows cannot be read back | **Clear outputs**, **Clear inputs**, **Clear portfolio data** |
| `Cover` | Formulas that show the total, the counts and the time of the last run from `Out_Summary`, and the entity and the classification typed in `[IDENTITY]` of `Control` | The total and the counts with the outputs; the entity and the classification only by hand |
| `Out_DRC`, `Out_DRC_SEC` | The default risk by obligor, and by portfolio, pool and tranche | the same |
| `Log` | The findings of a run or a validation, with the sheet and row they name and, for many, the value they found | the same |
| `Test_Expected` | In the development workbook, the `Actual`, `AbsDiff` and `Status` of the last **Run regression test**, which are results of the portfolio in the workbook when it was not the sample | **Clear portfolio data** |
| An export of the results | `K-FRTB-ASA results YYYY-MM-DD HHMMSS.xlsx`, written next to the workbook by **Export results**, with `Results`, the `Out_*` sheets and `Log`, D1 included | Delete the file |
| The CSV files | The files that **Import CSV** read; the workbook only reads them | Delete the files |

`Control` and the `P_*` sheets hold the settings and the parameters, not rows
of the portfolio; a multiplier or a parameter set by the bank may still be
something it does not share. **Reset parameters** writes them as delivered
([restore the delivered values](#restore-the-delivered-values)). Excel keeps
its own traces outside the workbook, such as AutoRecover copies, the list of
recent files and the properties of the file (**File > Info**); they are
Excel's, not the workbook's.

**Clear portfolio data** (`M_Main.ClearPortfolioDataAsked`, #599) asks first,
with **Cancel** as the default button, and then empties every place of the
table that is inside the workbook: the input sheets as **Clear inputs** does,
every `Import_` sheet with its block, which goes back to `EMPTY`, a CSV file
still read in memory, the comparison on `Test_Expected`, and the outputs and
`Log` as **Clear outputs** does. The settings and the parameters stay. It
cannot be undone, so to pass on a workbook without its data:

1. Save the workbook.
2. Make the copy to pass on with **File > Save As** under a new name.
3. In the copy, run **Clear portfolio data**, and **Reset parameters** too if
   the parameters should go back to the delivered ones.
4. Save the copy, and pass on only that file: not an export of the results nor
   a CSV file.

The same applies to a workbook attached to an issue or a question: the issue
forms ask for no data of a portfolio, only for what reproduces the case, such
as the sample portfolio or rows with made-up values.

## 🔁 Changing the VBA

1. Edit the modules in the VBA editor of a development build.
2. Run `Dev_ExportModules` to write them back to `src\modules` and
   `tests\modules`. It finds the folders only when the workbook sits in the
   repository root or in `dist\`. A workbook kept elsewhere, for example one
   updated from a downloads folder, cannot export: move or copy it into
   `dist\` of the checkout first.
3. On a machine with LibreOffice and Python, run the checks in
   [validation](validation.md). If the sample portfolio, parameters or engine
   logic changed, regenerate the expected values with
   `python3 tools/update_expected.py` (which also rebuilds the template) and
   review the diff. A layout change needs `python3 tools/build_template.py`.

<a id="verifying-the-round-trip"></a>

## 🔍 Verifying the round trip

The round trip shows that a workbook holds exactly the source of one commit
(#30). It never writes into the repository, so it can check any workbook,
including one updated from a downloads folder.

1. Build the workbook from the template at the commit to check, in
   development or production mode (see
   [building the workbook](#building-the-workbook-windows-excel)), and record
   the commit.
2. Export its VBA to a new, empty folder outside the checkout:

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File tools\Export-FRTB-VBA.ps1 -WorkbookPath dist\K-FRTB-ASA.xlsm -OutDir C:\FRTB\export
   ```

   The exporter opens the workbook read-only, with macros disabled, in a
   separate Excel instance. It exports every component with the VBA editor's
   own Export and closes the workbook without saving. It then checks that the
   workbook's SHA-256 has not changed and writes `export-manifest.json`. The
   manifest records the SHA-256 of the workbook and of every exported file,
   the type of every component and the name of the workbook module: the
   comparison takes a document module (type 100) and the workbook module from
   it, because the export of `ThisWorkbook` and the sheets carries no
   `VB_Base` line.
3. Compare the export with the source of that commit, on any machine with
   Python and the checkout:

   ```sh
   python3 tools/compare_vba_export.py --export C:\FRTB\export --mode development --candidate-sha <commit> --workbook dist\K-FRTB-ASA.xlsm
   ```

   The source is read from Git at `<commit>`, not from the working tree.
   * **Production** expects every module of `src/modules`.
   * **Development** expects those and every module of `tests/modules`.

   What the comparison checks:
   * Missing or unexpected modules, and attribute or code differences, fail.
   * Line endings, trailing blank lines and the letter case of code outside
     strings and comments are ignored, because the VBA editor re-cases
     identifiers on import. The re-cased lines are counted.
   * The sheet modules must hold no code beyond `Option` lines. The workbook
     module (`ThisWorkbook`, whose name Excel localizes) must hold the code of
     `src/document/ThisWorkbook.cls` at that commit, compared without `Option`
     and blank lines (#596). The manifest names that module; the same code in
     a sheet module fails, because there it never handles a workbook event,
     and so does an export whose manifest does not name the workbook module.
     A commit without that file expects no code in any document module.
   * With `--workbook`, the export must match its manifest and the workbook's
     bytes: the binding is `VERIFIED`. A changed file or another workbook
     gives `FAIL`; an export without a manifest stays `UNVERIFIED`.

   The output names the commit, the template SHA-256 and the workbook
   SHA-256, and ends with `RESULT=PASS` or `RESULT=FAIL`. Exit code 0 is
   PASS, 1 is FAIL, 2 means the inputs could not be read. Record the full
   output with the evidence.
