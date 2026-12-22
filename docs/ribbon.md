# 🎀 Ribbon tab

Every workbook has an **FRTB-ASA** ribbon tab (#353, #346): the commands of the
sheet buttons, and the commands the reference template has on its tab that this
workbook can offer, **Validate inputs**, **Load sample data**, **Reset
parameters**, **Export results** and a **Go to** menu of every sheet, and
**Clear inputs** (#516), **Clear portfolio data** (#599), and a **CSV import**
group (#529). The buttons stay on the sheets, so a workbook still works where a policy removes
custom UI. The committed template carries the part (`tools/ribbon_template.py`
writes it when `tools/build_template.py` builds the template), and Excel's
object model saves no custom UI part of its own, so `tools\Build-Workbook.ps1`
adds `src\ribbon\customUI14.xml` to every saved file with
`tools\Add-RibbonTab.ps1`, which a build from source needs and which leaves one
part when the template's is there. `-Ribbon` is still accepted and changes
nothing.

## The contract

Every control, its callback and the procedure the callback calls. A callback
holds no logic: it calls one procedure, and `tests/test_ribbon.py` fails when
the custom UI part, this table and `M_Main` disagree.

| Control | Id | Type | Callback | Calls | Enabled | Screen tip |
| --- | --- | --- | --- | --- | --- | --- |
| Run FRTB-ASA | `btnRun` | button | `Ribbon_Run` | `RunFRTB` | while idle (`Ribbon_IsIdle`) | Run FRTB-ASA |
| Validate inputs | `btnValidate` | button | `Ribbon_Validate` | `ValidateInputs` | while idle (`Ribbon_IsIdle`) | Validate inputs |
| Clear outputs | `btnClear` | button | `Ribbon_Clear` | `ClearOutputs` | while idle (`Ribbon_IsIdle`) | Clear outputs |
| Load sample data | `btnSample` | button | `Ribbon_LoadSample` | `LoadSampleDataAsked` | while idle (`Ribbon_IsIdle`) | Load sample data |
| Clear inputs | `btnClearInputs` | button | `Ribbon_ClearInputs` | `ClearInputsAsked` | while idle (`Ribbon_IsIdle`) | Clear inputs |
| Clear portfolio data | `btnClearPortfolio` | button | `Ribbon_ClearPortfolio` | `ClearPortfolioDataAsked` | while idle (`Ribbon_IsIdle`) | Clear portfolio data |
| Reset parameters | `btnReset` | button | `Ribbon_ResetParams` | `ResetParametersAsked` | while idle (`Ribbon_IsIdle`) | Reset parameters |
| Validate staging | `btnValidateStaging` | button | `Ribbon_ValidateStaging` | `ValidateStaging` | while idle and an `Import_` sheet holds rows (`Ribbon_CanValidateStaging`) | Validate staging |
| Commit import | `btnCommitImport` | button | `Ribbon_CommitImport` | `CommitStaging` | while idle and every `Import_` sheet with rows is `VALID` (`Ribbon_CanCommit`) | Commit import |
| Clear CSV import | `btnClearImport` | button | `Ribbon_ClearImport` | `ClearAllStagingAsked` | while idle and an `Import_` sheet holds rows (`Ribbon_CanValidateStaging`) | Clear CSV import |
| Export results | `btnExport` | button | `Ribbon_Export` | `ExportResults` | while idle (`Ribbon_IsIdle`) | Export results |
| Run regression test | `btnTest` | button | `Ribbon_Test` | `RegressionTestCommand` | while idle (`Ribbon_IsIdle`) | Run regression test |
| Navigation bar | `tglNav` | toggle button | `Ribbon_ToggleNav` | `SetNavigationVisible` | always; pressed while the bar is shown (`Ribbon_NavShown`) | Navigation bar |

More callbacks serve the tab: `Ribbon_OnLoad` keeps the ribbon object, and
`Ribbon_IsIdle`, `Ribbon_CanValidateStaging`, `Ribbon_CanCommit`,
`Ribbon_NavShown` and `Ribbon_HasRegressionTest` return a state without
changing anything.

The **Test** group shows only in a workbook with the regression test
(`getVisible="Ribbon_HasRegressionTest"`, which returns
`RegressionTestAvailable`, #597). A production workbook has no test modules, so
the group is hidden there. If the command is reached anyway,
`RegressionTestCommand` says that the regression test is in the development
workbook and that `Test_Expected` holds the values to compare by eye, instead of
raising a Visual Basic error. With the regression test, it runs
`Test_RunRegression`.

What the new commands do:
- **Validate inputs** (`ValidateInputs`) reads the parameters and every input row
  as a run does (`CORE_SBM.ValidateSBM`, `CORE_DRC.RunDRC` with `validateOnly`,
  `CORE_RRAO.RunRRAO`) and rewrites `Log` with the findings and their counts,
  without calculating: `Results` and the `Out_*` sheets are left as they are.
- **Load sample data** and **Reset parameters** overwrite what a person may
  have typed, so they ask first (`LoadSampleDataAsked`, `ResetParametersAsked`)
  and then run `M_Setup.LoadSampleData` or `M_Setup.RestoreParameters`. The
  confirmation of **Reset parameters** names the `P_*` sheets and the settings
  of `Control` and has **Cancel** as its default button (#598).
- **Clear inputs** (`ClearInputsAsked`, #516) asks first, with **Cancel** as
  the default button (#599), and then runs `ClearInputs`:
  `M_Setup.ClearInputData` rebuilds the six input sheets without a row, so
  every row below the headers goes, also below the 200 pre-formatted rows,
  and the headers, their notes, the formats and the data validation are as in
  a new workbook; then the outputs are emptied as
  **Clear outputs** does, because their results belong to rows that are gone.
  `Control` and the `P_*` sheets are not touched. A portfolio of one's own
  starts here: a sample row left on a sheet is valid input, and a run adds it
  to the result. **Load sample data** brings the sample back. The `Import_`
  sheets keep their staged rows, so that a staged file can still be committed.
- **Clear portfolio data** (`ClearPortfolioDataAsked`, #599) asks first, with
  **Cancel** as the default button, and then runs `ClearPortfolioData`, which
  empties every place where the workbook keeps rows of the portfolio: the six
  input sheets as **Clear inputs** does, the six `Import_` sheets with the file
  name, time, count and fingerprints of their block (`CORE_Staging.ClearStaging`),
  a CSV file still read in memory, the `Actual`, `AbsDiff` and `Status` columns
  of `Test_Expected` with its result line (`M_Setup.ClearTestActuals`), and the
  outputs and `Log` as **Clear outputs** does. `Control` and the `P_*` sheets
  are not touched. It is the command to run before a workbook is passed on
  ([portfolio data in the workbook](workbook-guide.md#portfolio-data-in-the-workbook)).
- **Export results** (`ExportResults`) copies `Results`, the `Out_*` sheets and
  `Log`, from column B, as values with their formats and column widths, into a
  new macro-free workbook named `K-FRTB-ASA results YYYY-MM-DD HHMMSS.xlsx`
  next to this one, and says where; no shape or link of the navigation bar
  comes along. When the outputs are out of date it first asks whether to
  export them anyway, with **No** as the default button
  ([the state of the outputs](workbook-guide.md#the-state-of-the-outputs), #596).
  `ExportResultsTo` does the same to a given path, without the question.

### The CSV import group

The group `grpImport` holds the three steps of an import (#529), as the
`Import_` sheets do with their buttons:
- **Import CSV** (`mnuImport`, image `import`, while idle) has one entry per kind
  of file, `Delta file...` to `RRAO file...`, in the order of `CSV_KINDS`. The
  `tag` of an entry is the kind, and its callback, `Ribbon_ImportCsv`, calls
  `ImportCsvAsked` with it: the file dialog, the reading, the staging on the
  `Import_` sheet of the kind and one message, as the **Import ... file** button
  of that sheet (`docs/csv/CSV_CONTRACT.md`). The input sheets stay as they are.
- **Validate staging** (`btnValidateStaging`) runs `ValidateStaging`, which
  checks the staged rows against the format of the file and the rules of the
  run and writes the findings to `Log`.
- **Commit import** (`btnCommitImport`) runs `CommitStaging`, which asks first
  and then replaces the rows of the input sheets with the validated staged
  rows, all or nothing.
- **Clear CSV import** (`btnClearImport`, image `clearimport`, #671) runs
  `ClearAllStagingAsked`, which asks first, with **Cancel** as the default
  button, and then runs `ClearAllStaging`: every `Import_` sheet loses its rows
  and the file name, time, count and fingerprints of its block
  (`CORE_Staging.ClearStaging`), and its status goes back to `EMPTY`. The input
  sheets, the outputs, `Log`, the settings and the parameters stay. The
  **Clear import** button of each `Import_` sheet runs `ClearStagingSheet`,
  which does the same, after its own confirmation, for the sheet it is on
  only; in a silent run it opens no dialog and clears nothing.
- **CSV templates** (`mnuTemplates`, image `templates`, while idle) has one entry
  per kind, `Delta template...` to `RRAO template...`; `Ribbon_Template` calls
  `WriteCsvTemplateAsked` with the kind, which asks where to save
  `K-FRTB-ASA_<kind>_template.csv` and writes its header line alone
  (`CORE_Staging.WriteCsvTemplate`). `docs/csv/templates` holds the same files
  and `docs/csv/examples` a filled example of each kind.

**Validate staging**, **Commit import** and **Clear CSV import** are enabled
as they can run, from the status each `Import_` sheet shows in `D8`:
**Validate staging** and **Clear CSV import** when a sheet is not `EMPTY`
(`StagingCanValidate`), **Commit import** when at least one sheet is
`VALID` and every sheet with rows that is not `EMPTY` is `VALID`
(`StagingCanCommit`): a file with a header only leaves its sheet `LOADED`
without rows, which does not block the commit of the others (#579).
The status is the one the last command wrote, and the workbook has no event
code, so an edit made after a validation leaves **Commit import** enabled until
it is clicked: the commit then compares the rows with the validation, refuses
and says why. An import, a validation and a commit ask the ribbon to read the
states again.

### The Go to menu

The menu `mnuGoTo` (image `goto`) lists every sheet in the order and the
sections of the navigation bar, `Cover` first: Start, Inputs, CSV import, Parameters, Outputs,
Tests and reference. Each entry is a button whose `tag` is the sheet name and whose
callback, `Ribbon_GoTo`, calls `GoToSheet` with that tag. `tests/test_ribbon.py`
fails when the menu and the sheets of the bar differ.

## Icons

Each control has an icon of its own, in one style: a navy rounded tile
(`#1F3864`, the color of the workbook's headers) with a white glyph, which reads
on a light and on a dark ribbon. The `image` attribute of a control names the
icon, and `tests/test_ribbon.py` fails when the part, this table and the files
disagree.

| Id | Image | Glyph | Files in `src/ribbon/icons` |
| --- | --- | --- | --- |
| `btnRun` | `run` | a play triangle | `run.svg`, `run.png` |
| `btnValidate` | `validate` | a clipboard with a tick | `validate.svg`, `validate.png` |
| `btnClear` | `clear` | an eraser over a line | `clear.svg`, `clear.png` |
| `btnSample` | `sample` | a table | `sample.svg`, `sample.png` |
| `btnClearInputs` | `clearinputs` | a table with a cross in its rows | `clearinputs.svg`, `clearinputs.png` |
| `btnClearPortfolio` | `clearportfolio` | a briefcase with a cross | `clearportfolio.svg`, `clearportfolio.png` |
| `btnReset` | `reset` | a circular arrow | `reset.svg`, `reset.png` |
| `mnuImport` | `import` | an arrow into a tray | `import.svg`, `import.png` |
| `btnValidateStaging` | `validatestaging` | a table with a tick below it | `validatestaging.svg`, `validatestaging.png` |
| `btnCommitImport` | `commit` | an arrow into a column of rows | `commit.svg`, `commit.png` |
| `btnClearImport` | `clearimport` | a cross over a tray | `clearimport.svg`, `clearimport.png` |
| `mnuTemplates` | `templates` | a page with a folded corner and its header line | `templates.svg`, `templates.png` |
| `btnExport` | `export` | an arrow out of a tray | `export.svg`, `export.png` |
| `btnTest` | `test` | a checklist with three ticks | `test.svg`, `test.png` |
| `tglNav` | `nav` | a window with its column of links | `nav.svg`, `nav.png` |
| `mnuGoTo` | `goto` | an arrow to a bar | `goto.svg`, `goto.png` |

The `.svg` is the source and the `.png`, 64 by 64 pixels with a transparent
background, is what the workbook carries; Excel scales it to the size of the
screen. To change an icon, edit the `.svg` and render it again at 64 px.

## States

- **Busy:** `M_Main` marks a run as busy when it starts and idle when it ends,
  also when it fails, and asks the ribbon to read its states again, so the
  commands are disabled for the duration of a run; a validation, a validation
  of the staged rows and a commit do the same.
- **Staging:** **Validate staging** and **Commit import** also follow the
  statuses of the `Import_` sheets, as **The CSV import group** says.
- **Navigation bar:** the toggle shows or hides every `Nav*` shape of every
  sheet and column A with them, except that the two triangles in B1 take
  opposite states: `NavToggleHide` (points left) is shown with the bar and
  `NavToggleShow` (points right) while it is hidden. Both run
  `M_Main.ToggleNavigationBar`, which asks for the state the bar is not in and
  refreshes the ribbon, so its toggle follows a click on a triangle. Column A: column A is the black column the bar sits in,
  and hidden it leaves no empty strip. The sheet buttons are rounded
  rectangles that move with their cells, so they follow column A without
  being moved. Its state is read from the marker of
  `Home`, so a workbook saved with the bar hidden opens with the toggle
  released. The write goes through a write window, because the shapes and the
  column are locked on a protected sheet (#349). The bar's shapes take their
  visibility in one call for each sheet, through a range of their names
  (`NavigationShapeNames`), which keeps the toggle quick; a sheet with a missing
  name goes shape by shape. The write window also holds
  screen updating off, so the sheets do not flicker, and the toggle gives the
  `Saved` flag of the workbook back, so that it is not a change that asks to be
  saved. The acceptance check
  `NAVIGATION` toggles the bar and reads column A, the shapes and the first
  button of every sheet after each call.
- **Production build:** `-Production` leaves out `TEST_Regression`, so **Run
  regression test** has no macro there, as the sheet button has none.

## What the part adds to the file

`tools/ribbon_template.py` writes the same parts into the template, and
`tools\Add-RibbonTab.ps1` opens every saved workbook as a zip package and:
- writes `customUI/customUI14.xml`;
- writes each icon the part names to `customUI/images/` and the relationships
  of the part that point to them to `customUI/_rels/customUI14.xml.rels`, and
  makes sure `[Content_Types].xml` has the default content type of `png`;
- adds one relationship of type
  `http://schemas.microsoft.com/office/2007/relationships/ui/extensibility`
  to `_rels/.rels`, unless one exists;
- makes sure `[Content_Types].xml` has the default content type of `xml`.

The VBA project and every other part stay as they are, and a second run leaves
one part and one relationship. Close the workbook before you run it.

## Feasibility

What a test shows, here and in CI: the part is valid XML in the 2009 custom UI
namespace, the contract agrees with it and with `M_Main`, and the script adds
the part and the relationship to a synthetic package and is idempotent. What
only desktop Excel shows, and the issue stays open for: that Excel opens the
saved workbook without a repair prompt, shows the tab, runs each command, keeps
the macros, and that the synchronization, the export and the round trip pass
with the tab present. Build the workbook, open the file and check each
control; the Excel evidence records the result.

The full profile of the unattended Excel check (`tools\Check-FRTB-Excel.ps1`)
runs most of this itself, in a stage after the builds:

| Result | What it shows |
| --- | --- |
| `BUILD_RIBBON` | `Build-Workbook.ps1 -Ribbon -RunTests` exits 0, and the file carries the part with the control ids of `src\ribbon\customUI14.xml`, its icons, the relationship and the VBA project |
| `RIBBON_CALLBACKS` | In Excel, `Ribbon_ToggleNav` hides and shows the navigation bar and `Ribbon_Clear` changes `Results`; the callbacks ignore their control, so the check passes the workbook in its place |
| `RIBBON_COMMANDS` | In Excel, `ValidateInputs_Silent` ends the `Log` with `RUN-VALIDATION-FINISHED` and leaves `Results` as it was, `ExportResultsTo` writes the file it is given, `GoToSheet` opens `P_COM`, and `ClearInputs` leaves the six input sheets with their headers and no row and `Results` without figures, after which `LoadSampleData` and a run give the sample total again; the commands that ask first need a person |
| `RIBBON_KEPT_BY_EXCEL` | After Excel opened and saved the workbook, the file still carries the part, its icons, its relationship and the VBA project |
| `RIBBON_ROUND_TRIP` | The exported modules of the workbook with the tab equal the source |
| `RIBBON_SYNC` | The modules synchronize into a copy, and the part is still there |
| `RIBBON_TAB_SHOWN` | Always `NOT_RUN`: the tab on the screen, the enabled state while a run is busy and a click on each command need a person |

What stays with a person: build the workbook, open the file, look at the
**FRTB-ASA** tab, click each command once, answer the two confirmations, open
a sheet from **Go to** and watch the commands go disabled during a run. For the
**CSV import** group: save a template, import a file of each kind, and watch
**Validate staging** and **Commit import** go enabled after the import and the
validation.
