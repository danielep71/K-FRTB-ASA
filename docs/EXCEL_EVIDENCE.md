# 🪟 Excel evidence

[![Execution: manual](https://img.shields.io/badge/execution-manual-1D76DB)](#manual-procedure)
[![Binding: exact SHA](https://img.shields.io/badge/binding-exact%20SHA-217346)](#what-a-record-binds)
[![Validator: offline](https://img.shields.io/badge/validator-offline-6f42c1)](#validating-a-bundle)

This document defines how a run of K-FRTB-ASA in desktop Excel is recorded, so
that it can be tied to one exact commit and checked (#82). It is
authoritative for:

* the evidence record;
* the manual Windows/Excel procedure;
* the validator `tools/check_excel_evidence.py`.

The [workbook guide](workbook-guide.md) owns building, updating and the round
trip. [Validation](validation.md) owns what the other checks show. The remaining
Excel review of the ASA prototype (v0.2.0) was #206. These sessions are
recorded under `docs/evidence`: a run on `323260b`
([record](evidence/2026-10-31-excel-run-323260b.md)) and the unattended check
on `1badef1` ([record](evidence/2026-11-12-excel-check-1badef1.md)), on
`308cbc6` ([record](evidence/2026-11-15-excel-check-308cbc6.md)) and on
`27eb55a` ([record](evidence/2026-11-20-excel-check-27eb55a.md)), on
`a7fa207` ([record](evidence/2026-11-20-excel-check-a7fa207.md)), on
`15bcf82` ([record](evidence/2026-11-20-excel-check-15bcf82.md)), the only one
with a failed check, on
`6777292` ([record](evidence/2026-11-26-excel-check-6777292.md)), on
`6b10581` ([record](evidence/2026-11-28-excel-check-6b10581.md)), on
`425b49a` ([record](evidence/2026-12-04-excel-check-425b49a.md)), on
`bc73dd9` ([record](evidence/2026-12-06-excel-check-bc73dd9.md)), on
`92f6bc1` ([record](evidence/2026-12-11-excel-check-92f6bc1.md)), on
`10734ba` ([record](evidence/2026-12-14-excel-check-10734ba.md)), the first of
the EU CRR3 engine, on `b5186f0` ([record](evidence/2026-12-16-excel-check-b5186f0.md)),
the first with the securitizations, and on `4baa23d`
([record](evidence/2026-12-19-excel-check-4baa23d.md)), the first with the flow of a user.

> [!IMPORTANT]
> The validator never runs Excel. It checks three things:
> * a record is complete and consistent;
> * its sources are the ones stored in Git at the candidate commit;
> * its logs say what the record says.
>
> It cannot prove what a person did. A `NOT_RUN` or `UNAVAILABLE` stage, a
> LibreOffice run, a static check or a synthetic bundle is never an Excel
> pass.

Execution is **manual**: an operator starts the run in desktop Excel on
Windows. The [unattended check](#unattended-check) then runs every check
without further input. There is no Excel job in CI.

<a id="what-a-record-binds"></a>

## 🔗 What a record binds

An evidence bundle is a folder outside the checkout holding `host.json` and
the logs it cites.

| Item | Bound to |
| --- | --- |
| Candidate | The full 40-character commit SHA. Every build log, every manual log and every comparison log must name it |
| Sources | Every module of `src/modules` and `tests/modules`, and the template `src/workbook/FRTB_Template.xlsx`, at that commit, with the SHA-256 of the bytes stored in Git |
| Policy | `.github/excel-evidence-policy.json` **at that commit**: the repository, the required references, the regression item count and the ordered stages with their dependencies |
| Environment | Excel version, build and bitness; the Windows version and architecture; the decimal and list separators; references; macro policy and VBA-project access as found; any Trust Center change |
| Logs | The SHA-256 of each cited log; a log changed after the record was written fails |

Source digests are of the bytes stored in Git (LF), not of the CRLF files in
a Windows checkout, so do not compute them with `Get-FileHash`. Print them
with:

```sh
python tools/check_excel_evidence.py --candidate-sha FULL_SHA --inventory
```

The policy changes together with the source. When the number of expected
values that `M_Setup` embeds changes, `regression_items` changes in the same
pull request. `python tools/check_excel_evidence.py --check-policy`, run by
`tests/test_excel_evidence.py`, fails otherwise.

<a id="stages"></a>

## 🧭 Stages

| Stage | Kind | Depends on | Log | A pass needs |
| --- | --- | --- | --- | --- |
| `build_development` | build | none | `build-development.log` | one `CANDIDATE=` line and the `Saved ...` line of `Build-Workbook.ps1` |
| `compile_development` | manual | `build_development` | `session.log` | one `CANDIDATE=` line; **Debug → Compile VBAProject** with no error |
| `regression` | regression | `compile_development` | `build-development.log` | one `Regression test: Result: PASS (76 items)` line; `items` equal to it; 76 is `regression_items` in the policy |
| `round_trip_development` | compare | `build_development` | `round-trip-development.log` | the output of `compare_vba_export.py`: the candidate, `development` mode, the template digest of the inventory, `RESULT=PASS` and `binding=VERIFIED`; `workbook_sha256` equal to its workbook line |
| `build_production` | build | none | `build-production.log` | as for the development build |
| `compile_production` | manual | `build_production` | `session.log` | as for the development compile |
| `round_trip_production` | compare | `build_production` | `round-trip-production.log` | as for the development round trip, in `production` mode |

The other checks of #28 have no log the validator reads. These are the
Excel-only presentation, the invalid-row variant and the regional-settings
cases. The [unattended check](#unattended-check) writes their results to
`acceptance.txt` with pictures of the sheets; by hand, record them in
`session.log`, and in the issue with their screenshots. The validator does
not judge them.

<a id="recorded-run"></a>

## ▶️ Recorded run

`tools\Record-FRTB-ExcelRun.cmd` records the run in one step. Use desktop
Excel for Windows, with Git and Python 3.12 or newer on PATH, and turn on *Trust access to
the VBA project object model* (**File → Options → Trust Center → Trust Center
Settings → Macro Settings**).

1. Check out the candidate and confirm the tree is clean:

   ```powershell
   git fetch origin
   git switch --detach FULL_SHA
   ```

2. Close Excel and double-click `tools\Record-FRTB-ExcelRun.cmd`. It writes
   the bundle `test-results\excel-run-SHORTSHA\` (ignored by Git):
   * `session.log`: the candidate, the start and finish times, the operator
     and the environment, read from Excel and the registry;
   * the build, compile, export and comparison of both workbooks, with the
     logs of the [stages](#stages); the compile runs **Debug → Compile
     VBAProject** through the VBA editor and records the references;
   * `host.json`, written by `tools/record_excel_run.py` from the logs only.

   It then runs the validator and writes the reports next to the bundle, in
   `test-results\excel-run-SHORTSHA-validation\`. A failing stage keeps its
   log, and the stages that depend on it are `NOT_RUN`. If a compile error is
   found, Excel shows it in a message box: note it, click **OK**, and the run
   goes on.
3. Run the other #28 checks with the [unattended check](#unattended-check),
   which includes this recorded run, or by hand in
   `dist\K-FRTB-ASA-development.xlsm`, with their screenshots.
4. Zip the bundle and the validation folder, attach them to #28 with the
   results of step 3, and add the dated record under `docs/evidence/`.

If you turned on the VBA project access only for the run, start it from
PowerShell and say so:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tools\Record-FRTB-ExcelRun.ps1 -TrustChange "VBA project access turned on for the run and off after it"
```

The launcher exits 0 when the record is a valid pass, 1 for any other
outcome and 2 when the record could not be written. If Git or Python is
missing, the checkout has local changes or the VBA project access is off, it
stops before writing the bundle, says why, and exits 2. The manual procedure
below gives the same bundle by hand.

<a id="unattended-check"></a>

## 🤖 Unattended check

`tools\Check-FRTB-Excel.cmd` runs every Excel check of a branch with one
double-click: `release/v0.5.0` by default (#601), or the branch given as its
first argument (#274). It passed 21 of 21 on `1badef1`
([record](evidence/2026-11-12-excel-check-1badef1.md)) and 24 of 24 on
`308cbc6` ([record](evidence/2026-11-15-excel-check-308cbc6.md)), 25 of 25 on
`27eb55a` ([record](evidence/2026-11-20-excel-check-27eb55a.md)), 27 of 27 on
`a7fa207` ([record](evidence/2026-11-20-excel-check-a7fa207.md)), 28 of 28 on
`6777292` ([record](evidence/2026-11-26-excel-check-6777292.md)), 33 of 33, with the
ribbon stage, on `6b10581` ([record](evidence/2026-11-28-excel-check-6b10581.md)), 35 of 35
on `425b49a` ([record](evidence/2026-12-04-excel-check-425b49a.md)), 35 of 35 on `bc73dd9`
([record](evidence/2026-12-06-excel-check-bc73dd9.md)) and 37 of 37, through the self-hosted
runner, on `92f6bc1` ([record](evidence/2026-12-11-excel-check-92f6bc1.md)), on `10734ba`
([record](evidence/2026-12-14-excel-check-10734ba.md)) and on `b5186f0`
([record](evidence/2026-12-16-excel-check-b5186f0.md)), and 43 of 43 on `4baa23d`
([record](evidence/2026-12-19-excel-check-4baa23d.md)). It needs what the
recorded run needs. It asks at most two questions, at the start:
* whether to turn on the VBA project access, when it is off; if you agree,
  it stays on after the run, and the evidence records the change;
* whether to check the build's Trust Center error path.

The script also takes `-Commit` (a commit of the branch instead of its
head), `-TimeoutMinutes` (the watchdog limit, 60 by default),
`-TrustCenterCheck` (check the error path without asking) and `-NoPrompt`
(ask nothing: the access must already be on).

### Run it from GitHub: a self-hosted runner

The workflow `.github/workflows/excel-check.yml` runs the check on my Windows
host through a self-hosted runner. A push to `main` or to a `release/**` branch
runs the smoke profile; **Actions > Excel check > Run workflow** runs the smoke,
the quick or the full profile on the branch I pick. Runs queue one at a time, because
there is one Excel. The job's summary shows `summary.txt`.

The host can run other Excel jobs, and two Excel jobs at once break each other. The job
therefore takes the host's Excel runner lock right
after its checkout and releases it in a last step that always runs
(`tools\ExcelRunnerLock.ps1 -Acquire` and `-Release`): the lock is the file
`C:\ProgramData\excel-runner-lock\excel.lock`, which names the job that holds it. A job
waits up to 90 minutes while another holds it, takes over a lock whose job is gone, then
waits up to 10 minutes for an Excel that is already open and fails without closing it.
An Excel I open by hand does not take the lock.

Once the host is free of Excel, the lock says so, and the last step forces every Excel
process to close before it releases the lock (#509): each one was started while the job
ran, and one left open would fail the next job. So I do not open Excel on the host while
a job runs: the job would close it without saving. A job that never got the host free of
Excel closes none.

I set the runner up once, on the host that has desktop Excel:
1. In the repository, **Settings > Actions > Runners > New self-hosted runner**,
   Windows, and I follow the commands it shows. I give it the extra label
   `excel`, so that it has `self-hosted`, `windows` and `excel`.
2. I start it with `run.cmd`, in my signed-in Windows session, and I do not
   install it as a service: Excel's automation needs the desktop of a signed-in
   user, which a service does not have.
3. I keep the VBA project access on (**File > Options > Trust Center > Trust
   Center Settings > Macro Settings**), because a runner cannot answer the
   question the script asks; with the access off the run stops with exit code 2.
   Git and Python must be on the `PATH` of that session.
   The workflow's step runs in `cmd` and starts `tools\Run-Excel-Check-CI.ps1` with
   `-ExecutionPolicy Bypass`, so I do not have to change the PowerShell execution
   policy of the host: with the default Restricted policy, the temporary script
   that the runner writes for a PowerShell step is refused.
4. Under **Settings > Actions > General**, I set the approval for workflows from
   outside collaborators to **Require approval for all outside collaborators**.

What this exposes, and how the workflow limits it: a self-hosted runner runs the
code of the commit it checks out, on my computer, and this repository is
public. The workflow therefore has no `pull_request` trigger, runs only when the
repository is `danielep71/K-FRTB-ASA` and I am the pusher, holds no secret, and
has the permission `contents: read`. It uploads no artifact, because the bundle
records the computer name and local paths: the bundle stays under `test-results`
in the runner's work folder, which the checkout step leaves alone (`clean:
false`), and I send it from there. I never add a `pull_request` or
`pull_request_target` trigger to it, and I never register this runner for
another repository.

The smoke and quick profiles are not evidence. To record a run, I start the full profile
from the Actions tab, or run the check by hand as above, and send the bundle.

### Verify a branch with one launcher

`tools\Verify-FRTB-Branch.cmd` runs the same check for a branch of origin, full,
quick or smoke. Pass the branch and, as a second argument, `smoke` or `quick`
(`tools\Verify-FRTB-Branch.cmd feat/my-branch smoke`); double-clicked, it asks
for both and defaults to `release/v0.5.0` and the full check. It calls
`Check-FRTB-Excel.ps1`, so it checks the branch out, refuses a checkout with local
changes and writes the same zip. A smoke or quick check is not evidence.

### Smoke profile

`tools\Check-FRTB-Excel-Smoke.cmd`, or the script with `-Smoke`, is the check for every
change as it is made, with nobody at the keyboard: it asks nothing, does not wait for a
key and returns its exit code (0 passed, 1 findings, 2 not started), so a scheduled
task, a hook or the runner can start it. It is the quick profile without the three
acceptance checks that take most of the time, `NUMERIC_TEXT`, `DATA_VALIDATION` and
`KEY_HIGHLIGHTS`: in the full check of `6b10581` they took 10, 38 and 21 of the
100 seconds of the sixteen, because the last two rewrite every parameter sheet
(Reset parameters takes about 20 s). The summary lists the checks left out as one
`ACCEPTANCE_LEFT_OUT` line, and `check.log` has `ACCEPTANCE_SECONDS`. Its bundle is
`excel-check-SHORTSHA-smoke-TIME`.

For a change to one area, name the checks to run: the script with
`-Checks DATA_VALIDATION,KEY_HIGHLIGHTS`, or the launcher with the list as its second
argument (`tools\Check-FRTB-Excel-Smoke.cmd release/v0.5.0 DATA_VALIDATION,KEY_HIGHLIGHTS`).
A name that is not a check is a FAIL. The smoke profile is not evidence either: it
runs no production build, no round trip and no synchronization, and it leaves
three checks out, so the quick or the full profile is the one before a merge or an
integration.

### Quick profile

`tools\Check-FRTB-Excel-Quick.cmd`, or the script with `-Quick`, runs one
development build with the regression test and then the acceptance checks
above, which takes a few minutes instead of about ten. It leaves out the
production build, the round trips, the pictures, the cover, the builds from source and as a
template, the ribbon tab, the CSV import, the user flow, the Trust Center check and the synchronization, and the summary lists
them as one `NOT_RUN_IN_QUICK` line. It asks nothing: with the VBA project
access off it stops with exit code 2 instead of offering to turn it on, and it
skips the Trust Center check. Its bundle is `excel-check-SHORTSHA-quick-TIME`,
and it is **not evidence**: it writes no recorded run, so record a full run before an integration into `main`
or a release. Use it after a change to the sheets, to see the acceptance checks
and the regression result sooner.

The full profile runs unattended:

1. checks out the branch's commit (a checkout with local changes is
   refused) and runs the [recorded run](#recorded-run), which writes and
   validates the evidence bundle;
2. runs `TEST_Acceptance.Test_RunAcceptanceInExcel_Silent` in a copy of the
   development workbook, with its macros enabled for that Excel session only.
   It runs these checks:
   * the sample run;
   * the state after a failed run and after **Clear outputs** (#85);
   * numeric text with a comma and with a point;
   * the rejection of sub-types the CRR does not define, each with its message
     (#245);
   * the frozen panes and autofilters of the committed template;
   * the width of the Control descriptions (#203);
   * after a sample run, the values Excel displays (no cell shows `####`),
     the absence of dates in every sheet, and the view of every sheet:
     gridlines off and the tab color of its group (#316);
   * the invalid-row variant, whose results must equal the independent
     reference's (#28);
3. takes pictures of the sheets after a failed run, after **Clear outputs**
   and after the sample run; then, in a copy of the development workbook, a
   picture of every sheet after **Clear outputs** (`before-*`) and after a
   sample run (`after-*`), into the folder
   `sheets` (up to its first 60 rows and 26 columns), for the review of #206;
   then checks the cover (`COVER`, #611) in a copy of the production workbook:
   with macros it opens on `Cover` without the notice and stays saved, also
   after a save, and `cover.png` is its picture; opened again without macros,
   it opens on `Cover` with the notice;
4. builds the workbook from source with the regression test, and the
   template from source, then records the template digests and their
   differences from the committed template; then checks the
   [ribbon tab](ribbon.md#feasibility) and the
   [CSV import](csv/CSV_CONTRACT.md#check) (#529): in a copy of the development
   workbook it clears the inputs, imports, validates and commits the six
   example files, runs and compares the total with the sample's (`CSV_IMPORT`),
   and compares the templates the workbook writes with the committed ones
   (`CSV_TEMPLATES`); then follows the flow of a user as one sequence in
   another copy (`USER_FLOW`, #600): it loads the sample and runs, changes a
   parameter and runs (`PARAMETERS` = `MODIFIED`), restores the delivered
   values, clears the inputs, imports, validates and commits the six example
   files and runs (the total of the sample), changes an input (`OUT OF DATE`),
   runs a run that fails and a commit that is refused, runs again, exports the
   results and clears the portfolio data. After each command it checks the
   state of the outputs and the status on `Cover`, `PARAMETERS`, that no
   command is held busy, that screen updating, events and calculation are as
   before and that every sheet and the structure are protected. The questions
   the ribbon asks first and the file dialogs need a person, so the stage runs
   the commands they run once answered; `tests/test_acceptance.py` runs the
   same flow in LibreOffice without the Excel-only checks;
5. checks the Trust Center error path, if asked: it turns the access off for
   one build and restores your setting as it was. When a group policy sets
   the access, it does not ask and reports the check as not run, because
   only the policy could turn the access off;
6. checks the synchronization (#72) on copies:
   * Production and Development, each followed by a compile, a run and, for
     Development, the regression, with the calculation mode kept; then
     `REGRESSION_COMMAND_PRODUCTION` and `_DEVELOPMENT` check that only the
     development workbook has the regression test and its two buttons (#597);
   * a folder of modules;
   * the failure path while the workbook is open elsewhere;
   * both launchers;
7. writes `summary.txt`, zips `test-results\excel-check-SHORTSHA-TIME`,
   copies the summary to the clipboard and shows the zip.

It exits:
* 0 when every check passed;
* 1 when a check failed;
* 2 when it could not start.

For the run, Microsoft Print to PDF is the default printer, so Excel does
not wait on a slow printer whenever a workbook sets its page setup; your
default printer is restored at the end, also when the run fails. Without
Microsoft Print to PDF the default printer is not changed (#304).

Each Excel it starts is its own instance. After 60 minutes, a watchdog
closes the Excel instances started by automation during the run. When the run
ends, also after a failure, it forces the instances it started that are still
open to close, and the log line `EXCEL_LEFT_OPEN` counts them (#509). An Excel
the operator opens is never closed. Excel ends only once nothing holds a COM
object of it: until #514 the stages `ACCEPTANCE`, `PICTURES`, `SHEET_PICTURES`
and `RIBBON_CALLBACKS` kept a sheet or a cell in a variable of the script, so
their instance did not end after `Quit`: one in the smoke profile and four in
the full one on `b5186f0`. The full check of `10734ba` counted five, and the
fifth is not explained. When the check closes an instance, it now releases every COM
object its variables hold, and the log line `EXCEL_NOT_QUIT` names a stage whose
instance is still running ten seconds later. The check then follows that instance,
and `EXCEL_QUIT_LATE` gives the time it ended, from its exit event, with the last
Excel start or `Close-Excel` collection of the script between the `Quit` and the exit, or
says that it was still running at the end of the run (#571). Two stages of the full
profile still log it, and the cause is not known. The instance of `SHEET_PICTURES`
ended 166 to 168 seconds after `Quit`, a few seconds after the instance of
`RIBBON_CALLBACKS` closed. The first instance of `SYNC_DEVELOPMENT` ended 60
seconds after `Quit`, three seconds after the instance of `SYNC_FAILURE` started.
A wait of thirty seconds (#569) and an explicit release of the COM wrappers that
no variable holds did not change either time. Neither instance is left at the end
of the run. An instance that a tool such as
`Build-Workbook.ps1` or `Sync-FRTB-VBA.ps1` leaves open gets no such line; only
`EXCEL_LEFT_OPEN` counts it. The zip and the evidence bundle hold local paths and the
computer's name: send them privately, not to a public issue. The validator
covers the recorded bundle only. The acceptance results are the operator's
evidence for #28, #72 and #85, and a dated record cites them.

<a id="manual-procedure"></a>

## 🧑‍💻 Manual procedure

Use desktop Excel for Windows, with Git, Python 3.12 or newer and PowerShell on the same
machine. Run the commands in PowerShell from the checkout.

1. **Pick the candidate** and confirm the tree is clean:

   ```powershell
   git fetch origin
   git switch --detach FULL_SHA
   git status
   $sha = git rev-parse HEAD
   ```

2. **Create the bundle folder** outside the checkout, for example
   `..\frtb-evidence-SHORTSHA\`. Start `session.log` there in Notepad and save
   it as UTF-8. Its first line is `CANDIDATE=FULL_SHA`, then the start time
   with its UTC offset.
3. **Record the environment as found.** In `session.log`, note:
   * **File → Account → About Excel**: version, build and bitness;
   * **winver** and **Settings → System → About**: the Windows edition,
     version and architecture;
   * **Control Panel → Region → Additional settings**: the decimal and list
     separators;
   * **File → Options → Trust Center → Trust Center Settings**: the macro
     setting, and whether *Trust access to the VBA project object model* is
     on.

   The build script needs that access. If you turn it on for the run, write
   that in `session.log`, turn it off again at the end, and record it as
   `trust_changes: true` with `trust_changes_detail`. Change no other setting.
4. **Build the development workbook** with its log:

   ```powershell
   & { "CANDIDATE=$sha"; powershell -NoProfile -ExecutionPolicy Bypass -File tools\Build-Workbook.ps1 -RunTests -Force } *>&1 | Out-File -Encoding utf8 ..\frtb-evidence-SHORTSHA\build-development.log
   ```

   The log shows every imported module and the regression result
   (`Regression test: Result: ...`). It ends with `Saved ...dist\K-FRTB-ASA.xlsm`.
5. **Compile.** Open `dist\K-FRTB-ASA.xlsm` and run **Debug → Compile
   VBAProject**. Then check **Tools → References**: it must list only the
   four default references of the policy. Write both results in
   `session.log`, then close the workbook **without saving**.
6. **Round trip the development workbook:**

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File tools\Export-FRTB-VBA.ps1 -WorkbookPath dist\K-FRTB-ASA.xlsm -OutDir ..\frtb-evidence-SHORTSHA\export-development
   python tools\compare_vba_export.py --export ..\frtb-evidence-SHORTSHA\export-development --mode development --candidate-sha $sha --workbook dist\K-FRTB-ASA.xlsm | Out-File -Encoding utf8 ..\frtb-evidence-SHORTSHA\round-trip-development.log
   ```

7. **Build, compile and round trip the production workbook** the same way:
   * build with `-Production -OutputPath dist\K-FRTB-ASA-production.xlsm -Force`
     and log to `build-production.log`;
   * compile it and record the result in `session.log`;
   * export it to `export-production` and compare it with `--mode production`,
     logging to `round-trip-production.log`.
8. **Do the remaining #28 checks** by hand and note them in `session.log`.
   Then write the finish time and close Excel.
9. **Hash the logs**, after their last edit:

   ```sh
   python -c "import glob,hashlib;[print(hashlib.sha256(open(f,'rb').read()).hexdigest(), f) for f in sorted(glob.glob('*.log'))]"
   ```

   Run this in the bundle folder.
10. **Write `host.json`** in the bundle from the [record template](#record-template),
    with the `--inventory` output and the observed values.
11. **Validate** as in [validating a bundle](#validating-a-bundle).
    * Attach the zipped bundle (the logs, `host.json` and the exports) and the
      summary to #28.
    * Add a dated Markdown record under `docs/evidence/` that cites them.
    * Never commit a workbook.

Keep a failing log as it is: never replace it with a later passing run. If a
step was not done, mark its stage `NOT_RUN`. If Excel could not be run at
all, write an [unavailable record](#unavailable-record). Never fill a field
with a value that was not observed.

<a id="record-template"></a>

## 🧾 Record template

Replace every value with what was observed. This shape is not evidence.

```json
{
  "schema_version": 1,
  "repository": "danielep71/K-FRTB-ASA",
  "candidate_sha": "FULL_40_CHARACTER_SHA",
  "execution": "manual",
  "availability_reason": null,
  "started_at": "2026-10-20T09:00:00+02:00",
  "finished_at": "2026-10-20T10:30:00+02:00",
  "operator": "Name, workstation",
  "environment": {
    "excel_version": "16.0",
    "excel_build": "Version 2609 (Build 16.0.00000.00000)",
    "office_bitness": "64-bit",
    "os": "Windows 11 Pro 24H2 (build 26100.0000)",
    "os_architecture": "x64",
    "decimal_separator": ",",
    "list_separator": ";",
    "references": [
      "Visual Basic For Applications",
      "Microsoft Excel 16.0 Object Library",
      "OLE Automation",
      "Microsoft Office 16.0 Object Library"
    ],
    "macro_policy": "As found, for example: Disable VBA macros with notification",
    "vba_project_access": "As found, for example: On",
    "trust_changes": false
  },
  "sources": "PASTE THE --inventory OUTPUT HERE (a JSON array)",
  "stages": {
    "build_development": {"status": "PASS", "detail": "Build-Workbook.ps1 -RunTests -Force", "log": {"path": "build-development.log", "sha256": "DIGEST"}},
    "compile_development": {"status": "PASS", "detail": "Debug > Compile VBAProject: no error", "log": {"path": "session.log", "sha256": "DIGEST"}},
    "regression": {"status": "PASS", "detail": "Test_RunRegression_Silent through -RunTests", "log": {"path": "build-development.log", "sha256": "DIGEST"}, "items": {"total": 55, "failures": 0}},
    "round_trip_development": {"status": "PASS", "detail": "Export and comparison", "log": {"path": "round-trip-development.log", "sha256": "DIGEST"}, "workbook_sha256": "WORKBOOK_DIGEST_FROM_THE_LOG"},
    "build_production": {"status": "PASS", "detail": "Build-Workbook.ps1 -Production", "log": {"path": "build-production.log", "sha256": "DIGEST"}},
    "compile_production": {"status": "PASS", "detail": "Debug > Compile VBAProject: no error", "log": {"path": "session.log", "sha256": "DIGEST"}},
    "round_trip_production": {"status": "PASS", "detail": "Export and comparison", "log": {"path": "round-trip-production.log", "sha256": "DIGEST"}, "workbook_sha256": "WORKBOOK_DIGEST_FROM_THE_LOG"}
  }
}
```

Rules the validator applies:

**Record**
* `candidate_sha` must equal the commit given to the validator.
* `sources` must equal the `--inventory` of that commit.
* `repository` must equal the policy's repository, or one of its
  `former_repositories`: a record made before the rename to K-FRTB-ASA
  names `danielep71/K-FRTB-SA` (#261).
* The stages must be exactly the policy's stages.

**Stage statuses**
* A stage is `PASS`, `FAIL`, `NOT_RUN` or `TIMEOUT`, with a nonempty
  `detail`.
* A `NOT_RUN` stage has `"log": null`, and a regression that did not run has
  `"items": null`.
* A stage may run only after the stages it depends on passed.

**Logs**
* Build, manual and regression logs hold exactly one `CANDIDATE=` line, and
  it names the candidate.
* Comparison logs name the candidate on their `Candidate:` line.
* Each build and each comparison has its own log. The same run cannot be
  cited twice, even with blank lines or trailing spaces added. The
  regression may cite the development build log, which prints its result.
* A passing build log shows `Saved ...`; a failed or timed-out one does not.
* A regression's `items` must equal its result line. That line's item count
  must equal `regression_items` of the policy at the candidate, so counts of
  an older commit fail. A `TIMEOUT` regression shows no result and claims no
  items.
* A comparison must name its mode and the candidate's template digest. A
  pass needs `RESULT=PASS` and `binding=VERIFIED`; a failure needs
  `RESULT=FAIL`. A `TIMEOUT` comparison shows no `RESULT=` line. It may
  have stopped before printing its `Candidate:`, `Mode:` and `Template:`
  lines, but any of them it did print must match.
* Log paths must be relative, stay inside the bundle and not pass through a
  symbolic link. Logs may be UTF-8, with or without a byte-order mark, or
  UTF-16, as PowerShell 5.1 redirection writes them. A log that cannot be
  decoded is invalid, and so is any malformed record: the validator reports
  `EVIDENCE_INVALID` rather than stopping.

**Environment and time**
* `environment.os` must start with `Windows`.
* `office_bitness` must be `32-bit` or `64-bit`.
* `references` must be exactly the policy's references, in any order.
* Every other environment string must be nonempty.
* `trust_changes: true` needs a nonempty `trust_changes_detail`.
* `started_at` and `finished_at` must carry a UTC offset, and the finish
  cannot precede the start.

<a id="unavailable-record"></a>

When Excel was not run, use the same identity and time fields with
`"execution": "unavailable"` and a nonempty `availability_reason`. Set
`operator` and `environment` to `null`, `"sources"` to `[]` and `"stages"` to
`{}`.

<a id="validating-a-bundle"></a>

## 🚦 Validating a bundle

From the checkout:

```sh
python tools/check_excel_evidence.py --candidate-sha FULL_SHA \
  --evidence ../frtb-evidence-SHORTSHA/host.json \
  --output test-results/excel-evidence.json --summary test-results/excel-evidence.md
```

The candidate commit must be present in the clone; the checkout does not need
to be on it. Reports must be written outside the bundle. Exit code 0 means
the record is a consistent pass. Exit code 1 means a non-passing or invalid
record. Exit code 2 means a command or output error.

| Outcome | Meaning |
| --- | --- |
| `PASS` | A complete, consistent record in which every stage passed |
| `BUILD_FAILED` | A build failed |
| `COMPILE_FAILED` | A compile failed |
| `TEST_FAILED` | The regression test reported a failure |
| `ROUND_TRIP_FAILED` | An export differed from the source |
| `EXECUTION_TIMEOUT` | A stage was abandoned as hung |
| `INCOMPLETE` | At least one stage did not run |
| `UNAVAILABLE` | No Excel run was attempted |
| `EVIDENCE_INVALID` | A missing, malformed, contradictory or stale-source record or log |

A record can carry several outcomes, for example `COMPILE_FAILED,
INCOMPLETE`. Keep non-passing bundles too, until the finding is resolved.

## 🧱 Limits

* Source and log digests are identity controls. They do not prove what a
  workbook contained, and they do not authenticate the operator.
* The `CANDIDATE=` line is written by the recorder, or typed in a manual run. It stops a log of one
  commit from being cited, by mistake, for another; it does not stop a
  deliberate forgery.
* A pass covers the recorded host only: its Excel version, bitness and
  regional settings. It does not validate methodology (#29), regulatory
  correctness or performance.
* The manual checks of #28 recorded in `session.log` are not judged by the
  validator.
* Keep logs free of credentials, client data and unredacted screenshots; see
  [Security](../SECURITY.md).

`tests/test_excel_evidence.py` tests the validator with synthetic bundles in
a temporary Git repository. Those tests are not Excel evidence.
