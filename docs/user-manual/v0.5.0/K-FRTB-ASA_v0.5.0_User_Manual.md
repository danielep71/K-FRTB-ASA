---
title: "K-FRTB-ASA"
subtitle: "User Manual | Version 0.5.0"
author: "FRTB standardized approach for market risk in Excel VBA"
date: "Release 0.5.0, 20 December 2026"
lang: en-US
colorlinks: true
linkcolor: KBlue
urlcolor: KBlue
toc-title: "Contents"
---

> **RELEASE STATUS**\
> This manual documents **K-FRTB-ASA 0.5.0**, a prototype. It goes with the workbook `K-FRTB-ASA_0.5.0.xlsm` and the file `SHA256SUMS.txt`, which holds the SHA-256 of the workbook. The workbook was built, compiled and tested in desktop Excel before release. This manual explains the software; it does not certify it, and its results are not validated for regulatory use.

**Document purpose.** A practical operating reference for market risk analysts, validators, model developers, reviewers and educators who use the K-FRTB-ASA workbook, a Windows Excel/VBA implementation of the **alternative standardized approach for market risk** of the EU Capital Requirements Regulation as amended by CRR3 (the FRTB standardized approach). It explains how to check and open the workbook, read its cover, move around it with its **FRTB-ASA** ribbon tab and the navigation bar of every sheet, what its protection lets you change, how to set the run and the parameters, how to enter sensitivities and positions by hand or load them from CSV files, how the capital is calculated, how to read every output, its state and the `Log`, how to pass on a workbook without its portfolio data, and what the version does not cover.

**Reader convention.** `CRR` means Regulation (EU) No 575/2013 as amended by Regulation (EU) 2024/1623 (CRR3); an article cited without the name of an act is an article of the CRR. `SBM` is the sensitivities-based method, `DRC` the default risk charge, `RRAO` the residual risk add-on and `ACTP` the alternative correlation trading portfolio. Amounts are in the **reporting currency** set on `Control`, unscaled. A *row* is a row of an input sheet; a *risk factor* is what rows net into.

**Precedence.** This manual describes version 0.5.0 only. The notes of the column headers and the messages of the workbook describe what it does; the applicable legal text takes precedence over both.

\newpage


\Needspace{12\baselineskip}

# Orientation and safe use


\Needspace{9\baselineskip}

## What the workbook does

K-FRTB-ASA calculates the own funds requirement for market risk under the alternative standardized approach of the CRR (Articles 325c to 325ay), with Delegated Regulations (EU) 2022/2058 and 2026/1221, as it applies from 1 January 2027. It runs locally in desktop Excel: no add-in, no external reference, no DLL and no network access.

Its purpose is **transparent checking**. Besides the total, it writes every intermediate result: each bucket's `Kb` and `Sb`, the curvature scenario chosen and every use of the alternative `Sb`; each obligor's net jump-to-default and each bucket's hedge benefit ratio; each securitization tranche's weighted amount; and every rejected input row with its reason, which is never counted as zero. Every parameter sits on an editable `P_*` sheet next to its CRR article, and each run reports whether the parameters are still the delivered ones.

The workbook does **not** price instruments. Sensitivities, curvature risk amounts (CVRs), jump-to-default inputs, the risk weight of a securitization tranche and the residual risk category of an instrument are inputs, computed or decided upstream. You enter them on the six input sheets, by hand, by pasting, or by loading CSV files through the import sheets.


\Needspace{6\baselineskip}

### Calculation overview

\[
\mathrm{Total}=\bigl(\mathrm{SBM}\times m_{\mathrm{SBM}}+\mathrm{DRC}+\mathrm{RRAO}\bigr)\times m_{\mathrm{MR}},
\qquad
\mathrm{SBM}=\max_{s\in\{\text{low},\,\text{medium},\,\text{high}\}}\ \sum_{\text{risk classes}}\bigl(\Delta_s+\mathcal{V}_s+\mathcal{C}_s\bigr).
\]

The SBM is the largest of three correlation scenarios (Article 325h). `DRC` is the sum of three separately calculated parts, non-securitizations, securitizations not in the ACTP and the ACTP, with no diversification between them (Articles 325v(2) and 325ab(1)). The two multipliers are parameters of Delegated Regulation (EU) 2026/1221: $m_{\mathrm{SBM}}$, `SBM_MULTIPLIER` on `P_General`, is 0.9 until 31 December 2029 (Article 495s(1)); $m_{\mathrm{MR}}$, `MARKET_RISK_MULTIPLIER` on `Control`, is 1 unless an institution applies its own multiplier under Article 495v.


\Needspace{6\baselineskip}

### Intended and unintended uses

**Appropriate uses:** check an FRTB-SA figure produced elsewhere, bucket by bucket and obligor by obligor; study how netting, correlations, scenarios, the hedge benefit ratio and the multipliers act on a portfolio; test the effect of changed parameters, which the workbook reports as `MODIFIED`; teach the method on the synthetic sample portfolio.

**Not established by this version:** regulatory compliance, a verified capital figure or production readiness; the pricing of sensitivities and CVRs; the classification of instruments for the RRAO; the SEC-SA, SEC-IRBA and SEC-ERBA risk weights of securitization tranches; the COREP reporting templates; the internal model approach, the simplified standardized approach and CVA. Use synthetic or properly authorized data: the workbook keeps no audit trail of who changed what.


\Needspace{9\baselineskip}

## Version, evidence and validation boundary

Version 0.5.0 follows the CRR only. Its parameters were checked against the CRR texts on 12 December 2026. What each part has been compared with:

| Evidence | What it is | What it shows |
|:--|:--|:--|
| **Independent reference** | A separate implementation of the same rules, written from the regulatory text, run on the sample portfolio and on test cases. | The VBA reproduces every output of the reference, also with every setting switched, and rejects the same rows. Both share one reading of the CRR, so their agreement does not prove that reading. |
| **Hand-calculated cases** | Small examples worked from the CRR articles, and a spot check of the parameters against an independently typed list of the regulatory values. | That the reference and the parameters follow the text as transcribed. |
| **Implementations by others** | Comparisons with two FRTB-SA implementations written by other authors, run with their closest CRR parameters. | One misreading was found and corrected before this version (the other-sector buckets); no other defect. The CSR correlations as published, bucket 25 of the securitizations not in the ACTP, the ACTP other-sector bucket, the DRC of securitizations, the separate commodity buckets 3A and 3B and the vega table are checked only by the reference. |
| **Desktop Excel** | The workbook built from the tagged source, compiled and run in Excel 16.0, 64-bit, Windows 11, with a comma decimal separator, by an unattended check of 46 stages: 43 passed, and 3 need a person at the screen and were not run. | The sample total in Excel equals the reference; a regression test of 76 items; 20 acceptance checks of the sheets, the commands, the protection and the ribbon; the cover; the CSV import of the six example files; the flow of a user in 16 steps, with Excel calculating by hand; and the exported VBA equal to the tagged source. |

Rules that no external implementation covers are checked only against the reference, and the nine interpretations listed in *Interpretations recorded in this version* are readings that are not independently reviewed. Describe a result accordingly: **"calculated by a prototype whose outputs are reconciled with an independent reference; not validated for regulatory use"**.

The workbook delivered is a **production** build: it holds the calculation and the workbook commands, without the test modules. Its VBA was compared with the tagged source after the build, and its SHA-256 recorded. Check the SHA-256 when you receive it (see *Getting started*), and do not change its VBA code.

**What 0.5.0 brings.** The calculation and its results are those of 0.4.0. What changes is the way you work with the workbook:

* **A cover.** The workbook opens on `Cover`: the version, the scope, the state of the last run and links to start from. It warns when macros are disabled. See *Cover*.
* **The state of the outputs.** `Results`, `Out_Summary` and `Cover` say whether the outputs still match the inputs, the settings and the parameters: `CURRENT`, `OUT OF DATE` or `NONE`. **Export results** asks before it exports outputs that are out of date. See *The state of the outputs*.
* **Reset parameters** also restores the settings of `Control`, and keeps the reporting currency.
* **Clear portfolio data** empties every place where the workbook keeps rows of a portfolio, so that a copy can be passed on without them. See *Portfolio data and passing on a workbook*.
* **The production workbook** no longer shows **Run regression test**, which it cannot run.
* The confirmations of **Clear inputs**, **Clear portfolio data** and **Reset parameters** have **Cancel** as the default button.

Version 0.4.0 brought the EU CRR3 profile, the securitizations, the CSV import, the table of currencies and the comparison with the delivered parameters; all of them are in this version.

On the synthetic sample portfolio, with the delivered parameters, the total capital requirement is **3,308,488.78 EUR**.


\Needspace{9\baselineskip}

## Recommended user journey

```text
Control, P_*   settings, parameters ----------------------+
In_Delta       delta              --+                      |
In_Vega        vega               --+-- net, weight,       +--> Results
In_Curvature   CVR up, CVR down   --+   aggregate          |    Out_Summary
In_DRC         positions ------------- JTD, HBR            |    Out_RiskClass
In_DRC_SEC     securitizations ------- JTD, WtS            |    Out_Buckets
In_RRAO        notionals ------------- notional x RW       |    Out_DRC
                                                           |    Out_DRC_SEC
CSV file --> Import_*: import, validate, commit --> In_*   +--> Log
```

1. Check that the workbook you received is the released file: its SHA-256 must equal the value of `SHA256SUMS.txt`, obtained from a source you trust.
2. Keep that file unchanged as a reference copy, and work in a copy.
3. Open the copy in desktop Excel and enable macros as your policy allows. The workbook opens on `Cover`; `Home` lists every sheet. Use the navigation bar on the left of every other sheet, or the **FRTB-ASA** tab of the ribbon, to move around. The cream cells are the ones you are meant to change; every other cell is protected.
4. Run the sample portfolio once: **Run FRTB-ASA**, then compare `Out_Summary` with `Test_Expected` (see *First calculation*). `Cover` then shows the outputs as current.
5. Check the settings on `Control` and, if your rules differ, the parameters on the `P_*` sheets.
6. Replace the sample with your inputs: **Clear inputs**, then type or paste the rows, or load CSV files through the `Import_*` sheets (import, **Validate staging**, **Commit import**).
7. Press **Validate inputs** and read `Log`; correct every `ERROR` you did not intend.
8. Press **Run FRTB-ASA**. Read `Results`, then `Log`: the error and warning counts are on `Results` and `Out_Summary`. Check `PARAMETERS` on `Out_Summary`, and that the outputs are `CURRENT` before you use them.
9. Read the detail where you need it: `Out_RiskClass`, `Out_Buckets`, `Out_DRC`, `Out_DRC_SEC`.
10. Keep the evidence: **Export results** writes the outputs and the `Log` to a macro-free workbook. Archive it with your inputs, the workbook's file name and SHA-256, and your conclusions, under your organization's controls.
11. Before you pass the workbook on, remove the portfolio from a copy with **Clear portfolio data** (see *Portfolio data and passing on a workbook*).


\Needspace{9\baselineskip}

## A map of the 33 worksheets

The workbook has 32 visible sheets and one hidden sheet. `Cover` has a layout of its own; every other visible sheet has the same frame: the product name in gold on a black bar, the sheet title on a blue bar, a one-line subtitle and the table from column C. The tab color says the role.

| Sheet | Tab | Role |
|:--|:--|:--|
| `Cover` | Navy | The first sheet, where the workbook opens: the name, the version and the scope, the state of the last run, links to `Home`, `Results`, `Out_Summary` and `README`, and the entity and classification of the file. |
| `Home` | Navy | What the workbook does and does not cover, the steps of a run and every sheet with its role and a link. |
| `Control` | Gold | The run settings, `[SETTINGS]`, the identity shown on `Cover`, `[IDENTITY]`, and the buttons **Run FRTB-ASA** and **Clear outputs**. |
| `Results` | Blue | Capital by risk class, component and scenario; the binding scenario, the SBM, the three DRC parts, the RRAO, the total; the time of the run, the error and warning counts and the state of the outputs. |
| `In_Delta`, `In_Vega`, `In_Curvature` | Gold | Delta sensitivities, vega sensitivities, curvature CVRs: one row each. |
| `In_DRC` | Gold | Default risk positions of non-securitizations, one row per position of an obligor. |
| `In_DRC_SEC` | Gold | Default risk positions of securitizations, outside and in the ACTP. |
| `In_RRAO` | Gold | Gross notional of instruments with residual risks, by category. |
| `Import_Delta` to `Import_RRAO` | Purple | Six staging sheets of the CSV import: the records of a file as text, before they reach the input sheet. A run does not read them. |
| `Out_Summary` | Blue | Eighteen key results of the last run, with the error and warning counts, `PARAMETERS`, the time of the run and the state of the outputs. |
| `Out_RiskClass` | Blue | Capital per risk class, component and scenario, with the bucket count and the use of the alternative `Sb`. |
| `Out_Buckets` | Blue | `Kb`, `Sb` and the risk factors of each bucket, per risk class, component and scenario. |
| `Out_DRC` | Blue | Net long and net short per obligor; hedge benefit ratio and requirement per bucket. |
| `Out_DRC_SEC` | Blue | Net long, net short and weighted amount per securitization tranche; requirement per bucket outside the ACTP and per index in it. |
| `Log` | Blue | Every rejected row with its reason, every warning and the lines of the run. |
| `P_General`, `P_GIRR`, `P_CSR`, `P_CSR_SEC`, `P_EQ`, `P_COM`, `P_FX`, `P_DRC`, `P_RRAO` | Gold | The regulatory parameters, in tagged tables, each with its CRR reference. |
| `Test_Expected` | Green | The expected values of the sample portfolio, 76 items, with their area, description and source, to compare with the outputs by eye. |
| `README` | Navy | How to use the workbook, and the input conventions. |
| `Delivered` | Hidden | A copy of `[SETTINGS]` and of every parameter table as delivered, which each run compares with. Protected; not listed on `Home`. |

\newpage


\Needspace{12\baselineskip}

# Getting started


\Needspace{9\baselineskip}

## Supported environment

The workbook was built and tested in **desktop Excel 16.0, 64-bit, on Windows 11, with a comma decimal separator**. That is the only environment recorded. Other Excel versions, 32-bit Excel, other regional settings (a point as the decimal separator, for example), Excel for the web, Excel for Mac and other spreadsheet programs are untested. The macros need desktop Excel on Windows; without them the sheets open but nothing calculates.

The workbook needs no add-in, no extra VBA reference and no network. It uses the Aptos font; without it Excel substitutes another and some headers may not fit.


\Needspace{9\baselineskip}

## Check the delivered workbook

Download `K-FRTB-ASA_0.5.0.xlsm` and `SHA256SUMS.txt` into one folder. In PowerShell, from that folder:

```powershell
(Get-FileHash .\K-FRTB-ASA_0.5.0.xlsm -Algorithm SHA256).Hash.ToLower()
Get-Content .\SHA256SUMS.txt
```

The two values must be equal: `1fe7da49bf33ce686b8ed0da42bcd5c367be07d133e48413c567ec0aa30450cb`. If they differ, do not open the file: download it again from the release.

Windows marks a downloaded file as coming from the internet, and Excel then blocks its macros. Once the hash is right, unblock it, with `Unblock-File .\K-FRTB-ASA_0.5.0.xlsm`, or in the file's **Properties**, by ticking **Unblock**. Then open it and click **Enable Content** when Excel asks. While macros are disabled, `Cover` says so in red: *Macros are disabled: open the file again and click Enable Content.* Your organization's macro policy applies: a trusted location or a signed-macro policy may be needed.


\Needspace{9\baselineskip}

## Keep a reference copy and work in a copy

Keep the downloaded file unchanged, and work in a copy with another name. The SHA-256 is that of the file as delivered: once you save the workbook, its hash changes, and only the reference copy can be checked again. A copy also gives you the delivered inputs and parameters back at any time.

The workbook keeps a copy of the delivered parameters on its hidden sheet `Delivered`, so a copy you changed still reports which parameters differ from the delivered values (see *Delivered parameters*).


\Needspace{9\baselineskip}

## A production workbook: no regression test

The delivered workbook is a **production** build. It holds the calculation and the workbook commands, and leaves out the test modules. Two things follow:

* It has no **Run regression test**: `Control` and `Test_Expected` have no such button, and the ribbon has no **Test** group. The development build, which the tests use, has them.
* `Test_Expected` still holds the 76 expected values of the sample portfolio. Compare them with `Out_Summary` and `Out_RiskClass` by eye (see *First calculation*).


\Needspace{9\baselineskip}

## A new version, and removal

A new version is a new workbook: it is not an update of this one. To carry your inputs over, keep them as CSV files or copy the rows of the six input sheets, and paste or import them into the new workbook. Settings and parameters you changed must be entered again; the `PARAM-MODIFIED` lines on `Log` list them. Read the new version's manual for any change of columns or codes.

Nothing is installed: to remove the workbook, delete the file and the files it exported.

\newpage


\Needspace{12\baselineskip}

# First calculation: the sample portfolio


\Needspace{9\baselineskip}

## What the workbook holds when delivered

The delivered workbook holds a synthetic sample portfolio, the delivered settings and parameters, and no results: every output sheet shows *No results yet: press Run FRTB-ASA.*, and `Cover` shows *No run yet*. The sample has 95 rows:

| Sheet | Rows | What they cover |
|:--|--:|:--|
| `In_Delta` | 48 | Every risk class, including the securitizations; GIRR yield, inflation and cross-currency basis; equity spot and repo; other-sector buckets |
| `In_Vega` | 12 | Vega of every risk class |
| `In_Curvature` | 12 | CVR up and CVR down of every risk class, FX with and without the reporting currency |
| `In_DRC` | 10 | Sovereign, corporate and local-government obligors, longs and shorts, several seniorities |
| `In_DRC_SEC` | 10 | Tranches outside the ACTP, cash and not; ACTP tranches and a non-tranched hedge |
| `In_RRAO` | 3 | Exotic and other residual risks |

The sample is synthetic: it describes no real position, issuer or counterparty.


\Needspace{9\baselineskip}

## Walkthrough in Excel

1. On `Control`, check that `REPORTING_CCY` is `EUR` and the switches are as delivered (`TRUE`, `TRUE`, `FALSE`, `FALSE`, multiplier 1).
2. Press **Run FRTB-ASA**, on `Control`, on `Results` or on the ribbon. A message reports the end of the run with the total and the counts. Every output sheet and `Log` are rewritten.
3. On `Results`, the *Last run* line gives the time and *0 error(s), 0 warning(s) on Log*, and cell I1 shows `Outputs: CURRENT`. With your own inputs, a count you do not expect is the first thing to explain.
4. On `Out_Summary`, `PARAMETERS` is `AS DELIVERED`. `Cover` shows the same run: the outputs current, the time, the total of 3,308,489 rounded to the unit, 0 errors and 0 warnings, and `AS DELIVERED`.
5. Compare `Out_Summary` with `Test_Expected`:

| Item | Expected (EUR) |
|:--|--:|
| `SBM_LOW` | 3,048,780.97 |
| `SBM_MEDIUM` | 2,946,619.07 |
| `SBM_HIGH` | 2,835,768.07 |
| `SBM` (binding scenario: low) | 3,048,780.97 |
| `SBM_AFTER_MULTIPLIER` | 2,743,902.88 |
| `DRC_NONSEC` | 188,542.54 |
| `DRC_SEC_NCTP` | 271,200.00 |
| `DRC_SEC_CTP` | 27,343.37 |
| `DRC` | 487,085.91 |
| `RRAO_BEFORE_MULTIPLIER` | 77,500.00 |
| `RRAO` | 77,500.00 |
| `TOTAL_BEFORE_MULTIPLIER` | 3,308,488.78 |
| `TOTAL` | 3,308,488.78 |

`Test_Expected` holds these values to six decimals, and 63 more: the requirement of every risk class, component and scenario, which `Out_RiskClass` shows. The comparison holds only for the sample with the delivered settings and parameters.

6. Read `Out_Buckets` for one risk class, then `Out_DRC` and `Out_DRC_SEC`, to see how each figure of `Results` is built.
7. Press **Clear outputs** to empty the outputs again, or **Load sample data** later to bring the sample back after you replaced it.

\newpage


\Needspace{12\baselineskip}

# The FRTB-ASA tab and the navigation bar


\Needspace{9\baselineskip}

## Ribbon map

Every workbook has an **FRTB-ASA** tab on the ribbon. Each command has a screen tip, and all of them are disabled while a run or an import step is busy.

| Group | Command | What it does |
|:--|:--|:--|
| Run | **Run FRTB-ASA** | Reads the settings, the parameters and the six input sheets, calculates and rewrites every output sheet and `Log`. |
| Run | **Validate inputs** | Applies every rule of the run to the settings, the parameters and the input rows and rewrites `Log` with the findings and their counts, without calculating: `Results` and the `Out_*` sheets stay as they are. |
| Run | **Clear outputs** | Empties every output sheet and `Log`, keeping their headers. |
| Data | **Load sample data** | After a confirmation, rewrites the six input sheets with the sample portfolio. |
| Data | **Clear inputs** | After a confirmation, empties the six input sheets, every row below the headers, and the outputs. `Control` and the `P_*` sheets are not touched. |
| Data | **Clear portfolio data** | After a confirmation, empties the six input sheets, the six `Import_` sheets, the outputs and `Log`: every place where the workbook keeps rows of the portfolio. The settings and the parameters stay (see *Portfolio data and passing on a workbook*). |
| Data | **Reset parameters** | After a confirmation, rewrites the nine `P_*` sheets and the settings of `Control` with the delivered values. The reporting currency and the identity of `Cover` stay. |
| CSV import | **Import CSV** | A menu with one entry per kind of file, *Delta file...* to *RRAO file...*: asks for a file and stages it on its `Import_` sheet. |
| CSV import | **Validate staging** | Checks the rows of every staging sheet against the format and the rules of the run. Enabled when a staging sheet is not `EMPTY`. |
| CSV import | **Commit import** | After a confirmation, replaces the rows of the input sheets with the validated staged rows, all or nothing. Enabled when the staged rows are `VALID`. |
| CSV import | **CSV templates** | A menu with one entry per kind: saves a blank CSV file with the header line of that kind. |
| Results | **Export results** | Copies `Results`, the `Out_*` sheets and `Log`, as values with their formats, into a new macro-free workbook next to this one, named `K-FRTB-ASA results YYYY-MM-DD HHMMSS.xlsx`, and says where. Asks first when the outputs are out of date. |
| View | **Navigation bar** | Shows or hides the navigation bar on every sheet. Pressed while the bar is shown. |
| View | **Go to** | A menu of every sheet, in the sections of the navigation bar, `Cover` first. |

The production workbook has no **Test** group: its regression test is in the development build only (see *A production workbook*). The buttons on the sheets stay, so the workbook still works where a policy removes custom ribbon tabs.

The confirmations of **Clear inputs**, **Clear portfolio data** and **Reset parameters** have **Cancel** as the default button, so a key pressed by mistake changes nothing.


\Needspace{9\baselineskip}

## The navigation bar

Column A of every sheet but `Cover` holds a black bar of links. The section START, with *Cover* and *Home*, sits at the top; below it come the sections INPUTS, CSV IMPORT, PARAMETERS, OUTPUTS and TESTS & REFERENCE. A strip at the left of each entry has the color of the sheet's tab; the current sheet is the blue entry with white bold text and an amber strip. On a staging sheet the entries start below the eleven rows that stay in view.

A grey triangle at the left of cell B1 hides the bar (it points left) and, with the bar hidden, shows it again (it points right). The **Navigation bar** button of the ribbon does the same. Hiding the bar is not a change that asks to be saved.


\Needspace{9\baselineskip}

## Buttons on the sheets

Each command button sits in the title bar of the sheet it acts on, as a rounded rectangle: navy with white text for **Run FRTB-ASA**, light blue for the others.

| Sheet | Buttons |
|:--|:--|
| `Control` | **Run FRTB-ASA**, **Clear outputs** |
| `Results` | **Run FRTB-ASA**, **Clear outputs** |
| `Out_Summary`, `Out_RiskClass`, `Out_Buckets`, `Out_DRC`, `Out_DRC_SEC`, `Log` | **Clear outputs** |
| Each `Import_` sheet | **Import ... file** (of its kind), **Validate staging**, **Commit import** |

**Load sample data**, **Clear inputs**, **Clear portfolio data** and **Reset parameters** have no button, because each overwrites or deletes what you typed: run them from the ribbon. `Cover` has links, not buttons. A click shows the button pressed for about a tenth of a second before the command runs; a second click meanwhile does nothing. The message at the end of a run opens a moment after the button is back in place.


\Needspace{9\baselineskip}

## Header notes

Each column header of the six input sheets carries a note, shown when the pointer rests on it: what the column holds, which values the run accepts and the CRR article it follows. The `Status` label of each staging sheet has a note that explains every status. The `README` sheet keeps the input conventions in one place.

\newpage


\Needspace{12\baselineskip}

# What you can change: workbook protection


\Needspace{9\baselineskip}

## Protection in brief

The sheets and the workbook structure are protected **without a password**, so that a header, a table tag, an output or a sheet name is not overwritten by accident. It is not a security control: anyone can remove it.

| What | Protection |
|:--|:--|
| Cream cells | Unlocked: the `Control` settings and identity, the input rows and the values of the `P_*` sheets. |
| Input sheets below the cream rows | Unlocked in the table columns down to the last row of the sheet, so a portfolio longer than the 200 formatted rows can be typed or pasted; those rows have no fill and no data validation, and the run reads them all. |
| Input sheets | Also allow inserted rows, sorting and the autofilter. |
| Staging sheets | Every column of the table, `CSV line` included, is unlocked from the first staged row down, so a sort moves whole records; the block above the table and the header are locked. A sort is an edit. |
| Headers, tags, outputs, `Log`, `Test_Expected`, `Cover`, `Home`, `README` | Locked. |
| `Delivered` | Hidden and locked. |
| Workbook structure | Locked: a sheet cannot be added, deleted, renamed or moved. |

The commands write to locked cells themselves; you need not unprotect anything to run. The first command of a session takes a moment longer, because Excel does not keep the protection option that lets a command write in the file.


\Needspace{9\baselineskip}

## Unprotecting, and passwords

To change something locked, use **Review > Unprotect Sheet** or **Protect Workbook**; no password is asked. A renamed or deleted sheet stops the run with *Sheet not found*. If you protect a sheet or the workbook **with a password of your own**, a command stops with a message that names it: remove the password and run again.


\Needspace{9\baselineskip}

## Cell rules

The input sheets, `Control` and the `P_*` sheets have data validation: a drop-down of codes or a number check. A cell rule helps while you type; **the run stays the authority**. A pasted value bypasses a rule, and the run applies its own rules whatever the cell rules say. A rule may also be wider than the run (a bucket number that passes the cell rule may still be rejected) or only warn, as for a DRC bucket or credit quality not yet in its table, so that you can add the key to the table afterwards. Excel compares text lists with case; the run ignores case.

In the `Code | Value` tables of `Control` and the `P_*` sheets, a key typed twice turns red, also in the row below the table.

\newpage


\Needspace{12\baselineskip}

# Settings and parameters


\Needspace{9\baselineskip}

## Numbers and text

Use numeric cells for amounts and parameters: a number typed with Excel's own decimal separator keeps its value. A number held as **text** must use a point as the decimal separator, with an optional sign and exponent (`0.5`, `.5`, `-1.25e2`); the whole trimmed text must be the number. Text `0,5`, grouping (`1,000`), currency suffixes and trailing characters are rejected, not partly converted. A percentage typed as text, `80%`, is not a number. Codes and names are compared in upper case without the spaces around them: `eur` is `EUR`.


\Needspace{9\baselineskip}

## Control: run settings

| Code | Delivered | Effect |
|:-------------------------------|:-------|:-------------------------------------------|
| `REPORTING_CCY` | `EUR` | The currency of every amount; an FX sensitivity is against it (Article 325q(1)). It must be a currency of `CURRENCIES` on `P_General`. |
| `GIRR_SPECIFIED_CCY_DISCRETION` | `TRUE` | GIRR delta risk weights, including the inflation and cross-currency basis weights, divided by $\sqrt{2}$ for the most liquid currencies of `GIRR_SPECIFIED_CCY` (EUR, USD, GBP, JPY, AUD, SEK, CAD) and the reporting currency (Article 325ae(3)). Mandatory in the CRR; a setting so that other rules can turn it off. |
| `FX_SPECIFIED_PAIR_DISCRETION` | `TRUE` | The FX risk weight divided by $\sqrt{2}$ for the 202 most liquid pairs of `FX_SPECIFIED_PAIRS` (Article 325av(4)). |
| `FX_CURVATURE_DIVISOR` | `FALSE` | FX CVRs of options that do not reference the reporting currency divided by 1.5 (Article 325q(5)). |
| `FX_CURVATURE_DIVISOR_ALL` | `FALSE` | Every FX CVR divided by 1.5 (Article 325q(6)); needs supervisory approval and curvature sensitivities for every currency, which the workbook does not check. Overrides the previous setting. |
| `MARKET_RISK_MULTIPLIER` | 1 | The total is multiplied by it: 1, or the institution's own multiplier of Delegated Regulation (EU) 2026/1221, Article 495v, calibrated every three months outside the workbook. Must be greater than zero. |

A switch is `TRUE`, `FALSE` or blank (`FALSE`); `YES`, `Y`, `1`, `NO`, `N` and `0` are read too. A switch holding anything else, a blank reporting currency or a multiplier that is not a number greater than zero stops the run.

Below the settings, the table `[IDENTITY]` holds two texts that `Cover` shows at its foot, blank when delivered: `ENTITY`, the entity the results are for, and `CLASSIFICATION`, the classification of the file, such as *Internal* or *Confidential*. The run does not read them, they do not make the outputs out of date, and **Reset parameters** keeps them.


\Needspace{9\baselineskip}

## The parameter sheets

Each `P_*` sheet holds tagged tables: a cell in column C that starts with the tag in square brackets, such as `[GIRR_RW]`, the header row below it, and the data rows down to the next tag or the first blank row. The run finds a table by its tag and reads its columns by position, so do not move, rename or insert columns. Only the cream cells are meant to be changed.

| Sheet | Tables |
|:--|:--|
| `P_General` | `CORR_SCENARIOS` (the scenario transformations), `VEGA` (the option maturity correlation), `VEGA_RW` (vega risk weights; `*` stands for every other bucket), `VERTICES` (the regulatory vertices), `AGGREGATION` (`SBM_MULTIPLIER`), `CURRENCIES` (the currencies a GIRR or FX bucket may name) |
| `P_GIRR` | `GIRR_RW` (delta risk weights by tenor), `GIRR_PARAMS` (correlations, inflation and basis weights, `INFLATION_RISK_FACTOR`), `GIRR_SPECIFIED_CCY`, `GIRR_XCCY_BASES` (the admitted basis currencies, EUR and USD), `GIRR_GAMMA_PAIRS` (EUR/DKK at 80%) |
| `P_CSR` | `CSR_BUCKETS` (buckets 1 to 20 with `10A` and `10B`, risk weights, rating group), `CSR_PARAMS`, `CSR_GAMMA_SECTOR`, `CSR_GAMMA_RATING` |
| `P_CSR_SEC` | `CSR_SEC_NCTP_BUCKETS` (25 buckets), `CSR_SEC_NCTP_PARAMS` (with `OTHER_ADDED`), `CSR_SEC_CTP_BUCKETS` (18 buckets), `CSR_SEC_CTP_PARAMS`, `CSR_SEC_CTP_GAMMA_RATING` |
| `P_EQ` | `EQ_BUCKETS` (13 buckets, spot and repo weights), `EQ_PARAMS`, `EQ_GAMMA` |
| `P_COM` | `COM_BUCKETS` (1 to 11 with `3A` and `3B`, weights, commodity correlation, `RHO_TENOR_DIVISOR`), `COM_PARAMS` (with `SPOT_VERTEX`), `COM_GAMMA` |
| `P_FX` | `FX_PARAMS` (risk weight, correlation, `FIRST_ORDER_CROSSES`), `FX_RW_PAIRS` (EUR/DKK at 2.25%), `FX_SPECIFIED_PAIRS` |
| `P_DRC` | `DRC_RW` (risk weight by credit quality), `DRC_SENIORITY` (rank and LGD), `DRC_PARAMS` (maturity scaling, `EQUITY_ANY_MATURITY`), `DRC_BUCKETS`, `DRC_SEC_PARAMS` (`RW_FACTOR`, `ACTP_NEGATIVE_FACTOR`), `DRC_SEC_BUCKETS` (45 buckets) |
| `P_RRAO` | `RRAO_RW` (risk weight and multiplier of each category) |

A table the run cannot read **stops the run**: a missing tag, a blank key, a blank row with values below it, a number that is blank or not a number, a switch that is not a flag, a key on two rows of a table of weights, buckets or correlations, a correlation matrix without enough columns, `MIN_MATURITY` above `MAX_MATURITY`, a currency of a GIRR or FX table missing from `CURRENCIES`. `Log` then has one `RUN-FAILED` line whose message names the table and its sheet, and `Results` shows *Run failed (see the Log sheet)*. In a `Code | Value` table a key on two rows keeps its first value, with the warning `PARAM-DUPLICATE-KEY`.


\Needspace{9\baselineskip}

## Delivered parameters

Every regulatory value is a cell that can be edited, so a run could leave the delivered CRR3 values without any sign. Each run and each **Validate inputs** therefore compares `[SETTINGS]` and every parameter table with the copy on the hidden sheet `Delivered`:

* each row whose values differ gives one `WARN` line on `Log`, `PARAM-MODIFIED`, with the key, each column that differs, its value and the delivered value, for example `[SETTINGS] row MARKET_RISK_MULTIPLIER: Value is 1.5 (delivered 1)`;
* a row the delivered table does not have gives `PARAM-ADDED`, and a delivered row that is missing gives `PARAM-REMOVED`;
* a row of a correlation matrix moved to another position differs too, since the columns follow the order of the rows;
* only the columns the run reads are compared, not descriptions or references; numbers by value, flags by meaning, texts in upper case;
* `REPORTING_CCY` is a choice of the run and is not compared.

`PARAMETERS` on `Out_Summary` is then `AS DELIVERED`, `MODIFIED`, or `NOT COMPARED` when a delivered copy is missing. A modified profile is a legitimate use, for a what-if or another set of rules: the warnings do not stop the run, but a result with `MODIFIED` is not the delivered CRR3 profile, and should be labeled so.

**Reset parameters** writes the delivered values back on the nine `P_*` sheets and on the settings of `Control`: the four switches and `MARKET_RISK_MULTIPLIER`. It asks first, with **Cancel** as the default button. `REPORTING_CCY` is a choice of the run and stays, unless the delivered `CURRENCIES` table does not list it: then it is `EUR` again, and a message says so. A run after it reports `PARAMETERS` = `AS DELIVERED`.


\Needspace{9\baselineskip}

## Currencies

A GIRR or FX bucket, the reporting currency and every currency of the GIRR and FX parameter tables must be in `CURRENCIES` on `P_General`: the active currencies of ISO 4217 (list of 17 September 2026), without fund codes, precious metals, units of account and test codes, plus `BGN` and `HRK`, which Delegated Regulation (EU) 2022/2058 still names. A row whose bucket is not in the table, such as a mistyped `EUT`, is rejected (`SBM-BUCKET-INVALID`) instead of becoming a bucket of its own. A code that ISO 4217 does not assign can be added as a row; note that an offshore code added this way, such as `CNH`, becomes a bucket of its own, while the CRR treats onshore and offshore variants as one risk factor (Article 325q(4)): enter `CNY` for both.

\newpage


\Needspace{12\baselineskip}

# Enter sensitivities


\Needspace{9\baselineskip}

## Rows the run reads

Each input sheet has its header in row 5 and its first data row in row 6. The run reads down to the first row whose first two columns, `ID` and the column after it, are both blank; rows below such a gap are **not read**. The workbook formats 200 rows; the run reads further when the rows continue without a gap. Rows with the same risk factor are netted before they are weighted (Article 325f(5)).

A row that breaks a rule is **rejected**: it adds nothing to any result, and `Log` has one `ERROR` line with the sheet, the row, its `ID`, the code of the rule, the column and a message. A warning keeps the row. Neither stops the run: check the counts after every run. `ID` and `Comment` are free text that the run does not read.


\Needspace{9\baselineskip}

## In_Delta

| Column | Holds |
|:--|:--|
| `ID` | A free label of the row. |
| `Risk class` | `GIRR`, `CSR_NS`, `CSR_SEC_NCTP`, `CSR_SEC_CTP`, `EQ`, `COM` or `FX`. |
| `Bucket` | GIRR and FX: the ISO currency code, one for every variant of a currency (`KRW`, not `KRO`). `CSR_NS` 1 to 20, with bucket 10 entered as `10A` (credit quality step 1) or `10B` (steps 2 to 3); `CSR_SEC_NCTP` 1 to 25; `CSR_SEC_CTP` 1 to 18; `EQ` 1 to 13; `COM` 1 to 11 with `3A` (EU ETS carbon trading) and `3B` (other carbon trading). A bucket number is a number, not text. |
| `Qualifier` | GIRR yield: the curve name; `XCCY`: the currency the basis is over, `EUR` or `USD`, never the bucket's own; inflation: not read. `CSR_NS` and `EQ`: the issuer or index. `CSR_SEC_NCTP`: the tranche. `CSR_SEC_CTP`: the issuer of an underlying exposure. `COM`: the commodity. FX: the currency. |
| `Sub-type` | GIRR: `YIELD` (blank), `INFLATION` or `XCCY`. CSR classes: `BOND` (blank) or `CDS`. `EQ`: `SPOT` (blank) or `REPO`. `COM`: the delivery location, free text. FX: none. |
| `Tenor` | Years, on a regulatory vertex: GIRR yield 0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30; CSR classes 0.5, 1, 3, 5, 10; COM 0.25 to 30. Not read for GIRR inflation and cross-currency basis, EQ and FX. Map other maturities to the vertices before entry. |
| `Sensitivity` | In the reporting currency, as Article 325r defines it: GIRR and CSR, the present value change for 1 bp divided by 0.0001; EQ, COM and FX, the change for a 1% relative shift divided by 0.01. |
| `Comment` | Free text. |

A commodity row with a tenor of 0 or none is a spot sensitivity: it goes to the vertex `SPOT_VERTEX` names on `P_COM`, 0.25 years, with the warning `SBM-COM-SPOT-VERTEX`. A `CSR_NS` delta row in bucket 10 without `A` or `B` is rejected (`SBM-CSR-SUBBUCKET`). An FX row whose bucket is the reporting currency is rejected (`SBM-FX-REPORTING-CCY`).


\Needspace{9\baselineskip}

## In_Vega

The columns of `In_Delta`, with `Option maturity (years)` and `Underlying maturity (years)` in place of `Tenor`. The sensitivity is **vega times implied volatility** (Article 325s), in the reporting currency.

* The option maturity is a vega vertex: 0.5, 1, 3, 5 or 10 years.
* The underlying maturity is for GIRR yield only, on the same grid; it is blank on every other row. GIRR inflation and cross-currency basis take the option maturity only, and a row of either with an underlying maturity is rejected.
* The sub-type names the delta risk factor: GIRR `YIELD` (or blank), `INFLATION` or `XCCY`; CSR `BOND` or `CDS`, merged per name or tranche; EQ `SPOT` or blank (`REPO` has no vega); COM the delivery location; FX none.
* An ACTP tranche without an implied volatility has no vega row; its delta and curvature still apply.


\Needspace{9\baselineskip}

## In_Curvature

The columns `Risk class`, `Bucket`, `Qualifier`, `Sub-type`, `CVR up`, `CVR down` and `References reporting ccy`. Enter **one row per curvature risk factor, net across instruments**: one per currency for GIRR (all curves shifted together; no inflation or basis curvature), one per issuer for `CSR_NS` and `CSR_SEC_CTP` and one per tranche for `CSR_SEC_NCTP` (bond and CDS curves together; rows with the same qualifier net into one), one per issuer for EQ, one per commodity (all delivery locations together), one per currency for FX.

CVRs are **positive for a loss**, after the prescribed shock and with the delta effect removed (Article 325g):

\[
\mathrm{CVR}^{+}_k=-\sum_i\Bigl[V_i\bigl(x_k^{RW+}\bigr)-V_i(x_k)-RW_k\,s_{ik}\Bigr],\qquad
\mathrm{CVR}^{-}_k=-\sum_i\Bigl[V_i\bigl(x_k^{RW-}\bigr)-V_i(x_k)+RW_k\,s_{ik}\Bigr].
\]

| Risk class | Shock to the curvature risk factor | Delta removed for each instrument |
|:--|:--|:--|
| FX, EQ | A relative shift equal to the delta risk weight (Article 325ax(5)) | Its delta sensitivity to the risk factor |
| GIRR, CSR | A parallel shift of every tenor of every curve of the risk factor by the highest delta risk weight of the bucket; for GIRR, the 0.25-year weight (Article 325ax(6)) | The sum of its delta sensitivities to all tenors of those curves |
| COM | Every tenor price times $(1+RW)$ up and $(1-RW)$ down, with the weight of the commodity's bucket (Article 325ax(6)) | The sum of its delta sensitivities to all tenors and delivery locations |

* **FX.** Enter CVRs **before** any division by 1.5: the workbook applies the divisor of `Control`. `References reporting ccy` is `TRUE` for options that reference the reporting currency, which the divisor of Article 325q(5) does not reduce; use up to two rows per currency, one with `TRUE` and one without. It is read for FX only.
* **CSR floor.** When the downward shock would make a credit spread negative, the floor at zero and its risk-weight cap are applied upstream.
* **$\sqrt{2}$.** Whether the $\sqrt{2}$ divisions of the GIRR and FX risk weights also reduce the curvature shock is not settled by the text; the workbook takes no position, and the upstream pricing should follow your supervisor's reading.
* The shocks do not depend on the correlation scenario; only the aggregation does.


\Needspace{9\baselineskip}

## Coding the CSR securitization classes

* **`CSR_SEC_NCTP`** (not in the ACTP): the qualifier names the tranche, and two rows with the same qualifier are the same tranche. The CRR treats two positions as one tranche when they overlap by more than 80% in notional terms (Article 325an(1)); that test is yours. The bucket, 1 to 25, comes from the credit quality and the sector of the tranche (Article 325am, Table 7); a tranche that fits no sector goes to bucket 25.
* **`CSR_SEC_CTP`** (in the ACTP): a row stands for the credit spread of one underlying name; the qualifier names the issuer. The bucket, 1 to 18, comes from the credit quality and sector of the issuer (Article 325ak, Table 6); one that fits no sector goes to bucket 18. ACTP positions also bear a residual risk (Article 325u(2)(b)(ii)): enter it on `In_RRAO` under `OTHER`; the hedges do not.

\newpage


\Needspace{12\baselineskip}

# Enter default risk and residual risk positions


\Needspace{9\baselineskip}

## In_DRC: non-securitizations

| Column | Holds |
|:--|:--|
| `Obligor` | The obligor; required. A short offsets a long of the same obligor when its seniority is equal or lower (Article 325x(1)). |
| `Bucket` | `CORP`, `SOV` or `LGM` (local governments and municipalities). An obligor belongs to one bucket. |
| `Credit quality` | `CQS1` to `CQS6` (credit quality step), `UNRATED`, `DEFAULTED`, or `ZERO_RW` for an exposure with a 0% risk weight under the standardized approach for credit risk (Article 325y(2)). Rating letters such as `AAA` are rejected. |
| `Seniority` | `EQUITY`, `NON_SENIOR`, `SENIOR` or `COVERED`: the rank and the LGD, 100%, 100%, 75%, 25% (Article 325w). |
| `Notional` | Signed, in the reporting currency: positive for a long, negative for a short. |
| `Market value` | Signed market value in the reporting currency. |
| `Maturity` | Years, for the maturity scaling; blank counts as one year. Cash equity (`EQUITY`): three months (0.25) or at least one year, or the row is rejected, unless `EQUITY_ANY_MATURITY` on `P_DRC` is `TRUE`. |
| `LGD` | Optional override of the LGD, as a fraction (`0.75`); blank takes the LGD of the seniority. |

An obligor whose positions name different buckets is rejected with all its positions (`DRC-OBLIGOR-SPLIT`). An obligor whose positions differ in credit quality takes the worst one, with a warning (`DRC-OBLIGOR-QUALITIES`).


\Needspace{9\baselineskip}

## In_DRC_SEC: securitizations

| Column | Holds |
|:--|:--|
| `Portfolio` | `NCTP`, a securitization not in the ACTP, or `CTP`, a position of the ACTP: a tranche, its hedges, or a non-tranched hedge such as an index or a single-name CDS. |
| `Pool` | The securitized pool, or for the ACTP the index and its series; required. Positions offset only within one pool, tranche and product. |
| `Tranche` | The tranche, for example its attachment and detachment points; required for a tranched product, blank for a non-tranched one. |
| `Bucket` | `NCTP`: a bucket of `DRC_SEC_BUCKETS` on `P_DRC`, `CORPORATE` or an asset class and region such as `RMBS_EUROPE` (Article 325aa(4)). `CTP`: the index, free text. |
| `Product` | `TRANCHED` (blank) or `NON_TRANCHED`, a hedge of the ACTP that is not tranched. A position outside the ACTP is tranched. |
| `Risk weight` | Tranched product: the risk weight of the tranche in the non-trading book, as a fraction (`0.20`), with a maturity of one year under the SEC-IRBA and SEC-ERBA (Article 325aa(2)). The workbook does not run the SEC-SA, SEC-IRBA or SEC-ERBA. Blank for a non-tranched product. |
| `Credit quality` | Non-tranched product of the ACTP: a credit quality of `DRC_RW`, which sets its weight. Blank otherwise. |
| `Market value` | Signed, in the reporting currency; it is the jump-to-default. |
| `Maturity` | Years, for the maturity scaling; blank counts as one year. |
| `Cash` | `Y` for a cash position, `N` or blank otherwise. Not read in the ACTP. |

A group (portfolio, pool, tranche and product) whose positions name more than one bucket is rejected with all its positions (`DRC-SEC-GROUP-SPLIT`); positions of a group with different risk weights take the highest, with a warning (`DRC-SEC-GROUP-WEIGHTS`). Whether two positions are really the same tranche of the same exposures (Article 325z(2)) is yours to decide when you fill the pool and the tranche.


\Needspace{9\baselineskip}

## In_RRAO: residual risks

| Column | Holds |
|:--|:--|
| `Category` | A category of `RRAO_RW` on `P_RRAO` (see the table below). |
| `Gross notional` | The gross notional in the reporting currency, zero or more (Article 325u(3)). |

| Category | RW | Multiplier | Rule |
|:--|--:|--:|:--|
| `EXOTIC` | 1.0% | 1 | An exotic underlying (Article 325u(3)) |
| `OTHER` | 0.1% | 1 | Other residual risks (Article 325u(3)) |
| `REALIZED_VOL` | 1.0% | 0 | Instruments referencing future realized volatility: Delegated Regulation (EU) 2026/1221, Article 495p(a), until 31 December 2029 |
| `BERMUDAN` | 0.1% | 0 | Options exercisable on a finite set of dates: Article 495p(b), until 31 December 2029 |
| `CMS_SPREAD` | 0.1% | 0 | Options on the difference of two CMS rates in one currency: Article 495p(c), until 31 December 2029 |
| `EXOTIC_HEDGE`, `OTHER_HEDGE` | 1.0%, 0.1% | 0 | Hedges of positions with residual risks of the same type, with the permission of Article 325u(4a), until 31 December 2032 |

The category is your decision: the workbook does not classify instruments and does not check the permission of Article 325u(4a). The rows with a multiplier of 0 add nothing to `RRAO`, but they count in `RRAO_BEFORE_MULTIPLIER`, so their calculated requirement stays visible. When a transitional rule ends, set the multiplier of its category to 1 on `P_RRAO`.

\newpage


\Needspace{12\baselineskip}

# Load inputs from CSV files


\Needspace{9\baselineskip}

## What an import does

An input sheet can be filled from a CSV file instead of being typed or pasted: one file per input sheet. The rows reach the input sheet in three steps, so that nothing unchecked replaces your inputs:

1. **Import**: the file is read and its records are written, as text, on the staging sheet of its kind. The input sheets stay as they are.
2. **Validate staging**: the staged rows of every staging sheet are checked against the file format and the rules of the run, with the parameters of the workbook. Nothing reaches an input sheet.
3. **Commit import**: after a confirmation, the validated rows replace the rows of the input sheets of the staged kinds, all or nothing, and the outputs are cleared. Then press **Run FRTB-ASA**.

A run never reads a staging sheet.


\Needspace{9\baselineskip}

## The six files

| Kind | Staging sheet | Input sheet |
|:--|:--|:--|
| Delta | `Import_Delta` | `In_Delta` |
| Vega | `Import_Vega` | `In_Vega` |
| Curvature | `Import_Curvature` | `In_Curvature` |
| DRC | `Import_DRC` | `In_DRC` |
| DRC_SEC | `Import_DRC_SEC` | `In_DRC_SEC` |
| RRAO | `Import_RRAO` | `In_RRAO` |

The header line of each kind:

```text
Delta      ID;RiskClass;Bucket;Qualifier;SubType;Tenor;Sensitivity;Comment
Vega       ID;RiskClass;Bucket;Qualifier;SubType;OptionMaturity;
             UnderlyingMaturity;Sensitivity;Comment
Curvature  ID;RiskClass;Bucket;Qualifier;SubType;CVR_Up;CVR_Down;
             RefReportingCcy;Comment
DRC        ID;Obligor;Bucket;CreditQuality;Seniority;Notional;MarketValue;
             Maturity;LGD;Comment
DRC_SEC    ID;Portfolio;Pool;Tranche;Bucket;Product;RiskWeight;CreditQuality;
             MarketValue;Maturity;Cash;Comment
RRAO       ID;Category;GrossNotional;Comment
```

Each header is one line in the file; it is wrapped here to fit the page.

The **CSV templates** menu of the ribbon saves a file with the header line of a kind, `K-FRTB-ASA_<kind>_template.csv`, to start from. Each column holds what the column of the same meaning on the input sheet holds.


\Needspace{9\baselineskip}

## CSV file format

| Item | Rule |
|:--|:--|
| Encoding | UTF-8, with or without a byte order mark; any other encoding is refused, not guessed. |
| Delimiter | Semicolon `;`. A header that is one field holding a comma or a tab is refused. |
| Decimal separator | Point `.`; no thousands separator. The regional settings of the computer play no part. |
| Quoting | A field that holds `;`, `"` or a line end is quoted with `"`, and a `"` inside it is doubled. |
| Line end | CRLF or LF; the last line end is optional. |
| Header | One line with the field names above, with their case; every column exactly once, in any order. |
| Size | At most 64 MiB and 100,000 records. |
| Text | At most 500 characters; no control character; a text cannot start with `=`, `+`, `-` or `@`, so that no value becomes a formula. |
| Number | An optional minus sign, digits without a leading zero or plus sign, an optional decimal part and exponent, at most 15 significant digits. |
| Code | Exactly one of the values of the column: `RiskClass` and `RefReportingCcy`, with case. |
| Empty field | Allowed in an optional column; a required column needs a value. |

Excel saves a *CSV UTF-8* file with the list separator and the decimal separator of the regional settings, a comma in some locales and a semicolon in others: check both in the file before you import it.


\Needspace{9\baselineskip}

## Import a file

Choose **Import CSV** on the ribbon, then the kind, or press **Import ... file** on the staging sheet of that kind, and pick the file. The import shows the first ten findings of the file:

* a **structural** finding (wrong encoding or delimiter, a missing, unknown or repeated column, a record with another number of fields, a file too large) means the file cannot be read: nothing is staged;
* a **value** finding (a required field empty, a number or a code not of the format, a text that starts with `=`) is about one field: the records are staged with their findings, and the validation lists them again.

Each record goes to one row of the staging sheet, from row 12, every value as text, exactly as the file holds it (`007` stays `007`). The first column, `CSV line`, is the line of the record in the file. A blank record is not staged. The block above the table says what was loaded:

| Row | Label | Value |
|:--|:--|:--|
| 5 | File | The name of the file loaded last |
| 6 | Loaded | The time of the load |
| 7 | Records | The records staged |
| 8 | Status | The status of the staged rows (see below) |
| 9 | Fingerprint | Sixteen hexadecimal digits that change with any staged value; `Validation`, to the right, holds that of the last validation or commit |

Importing a file again replaces the staged rows. Rows you changed on the staging sheet since their load are replaced only after a confirmation, whose default answer is **No**.


\Needspace{9\baselineskip}

## Staging statuses

| Status | Meaning | Next step |
|:--|:--|:--|
| `EMPTY` | No row | Import a file |
| `LOADED` | The rows of the file loaded last | **Validate staging** |
| `EDITED` | The rows changed since the load | **Validate staging**, or import again |
| `VALID` | The last validation found no error | **Commit import** |
| `INVALID` | The last validation found errors, listed on `Log` | Correct them, then validate again |
| `OUT OF DATE` | The rows, the input sheets or the parameters changed since the validation | **Validate staging** |
| `COMMITTED` | The rows are on the input sheet | **Run FRTB-ASA** |

The workbook has no event code, so a status changes when a command runs, not when you type. After an edit, **Commit import** may stay enabled until you click it; the commit then finds the change, refuses and asks for a new validation.


\Needspace{9\baselineskip}

## Correct and validate the staged rows

You can correct a staged value in its cell, sort the rows, insert a row or delete one; every such change makes the status `EDITED`, or `OUT OF DATE` after a validation. Keep the values as text, and do not enter a formula: a staged cell with a formula is refused.

**Validate staging** checks every staging sheet with rows together:

1. every staged value again with the checks of a file (the same `CSV-` codes), since a cell may have been corrected by hand;
2. the settings and the parameters, as a run reads them: a table that would stop a run is one `IMPORT-PARAMETERS` error, and the rules of the run are not applied;
3. the other rows with the rules of the run, as **Validate inputs** does: the same codes and messages, such as `SBM-GIRR-TENOR` or `DRC-OBLIGOR-SPLIT`.

Every finding is a line of `Log` with the origin `IMPORT`, the staging sheet and its row as source (`Import_Delta row 12`), the message followed by the CSV line, and a link to the cell in `Reference`. An error fills its cell red and a warning amber; the marks of the previous validation are removed first. A warning, such as the spot commodity vertex, does not block the commit. Each staging sheet with rows becomes `VALID` or `INVALID`.


\Needspace{9\baselineskip}

## Commit import

**Commit import** is enabled when at least one staging sheet is `VALID` and every other one with rows is `VALID` too. It first asks for a confirmation, with **Cancel** as the default answer, naming each input sheet and what happens to it, for example *In_Delta: its 48 rows replaced by the 3 staged rows of Import_Delta*, or *In_Vega: left as it is; Import_Vega holds no rows*. Then:

* each staged text becomes the value a person types in its column: a number, read with a point as decimal separator; `TRUE` or `FALSE` for `References reporting ccy`; a numeric bucket as a number; every other code and text as text;
* the rows of each input sheet with a staged kind are replaced as a whole, and the rows below them cleared; the formats and the cell rules of the input rows stay;
* every written cell is read back and compared; a difference puts every input sheet back as it was;
* each committed staging sheet becomes `COMMITTED`, and the outputs are cleared with the note *No results yet: the input sheets changed with a commit of the import; press Run FRTB-ASA.*

An input sheet whose staging sheet is empty stays as it is. A commit calculates nothing: press **Run FRTB-ASA** after it.


\Needspace{9\baselineskip}

## CSV finding codes

| Code | Kind | Meaning |
|:--|:--|:--|
| `CSV-TOO-LARGE` | Structural | The file is above 64 MiB |
| `CSV-ENCODING` | Structural | Not UTF-8, a second byte order mark, or a NUL character |
| `CSV-SYNTAX` | Structural | A quoted field not closed, text after a closing quote, a quote inside an unquoted field, a carriage return without line feed |
| `CSV-EMPTY` | Structural | No header line |
| `CSV-DELIMITER` | Structural | The header is one field holding a comma or a tab |
| `CSV-HEADER-DUPLICATE`, `-UNKNOWN`, `-MISSING` | Structural | A column repeated, unknown or missing |
| `CSV-TOO-MANY-RECORDS` | Structural | More than 100,000 records |
| `CSV-FIELD-COUNT` | Structural | A record with another number of fields than the header |
| `CSV-BLANK-RECORD` | Value | A record with only empty fields |
| `CSV-CONTROL` | Value | A control character, such as a line break, in a value |
| `CSV-TOO-LONG` | Value | A value above 500 characters |
| `CSV-REQUIRED` | Value | A required field is empty |
| `CSV-SPACES` | Value | A number or a code with spaces around it |
| `CSV-FORMULA` | Value | A text that starts with `=`, `+`, `-` or `@` |
| `CSV-NUMBER` | Value | Not a number of the format |
| `CSV-CODE` | Value | Not one of the values of its column |

\newpage


\Needspace{12\baselineskip}

# Calculation anatomy


\Needspace{9\baselineskip}

## Sensitivities-based method: delta and vega

Rows with the same risk factor are netted. Each net sensitivity is weighted, $WS_k=RW_k\,s_k$, with the risk weight of its risk factor, divided by $\sqrt{2}$ where a setting says so. Within a bucket, and then across buckets (Article 325f):

\[
K_b=\sqrt{\max\Bigl(0,\ \sum_k WS_k^2+\sum_k\sum_{l\neq k}\rho_{kl}\,WS_k\,WS_l\Bigr)},\qquad
S_b=\sum_k WS_k,
\]
\[
\text{Charge}=\sqrt{\sum_b K_b^2+\sum_b\sum_{c\neq b}\gamma_{bc}\,S_b\,S_c}.
\]

If the sum under the square root across buckets is negative, the alternative

\[
S_b=\max\Bigl(\min\bigl(\textstyle\sum_k WS_k,\ K_b\bigr),\ -K_b\Bigr)
\]

is used for every bucket (Article 325f(8)); `Out_Buckets` marks those rows `ALT_SB` and `Out_RiskClass` shows `Y` under *Alternative Sb used*.

**Other-sector buckets** (CSR 18, ACTP 18, equity 11) take $K_b=\sum_k|WS_k|$, without diversification, and a correlation of 0% with every other bucket; `Out_Buckets` marks them `OTHER`. **Bucket 25 of `CSR_SEC_NCTP`** is also a simple sum, and is added to the requirement of the risk class **outside** the square root (Article 325ao(2)); it is marked `OTHER;ADDED`. `OTHER_ADDED` on `P_CSR_SEC` holds that choice.

Vega takes the delta buckets and their cross-bucket correlations. Within a bucket, the vega correlation is the product of the option maturity correlation, $\rho=\exp\bigl(-1\%\,|T_k-T_l|/\min(T_k,T_l)\bigr)$, and the correlation of the underlying, capped at 1. Vega risk weights are on `VEGA_RW`: 100%, and 77.78% for equity large cap and indices (buckets 1 to 8, 12 and 13).


\Needspace{9\baselineskip}

## Curvature

For each bucket and each direction (Article 325g):

\[
K_b^{\pm}=\sqrt{\max\Bigl(0,\ \sum_k\max(\mathrm{CVR}^{\pm}_k,0)^2+\sum_k\sum_{l\neq k}\rho_{kl}\,\mathrm{CVR}^{\pm}_k\,\mathrm{CVR}^{\pm}_l\,\psi\Bigr)},\qquad
K_b=\max\bigl(K_b^{+},K_b^{-}\bigr),
\]

with $\psi=0$ when both CVRs are negative, otherwise 1. The bucket takes the direction with the larger $K_b$ (on a tie, up if $\sum\mathrm{CVR}^{+}>\sum\mathrm{CVR}^{-}$), marked `UP` or `DOWN` on `Out_Buckets`; $S_b$ is the sum of the CVRs of that direction. Across buckets the formula of delta applies, with $\psi(S_b,S_c)$ and under a floor at zero. Curvature correlations are the delta correlations squared.


\Needspace{9\baselineskip}

## Correlation scenarios and the SBM

Every correlation, after squaring for curvature, is transformed per scenario (Article 325h(2)): **high** $\min(1.25\rho,\,1)$, **medium** $\rho$, **low** $\max(2\rho-1,\,0.75\rho)$. Each scenario gives a requirement per risk class and component; their sum over risk classes is the scenario total, and the SBM is the largest of the three. On a tie, the scenario is reported in the order low, medium, high: the capital is the same, and `Results` notes the tie.


\Needspace{9\baselineskip}

## Risk weights and correlations at a glance

| Risk class | Risk weights | Within a bucket | Across buckets |
|:--|:--|:--|:--|
| GIRR | 1.7% to 1.1% by tenor; inflation and basis 1.6%; divided by $\sqrt{2}$ for the most liquid currencies and the reporting currency | $\max(\exp(-3\%\,|T_k-T_l|/\min),\,40\%)$; 99.9% across curves; inflation and yield 40%; basis 0% | 50%; EUR/DKK 80% |
| CSR_NS | 0.5% to 12% by bucket; bucket 10: 1.5% (`10A`), 2.5% (`10B`) | name 35% (indices 80%) × tenor 65% × basis 99.9% | rating factor × sector (Table 5) |
| CSR_SEC_NCTP | 0.8% to 3.5% by bucket | tranche 40% × tenor 80% × basis 99.9% | 0%; bucket 25 added outside |
| CSR_SEC_CTP | 2% to 16% by bucket | name 35% × tenor 65% × basis 99% | rating factor × sector |
| EQ | spot 15% to 70%; repo spot/100 | 15%, 25%, 7.5%, 12.5% or 80% by bucket; spot and repo 99.9% | 15%; 0% with 11; 75% between 12 and 13; 45% between 12 or 13 and 1 to 10 |
| COM | 20% to 80%; `3A` 40%, `3B` 60% | commodity × tenor 99% × location 99.9%; tenor of `3A` 99%/99.1% until 2029 | 20%; 0% with 11 |
| FX | 15%; divided by $\sqrt{2}$ for the most liquid pairs; EUR/DKK 2.25% | one risk factor per bucket | 60% |

The exact values are on the `P_*` sheets, next to their articles.


\Needspace{9\baselineskip}

## Default risk charge, non-securitizations

1. **Gross jump-to-default** per position (Article 325w): $\mathrm{JTD}=\mathrm{LGD}\times\text{notional}+(\text{market value}-\text{notional})$, floored at zero for a long and capped at zero for a short.
2. **Maturity scaling** (Article 325x): times $\min(\max(M,0.25),1)$.
3. **Netting per obligor**: a short offsets a long when it ranks the same or lower; shorts are applied from the most junior rank upward.
4. **Per bucket** (Article 325y): the hedge benefit ratio $\mathrm{HBR}=\sum\text{net long}/(\sum\text{net long}+\sum|\text{net short}|)$ and
\[
\mathrm{DRC}_b=\max\Bigl(\sum RW\times\text{net long}-\mathrm{HBR}\times\sum RW\times|\text{net short}|,\ 0\Bigr).
\]
5. `DRC_NONSEC` is the sum of the buckets. Risk weights: `CQS1` 0.5%, `CQS2` 3%, `CQS3` 6%, `CQS4` 15%, `CQS5` 30%, `CQS6` 50%, `UNRATED` 15%, `DEFAULTED` 100%, `ZERO_RW` 0% (whose net JTD still counts in the hedge benefit ratio).


\Needspace{9\baselineskip}

## Default risk charge, securitizations

1. **Jump-to-default** per position: its signed market value times the maturity scaling (Articles 325z and 325ac).
2. **Netting**: positions net within one portfolio, pool, tranche and product.
3. **Risk weight**: for a tranche, `RW_FACTOR` (8%) times the tranche risk weight you entered; for a non-tranched ACTP product, the weight of its credit quality.
4. **Cap** (Article 325aa(3)): outside the ACTP, a tranche whose positions are all cash weighs at most the absolute value of its net market value; `Out_DRC_SEC` marks it `Capped`.
5. **Outside the ACTP**, per bucket of `DRC_SEC_BUCKETS`, the formula of the non-securitizations with the ratio `WtS`; `DRC_SEC_NCTP` is the sum of the buckets.
6. **In the ACTP**, each index is a bucket; `WtS` is that of the whole ACTP, and $\mathrm{DRC}_b$ is not floored. The total is
\[
\mathrm{DRC}_{\mathrm{CTP}}=\max\Bigl(\sum_b\bigl(\max(\mathrm{DRC}_b,0)+0.5\times\min(\mathrm{DRC}_b,0)\bigr),\ 0\Bigr),
\]
with 0.5 the parameter `ACTP_NEGATIVE_FACTOR` (Article 325ad(4)).


\Needspace{9\baselineskip}

## Residual risk add-on and total

$\mathrm{RRAO}=\sum\text{gross notional}\times RW\times\text{multiplier}$, with the weight and the multiplier of the row's category. Then:

\[
\mathrm{Total}=\bigl(\mathrm{SBM}\times\mathtt{SBM\_MULTIPLIER}+\mathrm{DRC}_{\mathrm{NONSEC}}+\mathrm{DRC}_{\mathrm{SEC\_NCTP}}+\mathrm{DRC}_{\mathrm{SEC\_CTP}}+\mathrm{RRAO}\bigr)\times\mathtt{MARKET\_RISK\_MULTIPLIER}.
\]

A run stops when a multiplier is missing, not a number, zero or negative.


\Needspace{9\baselineskip}

## Interpretations recorded in this version

Where the CRR leaves a choice, version 0.5.0 implements the readings below. They are not independently reviewed. Each is either a parameter or an input you control, or a fixed rule stated here.

1. **GIRR $\sqrt{2}$.** The division of Article 325ae(3) applies to the inflation and cross-currency basis weights too, not only to the tenor weights. The reporting currency stands for the domestic currency.
2. **Covered bonds.** Third-country covered bonds in CSR bucket 10 are entered as `10A` or `10B` by credit quality step; an unrated covered bond in bucket 4 is your choice under Article 325ah(3).
3. **FX curvature divisor.** `FX_CURVATURE_DIVISOR` reduces only the rows not flagged as referencing the reporting currency; `FX_CURVATURE_DIVISOR_ALL` reduces all of them.
4. **DRC obligors.** An obligor split across buckets is an input error; differing credit qualities resolve to the worst, with a warning; a blank maturity is one year; a cash equity maturity other than 0.25 or at least one year is rejected unless `EQUITY_ANY_MATURITY` is `TRUE`.
5. **Scenario ties** resolve in the order low, medium, high, as a reporting convention.
6. **Curvature risk weights** are not applied by the workbook: CVRs are inputs from the upstream pricing.
7. **Securitizations not in the ACTP.** The tranche is the qualifier; bucket 25 is added outside the square root for delta, vega and curvature (`OTHER_ADDED`).
8. **The ACTP.** The 18 buckets of Table 6 with the correlations of Article 325ai; bucket 18 is an other-sector bucket inside the square root; the transitional index treatment of Article 495t is not implemented.
9. **DRC of securitizations.** A group in two buckets is an input error; differing risk weights take the highest, with a warning; only an all-cash group outside the ACTP is capped.

Other choices are parameters: one inflation risk factor per currency (`INFLATION_RISK_FACTOR`), the spot commodity vertex (`SPOT_VERTEX`), the first-order FX crosses (`FIRST_ORDER_CROSSES`, off), EUR/DKK in `GIRR_GAMMA_PAIRS` and `FX_RW_PAIRS`.

\newpage


\Needspace{12\baselineskip}

# Read the outputs


\Needspace{9\baselineskip}

## Cover

`Cover` is the first sheet and the one the workbook opens on. It shows the name and version, the scope, and a *STATUS* block of the last run, which formulas read from `Control` and `Out_Summary`:

| Row | Shows |
|:--|:--|
| Reporting currency | `REPORTING_CCY` of `Control` |
| Outputs | *Current: the outputs match the workbook*, *Out of date: run again*, or *No run yet* |
| Last run | The time of the run |
| Total capital requirement | `TOTAL`, rounded to the unit, in the reporting currency |
| Errors and warnings | The counts of `Log` |
| Parameters | `PARAMETERS` of `Out_Summary` |

*START HERE* links to `Home`, `Results`, `Out_Summary` and `README`. Below the links, a line in red appears when the file is opened with macros disabled. The foot shows the entity and the classification typed in `[IDENTITY]` on `Control`, or where to set them.

`Cover` has no navigation bar and no buttons. It is protected like every other sheet.


\Needspace{9\baselineskip}

## The state of the outputs

The outputs are the result of one run, on the inputs, settings and parameters the workbook held then. When one of these changes, the outputs stay as they were until the next run. The workbook therefore keeps, with each run, a fingerprint of what the run read, and compares it with what the workbook holds now:

| State | Meaning |
|:--|:--|
| `CURRENT` | The input rows, the settings and the parameters are those the last run read |
| `OUT OF DATE` | One of them changed after the run, or the state cannot be checked: run again before you use the outputs |
| `NONE` | No result: no run yet, the outputs were cleared, or the run failed |

The state appears as `Outputs: CURRENT` (or another state) in I1 of `Results` and E1 of `Out_Summary`, and in words on `Cover`. Only what the run reads counts: a description, a reference column or the identity of `Cover` does not make the outputs out of date.

A run that finishes writes `CURRENT`; **Clear outputs**, **Clear inputs**, **Clear portfolio data** and a run that stops write `NONE`. The state is checked again when the workbook opens, after **Validate inputs**, **Load sample data**, **Reset parameters** and **Export results**, and whenever you show `Cover`, `Results` or `Out_Summary`. It is not checked on every keystroke: after a change on an input sheet, or a **Commit import**, it shows when you go to one of those three sheets. **Export results** asks before it exports outputs that are out of date, with **No** as the default button.


\Needspace{9\baselineskip}

## Results

The first table has one row per risk class and component, 21 rows for the seven risk classes in the order GIRR, CSR_NS, CSR_SEC_NCTP, CSR_SEC_CTP, EQ, COM, FX, then *SBM total*: the requirement in the low, medium and high scenarios. The total of the binding scenario is highlighted. A risk class without valid rows shows 0.

The block *Capital requirement* below it:

| Row | Meaning |
|:--|:--|
| Binding correlation scenario | `LOW`, `MEDIUM` or `HIGH` |
| SBM capital (max over scenarios) | The largest scenario total |
| SBM capital after the multiplier | Times `SBM_MULTIPLIER` |
| DRC (non-securitization) | `DRC_NONSEC` |
| DRC (securitization, not in the ACTP) | `DRC_SEC_NCTP` |
| DRC (securitization, ACTP) | `DRC_SEC_CTP` |
| Residual risk add-on before multipliers | `RRAO_BEFORE_MULTIPLIER` |
| Residual risk add-on | `RRAO` |
| Total before the multiplier | The sum of the three components |
| Total capital requirement | Times `MARKET_RISK_MULTIPLIER` |

Below the block, *Last run* gives the time of the run and the number of errors and warnings on `Log`, in red when there are errors; a further line notes a scenario tie. Cell I1 shows the state of the outputs (see *The state of the outputs*).


\Needspace{9\baselineskip}

## Out_Summary

Eighteen rows, `Item` and `Value`, for checks and automation: `SBM_LOW`, `SBM_MEDIUM`, `SBM_HIGH`, `SBM_SCENARIO`, `SBM`, `SBM_AFTER_MULTIPLIER`, `DRC_NONSEC`, `DRC_SEC_NCTP`, `DRC_SEC_CTP`, `DRC`, `RRAO_BEFORE_MULTIPLIER`, `RRAO`, `TOTAL_BEFORE_MULTIPLIER`, `TOTAL`, `ERRORS`, `WARNINGS`, `PARAMETERS` (`AS DELIVERED`, `MODIFIED` or `NOT COMPARED`) and `LAST_RUN`, the time of the run. Cell E1 shows the state of the outputs.


\Needspace{9\baselineskip}

## Out_RiskClass and Out_Buckets

`Out_RiskClass` has one row per risk class, component and scenario (63 rows): the capital, the number of buckets that hold a risk factor, and `Y` under *Alternative Sb used* when the alternative $S_b$ applied.

`Out_Buckets` has one row per bucket that holds a risk factor, for each risk class, component and scenario: `Kb`, `Sb`, the number of risk factors after netting, and a note:

| Note | Meaning |
|:--|:--|
| `UP`, `DOWN` | The curvature direction selected for the bucket |
| `OTHER` | An other-sector bucket: $K_b$ is the sum of the absolute weighted sensitivities |
| `ADDED` | After `OTHER`: bucket 25 of `CSR_SEC_NCTP`, added outside the square root |
| `ALT_SB` | The alternative $S_b$ applied, after a semicolon when another note is there |

A `CSR_NS` sub-bucket `10A` or `10B` appears as bucket 10.


\Needspace{9\baselineskip}

## Out_DRC and Out_DRC_SEC

`Out_DRC` lists, from column C, each obligor with a valid position: its bucket, its credit quality (the worst when several), the risk weight, the net long and the net short (as a positive amount) after the maturity scaling and the seniority offset. From column J, each bucket of `DRC_BUCKETS`, also without positions: the net long and short, the hedge benefit ratio, the weighted long and short and the requirement.

`Out_DRC_SEC` lists, from column C, each group (portfolio, pool, tranche, product) with a valid position: its bucket, the default risk weight, the net long and short, the weighted amount and `Capped`. From column N, each bucket with a group, outside the ACTP in the order of `DRC_SEC_BUCKETS` and then the ACTP indices: the net long and short, `WtS`, the weighted long and short, and the requirement, floored at zero outside the ACTP only.


\Needspace{9\baselineskip}

## Log

`Log` has eight columns:

| Column | Holds |
|:--|:--|
| `Level` | `INFO`, `WARN` (amber) or `ERROR` (red) |
| `Source` | The sheet and row, such as `In_Delta row 7`; the sheet alone for an obligor or a table; `RunFRTB`, `ValidateInputs` or `ValidateStaging` for the lines of a command |
| `Message` | The finding in words |
| `Row` | The sheet row, when the finding is about one row |
| `Reference` | The `ID` of the row; the obligor; the repeated key; in a validation of the staged rows, a link to the cell |
| `Code` | The rule: stable across versions, so a filter on it keeps working |
| `Field` | The input column, which is also the CSV column |
| `Origin` | `SBM`, `DRC`, `RRAO`, `PARAM`, `RUN`, or `IMPORT` for a validation of the staged rows |

The first line of a run is `RUN-STARTED` and the last `RUN-FINISHED`, with the counts, or `RUN-FAILED` when the run stopped. **Validate inputs** writes `RUN-VALIDATION-STARTED` and `RUN-VALIDATION-FINISHED`; the import writes `IMPORT-VALIDATION-*` and `IMPORT-COMMIT-*`.


\Needspace{9\baselineskip}

## Codes of rejected rows and warnings

| Code | Level | Sheet | What it means |
|:--|:--|:--|:--|
| `SBM-CLASS-UNKNOWN` | ERROR | delta, vega, curvature | The risk class is not one of the seven |
| `SBM-BUCKET-INVALID` | ERROR | delta, vega, curvature | The bucket is not a bucket of the class, or not a currency of `CURRENCIES` |
| `SBM-QUALIFIER-REQUIRED` | ERROR | delta, vega, curvature | A required qualifier is blank |
| `SBM-GIRR-SUBTYPE`, `-CSR-`, `-EQ-`, `-FX-SUBTYPE` | ERROR | delta, vega, curvature | The sub-type is not one the class and the measure allow |
| `SBM-GIRR-TENOR`, `SBM-CSR-TENOR`, `SBM-COM-TENOR` | ERROR | delta | The tenor is not a vertex of the class |
| `SBM-TENOR-NOT-NUMERIC` | ERROR | delta | The tenor is not a number |
| `SBM-CSR-SUBBUCKET` | ERROR | delta | `CSR_NS` bucket 10 without `A` or `B` |
| `SBM-GIRR-XCCY-BASE` | ERROR | delta, vega | The basis currency is not one of `GIRR_XCCY_BASES` |
| `SBM-GIRR-XCCY-OWN` | ERROR | delta, vega | A basis of a currency over itself |
| `SBM-FX-REPORTING-CCY` | ERROR | delta, vega, curvature | An FX bucket that is the reporting currency |
| `SBM-DELTA-`, `SBM-VEGA-`, `SBM-CVR-NOT-NUMERIC` | ERROR | delta, vega, curvature | The amount is not a number |
| `SBM-OPTION-MATURITY`, `SBM-UNDERLYING-MATURITY`, `SBM-MATURITY-NOT-NUMERIC` | ERROR | vega | A maturity not on the vega grid, not allowed for the sub-type, or not a number |
| `SBM-REF-REPORTING-CCY` | ERROR | curvature | `References reporting ccy` is not a flag |
| `SBM-COM-SPOT-VERTEX` | WARN | delta | A spot commodity sensitivity moved to `SPOT_VERTEX` |
| `DRC-OBLIGOR-REQUIRED` | ERROR | DRC | The obligor is blank |
| `DRC-BUCKET-INVALID`, `DRC-QUALITY-UNKNOWN`, `DRC-SENIORITY-UNKNOWN` | ERROR | DRC | A code not in its table |
| `DRC-AMOUNT-`, `DRC-MATURITY-`, `DRC-LGD-NOT-NUMERIC` | ERROR | DRC | A number that is not one |
| `DRC-EQUITY-MATURITY` | ERROR | DRC | A cash equity maturity other than 0.25 or at least one year |
| `DRC-OBLIGOR-SPLIT` | ERROR | DRC | An obligor in two buckets: all its positions skipped |
| `DRC-OBLIGOR-QUALITIES` | WARN | DRC | An obligor with several credit qualities: the worst applies |
| `DRC-SEC-PORTFOLIO-UNKNOWN`, `-PRODUCT-UNKNOWN`, `-BUCKET-INVALID`, `-QUALITY-UNKNOWN` | ERROR | DRC_SEC | A code not allowed |
| `DRC-SEC-POOL-REQUIRED`, `DRC-SEC-TRANCHE-REQUIRED` | ERROR | DRC_SEC | A required pool or tranche is blank |
| `DRC-SEC-RW-INVALID`, `-CASH-INVALID`, `-AMOUNT-`, `-MATURITY-NOT-NUMERIC` | ERROR | DRC_SEC | A risk weight, cash flag or number that is not valid |
| `DRC-SEC-GROUP-SPLIT` | ERROR | DRC_SEC | A group in two buckets: all its positions skipped |
| `DRC-SEC-GROUP-WEIGHTS` | WARN | DRC_SEC | A group with several risk weights: the highest applies |
| `RRAO-CATEGORY-UNKNOWN`, `-NOTIONAL-NEGATIVE`, `-NOTIONAL-NOT-NUMERIC` | ERROR | RRAO | A category not in `RRAO_RW`, or a notional that is negative or not a number |
| `PARAM-MODIFIED`, `PARAM-ADDED`, `PARAM-REMOVED` | WARN | parameters | A setting or parameter that differs from the delivered value |
| `PARAM-DUPLICATE-KEY` | WARN | parameters | A key repeated in a `Code | Value` table: the first is used |
| `PARAM-TABLE-NOT-DELIVERED`, `PARAM-DELIVERED-MISSING` | WARN | parameters | No delivered copy to compare with |
| `IMPORT-PARAMETERS` | ERROR | staging | A table that would stop a run: the staged rows were not checked against the rules of the run |

A rule that rejects a row ends the checks of that row: a row is logged once as rejected, with the first rule it breaks.


\Needspace{9\baselineskip}

## Export results

**Export results** writes `Results`, the `Out_*` sheets and `Log`, as values with their formats and column widths, into a new macro-free workbook next to this one, `K-FRTB-ASA results YYYY-MM-DD HHMMSS.xlsx`, and says where. When the outputs are out of date it asks first: *The outputs are out of date: an input, a setting or a parameter changed after the last run. Export them anyway?* Nothing of the navigation bar comes along. The export does not hold the inputs, the settings or the parameters: keep those with it (the CSV files you imported, or a copy of the workbook), with the SHA-256 of the workbook you received.

\newpage


\Needspace{12\baselineskip}

# Portfolio data and passing on a workbook


\Needspace{9\baselineskip}

## Where the workbook keeps portfolio data

A workbook with your own portfolio holds confidential data: positions, sensitivities, issuers, obligors and the capital they give. The workbook makes no network call and sends nothing anywhere; the data stays in the file and in the files it writes:

| Where | What it holds | Emptied by |
|:--|:--|:--|
| The six input sheets | The rows of the portfolio, typed, pasted or committed | **Clear inputs**, **Clear portfolio data** |
| The six `Import_` sheets | The staged rows of a CSV file, and above them the file name, the time of the load, the count of rows and the fingerprints | **Clear portfolio data** |
| `Results`, `Out_Summary`, `Out_RiskClass`, `Out_Buckets`, `Out_DRC`, `Out_DRC_SEC` | The capital and its parts, by risk class, bucket, obligor and tranche; `Results` also keeps the fingerprint of what the run read, from which the rows cannot be read back | **Clear outputs**, **Clear inputs**, **Clear portfolio data** |
| `Log` | The findings of a run or a validation, with the sheet and row they name and, for many, the value they found | the same |
| `Cover` | The total, the counts and the time of the last run, read from `Out_Summary`; the entity and the classification | The figures with the outputs; the entity and the classification only by hand |
| An export of the results | `K-FRTB-ASA results YYYY-MM-DD HHMMSS.xlsx`, next to the workbook | Delete the file |
| The CSV files | The files that **Import CSV** read; the workbook only reads them | Delete the files |

`Control` and the `P_*` sheets hold settings and parameters, not rows of the portfolio; a multiplier or a parameter you set may still be something you do not share, and **Reset parameters** writes them as delivered. Excel keeps traces of its own outside the workbook, such as AutoRecover copies, the list of recent files and the properties of the file (**File > Info**).


\Needspace{9\baselineskip}

## Clear portfolio data

**Clear portfolio data**, in the Data group of the ribbon, asks first, with **Cancel** as the default button: *Clear portfolio data deletes every row of the six input sheets and of the six Import_ sheets, empties the outputs and Log, and removes the last regression test from Test_Expected. The settings and the parameters stay. Continue?* It then empties every place of the table above that is inside the workbook: the input sheets, as **Clear inputs** does; every `Import_` sheet with its block, which goes back to `EMPTY`; a CSV file still read in memory; and the outputs and `Log`, as **Clear outputs** does. The production workbook keeps no regression test on `Test_Expected`, so that part of the message does not apply to it. It cannot be undone.


\Needspace{9\baselineskip}

## Pass on a workbook without its data

1. Save the workbook.
2. Make the copy to pass on with **File > Save As**, under a new name.
3. In the copy, press **Clear portfolio data**, and **Reset parameters** too if the parameters should go back to the delivered ones. Clear the identity on `Control` if it should not go along.
4. Save the copy, and pass on only that file: not an export of the results, nor a CSV file.

To show a question or a problem to someone else, use the sample portfolio or rows with made-up values.

\newpage


\Needspace{12\baselineskip}

# Troubleshooting


\Needspace{9\baselineskip}

## Diagnostic table

| What you see | Likely cause | What to do |
|:--|:--|:--|
| The buttons do nothing; the ribbon tab is missing | Macros are disabled, or the file is blocked as downloaded | Check the hash, unblock the file, reopen it and enable content |
| `Cover` shows *Macros are disabled* | The file was opened without macros | Close it, unblock it if needed, reopen it and click **Enable Content** |
| `Outputs: OUT OF DATE` | An input, a setting or a parameter changed after the run | Press **Run FRTB-ASA** before you use the outputs |
| **Export results** asks whether to export anyway | The outputs are out of date | Answer **No**, run again, then export |
| No **Run regression test**, no **Test** group | The production workbook has no regression test | Compare `Out_Summary` with `Test_Expected` by eye |
| `Results` shows *Run failed (see the Log sheet)* | A setting or a parameter table cannot be read, a sheet is missing, or a sheet has a password | Read the `RUN-FAILED` line: it names the table and its sheet; correct it, or **Reset parameters** |
| The total is lower than expected | Rows rejected, or rows below a blank `ID` and second column not read | Read the `ERROR` lines on `Log`; remove gaps in the input rows |
| `ERRORS` is 0 but a row seems missing | The row is below a gap of two blank first columns | Fill the `ID`, or remove the gap |
| A GIRR or FX row is rejected with `SBM-BUCKET-INVALID` | The currency is not in `CURRENCIES` | Correct the code, or add it as a row of the table |
| Text `0,5` is rejected | A number held as text must use a point | Type the number in a numeric cell, or `0.5` |
| `PARAMETERS` is `MODIFIED` | A setting or parameter differs from the delivered value | Read the `PARAM-*` lines; retype the value, or **Reset parameters** for all of them |
| A CSV file is refused with `CSV-DELIMITER` | The file uses commas | Save it with semicolons, or replace the delimiter |
| A CSV file is refused with `CSV-ENCODING` | The file is not UTF-8 | Save it as UTF-8 |
| **Commit import** is disabled, or refuses | A staging sheet is not `VALID`, or changed since its validation | **Validate staging** again; correct the `INVALID` sheets |
| **Commit import** does not calculate | It never does | Press **Run FRTB-ASA** |
| A command stops naming a password | A sheet or the workbook is protected with a password of your own | Remove the password; the workbook itself needs none |
| A key is highlighted red on a parameter sheet | The key is on two rows of a `Code | Value` table | Delete one; the run uses the first |
| Headers do not fit | The Aptos font is missing | Install the font, or widen the columns |
| The foot of `Cover` asks for the entity and classification | `[IDENTITY]` on `Control` is blank | Type them there, if you want them on `Cover` |


\Needspace{9\baselineskip}

## When a run stops

A run first clears the outputs. When it stops, `Results` shows *Run failed (see the Log sheet)* with the error, the other output sheets show *No results yet*, and the last line of `Log` is `RUN-FAILED`: no partial capital is left behind. Correct the cause and run again. **Validate inputs** stops on the same causes, with `RUN-VALIDATION-FAILED`, and leaves the outputs as they were.


\Needspace{9\baselineskip}

## Known limitations at 0.5.0

* **Excel scope.** One recorded host: Excel 16.0, 64-bit, Windows 11, comma decimal separator. Other versions, 32-bit Excel and other regional settings are untested.
* **Interpretations.** The readings of the CRR listed above are not independently reviewed. The expected values of the sample come from the independent reference, which shares them.
* **Inputs, not pricing.** Sensitivities, CVRs, jump-to-default amounts, tranche risk weights and RRAO categories are inputs; the workbook does not price, classify or rate.
* **Securitization risk weights.** The SEC-SA, SEC-IRBA and SEC-ERBA are not implemented: enter the tranche risk weight.
* **CSV import in Excel.** It is checked in Excel on the six example files of the sample portfolio.
* **Performance.** A portfolio of 27,930 input rows ran in 1.70 seconds in desktop Excel with version 0.4.0, whose calculation this version keeps; it was not measured again, and larger inputs are not measured.
* **State of the outputs.** It is checked on the commands and when `Cover`, `Results` or `Out_Summary` is shown, not on every change of a cell (see *The state of the outputs*).
* **No audit trail.** The workbook does not record who changed an input or a parameter, beyond the `PARAM-*` comparison with the delivered values.
* **Reporting.** The COREP reporting templates are not filled.
* **No pictures in this manual.** The sheets are described in words.

\newpage


\Needspace{12\baselineskip}

# Operational control checklists


\Needspace{6\baselineskip}

## Before a first calculation

- [ ] The SHA-256 of the file equals `SHA256SUMS.txt`.
- [ ] A reference copy is kept unchanged; you work in a copy.
- [ ] The sample run gives the totals of `Test_Expected`, with `PARAMETERS` `AS DELIVERED`.
- [ ] The settings on `Control` match your rules, and any changed parameter is intended and recorded.


\Needspace{6\baselineskip}

## Before committing an import

- [ ] Each file is UTF-8, with semicolons and a point as decimal separator.
- [ ] Every staging sheet with rows is `VALID`; the warnings on `Log` are understood.
- [ ] The confirmation names the input sheets you meant to replace.


\Needspace{6\baselineskip}

## Before accepting a result

- [ ] The run finished (`RUN-FINISHED`), and the outputs are `CURRENT` on `Results` or `Cover`.
- [ ] Every `ERROR` line on `Log` is explained; no row you meant to include was rejected.
- [ ] `PARAMETERS` on `Out_Summary` is what you intended; a `MODIFIED` result is labeled as such.
- [ ] The binding scenario and the largest buckets are plausible; any `ALT_SB`, `ADDED` or `Capped` is understood.
- [ ] The interpretations of this version are acceptable for your use.


\Needspace{6\baselineskip}

## Before archiving

- [ ] **Export results** written from current outputs, with its file name.
- [ ] The inputs kept: the CSV files, or a copy of the workbook.
- [ ] The workbook's file name and SHA-256 as received, and this manual's version, recorded.


\Needspace{6\baselineskip}

## Before passing on a workbook

- [ ] The copy to pass on is a new file, made with **Save As**.
- [ ] **Clear portfolio data** was run in that copy, and **Reset parameters** if the parameters must not go along.
- [ ] The entity and classification on `Control` are what the recipient may see.
- [ ] No export of the results or CSV file goes with it, unless that is intended.

\newpage


\Needspace{12\baselineskip}

# Delivered files

| File | Role |
|:--|:--|
| `K-FRTB-ASA_0.5.0.xlsm` | The production workbook: calculation, commands, sample portfolio and delivered parameters, without test modules. |
| `SHA256SUMS.txt` | The SHA-256 of the workbook. |
| `K-FRTB-ASA_User_Manual_0.5.0.pdf` | This manual. |
| `SHA256SUMS-manual.txt` | The SHA-256 of this manual, published after the workbook. |

The workbook writes two kinds of file on request: the CSV templates (**CSV templates**) and the exported results (**Export results**). It writes nothing else outside itself.

\newpage


\Needspace{12\baselineskip}

# Regulatory references and terminology


\Needspace{9\baselineskip}

## Sources

| Source | Used for |
|:--|:--|
| Regulation (EU) No 575/2013 (CRR), Articles 325c to 325ay, as amended by Regulation (EU) 2024/1623 | The alternative standardized approach: SBM (325c to 325ay), DRC (325v to 325ad), RRAO (325u) |
| Commission Delegated Regulation (EU) 2022/2058 | The most liquid currencies (Annex I) and currency pairs (Annex II) |
| Commission Delegated Regulation (EU) 2026/1221 | The transitional rules: `SBM_MULTIPLIER` (Article 495s), the bank-specific multiplier (495v), the RRAO exemptions (495p), the cash equity maturity (495q), the tenor correlation of carbon trading (495r) |
| Basel Framework, MAR21 to MAR23, and their FAQs | Readings where the CRR has no text of its own, cited on the sheets as MAR paragraphs |

The parameters were checked against these texts on 12 December 2026. Check them against the text that applies to you before relying on any figure.


\Needspace{9\baselineskip}

## Glossary

| Term | Meaning |
|:--|:--|
| ACTP | The alternative correlation trading portfolio |
| Bucket | A group of risk factors with common characteristics, with its own risk weights and correlations |
| CQS | Credit quality step |
| CSR | Credit spread risk: `CSR_NS` non-securitization, `CSR_SEC_NCTP` securitization not in the ACTP, `CSR_SEC_CTP` securitization in the ACTP |
| CVR | Curvature risk amount: the loss under the curvature shock beyond the delta effect |
| DRC | Default risk charge |
| GIRR | General interest rate risk |
| HBR, WtS | Hedge benefit ratio: net long over the sum of net long and net short |
| JTD | Jump-to-default |
| $K_b$, $S_b$ | The requirement of a bucket, and the sum used across buckets |
| LGD | Loss given default |
| Risk factor | What sensitivities net into: a currency and tenor, an issuer, a commodity, a currency pair |
| RRAO | Residual risk add-on |
| SBM | Sensitivities-based method: delta, vega and curvature |
| Scenario | Low, medium or high correlation |
| Staging sheet | An `Import_` sheet, where the records of a CSV file wait as text before they reach an input sheet |
| WS | Weighted sensitivity: risk weight times net sensitivity |


\Needspace{9\baselineskip}

## Quick-reference card

| Task | Do this |
|:--|:--|
| Check the file | `Get-FileHash` against `SHA256SUMS.txt`, then unblock |
| Run | **Run FRTB-ASA** on `Control`, `Results` or the ribbon |
| Check inputs only | **Validate inputs** |
| Start your own portfolio | **Clear inputs**, then type, paste or import |
| Bring the sample back | **Load sample data** |
| Restore the parameters | **Reset parameters** (the `P_*` sheets and the settings of `Control`) |
| Know whether the outputs still hold | `Outputs:` on `Results` or `Out_Summary`, or `Cover` |
| Import a file | **Import CSV** > kind, **Validate staging**, **Commit import**, **Run FRTB-ASA** |
| Get a blank CSV file | **CSV templates** > kind |
| Keep the results | **Export results**, from current outputs |
| Pass on a workbook | **Save As** a copy, then **Clear portfolio data** in it |
| Find a sheet | The navigation bar, or **Go to** |
| After every run | `Log` and the counts on `Results`; `PARAMETERS` on `Out_Summary`; or the status on `Cover` |
