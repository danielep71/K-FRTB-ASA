# 📥 CSV import format

The six input sheets can be loaded from CSV files, one file per sheet. The
import has three steps:

1. **Read**: a file is read and its records are written as text to a
   staging sheet. Nothing reaches the input sheets yet.
2. **Validate**: the staged rows are checked against the rules of the input
   sheets and the parameters, with the codes the run writes to `Log`.
3. **Commit**: only when the validation found no error, the staged rows
   replace the rows of the input sheets as a whole.

This page fixes the format of the files, the findings of the first step and the staging sheets it writes.
The column list of each file is in [`contract.json`](contract.json), generated
by `tools/csv_contract.py --write` from the input contracts of
[`docs/contracts.json`](../contracts.json): the columns of a file are the
columns of its input sheet, with the same keys. `tools/csv_contract.py` also
holds the reference reader. The reader of the workbook is `CORE_CsvReader`,
and it must match the reference finding by finding. The cases are in
[`tests/csv/cases.json`](../../tests/csv/cases.json), each one read as
written, with a byte order mark and with CRLF line ends:
`tests/test_csv_contract.py` runs them through the reference reader and
`tests/test_csv_reader.py` through the VBA reader in LibreOffice.

## Files

| File | Input sheet | Template | Example |
| --- | --- | --- | --- |
| Delta | `In_Delta` | [`K-FRTB-ASA_Delta_template.csv`](templates/K-FRTB-ASA_Delta_template.csv) | [`K-FRTB-ASA_Delta_example.csv`](examples/K-FRTB-ASA_Delta_example.csv) |
| Vega | `In_Vega` | [`K-FRTB-ASA_Vega_template.csv`](templates/K-FRTB-ASA_Vega_template.csv) | [`K-FRTB-ASA_Vega_example.csv`](examples/K-FRTB-ASA_Vega_example.csv) |
| Curvature | `In_Curvature` | [`K-FRTB-ASA_Curvature_template.csv`](templates/K-FRTB-ASA_Curvature_template.csv) | [`K-FRTB-ASA_Curvature_example.csv`](examples/K-FRTB-ASA_Curvature_example.csv) |
| DRC | `In_DRC` | [`K-FRTB-ASA_DRC_template.csv`](templates/K-FRTB-ASA_DRC_template.csv) | [`K-FRTB-ASA_DRC_example.csv`](examples/K-FRTB-ASA_DRC_example.csv) |
| DRC_SEC | `In_DRC_SEC` | [`K-FRTB-ASA_DRC_SEC_template.csv`](templates/K-FRTB-ASA_DRC_SEC_template.csv) | [`K-FRTB-ASA_DRC_SEC_example.csv`](examples/K-FRTB-ASA_DRC_SEC_example.csv) |
| RRAO | `In_RRAO` | [`K-FRTB-ASA_RRAO_template.csv`](templates/K-FRTB-ASA_RRAO_template.csv) | [`K-FRTB-ASA_RRAO_example.csv`](examples/K-FRTB-ASA_RRAO_example.csv) |

A template is the header line of the file alone, as the **CSV templates**
menu of the ribbon writes it (`M_Main.WriteCsvTemplate_Silent(kind, path)`,
#529). An example is the sample portfolio of the input sheet, the rows **Load
sample data** writes, as a file: imported, validated and committed, the six
examples give the result of the sample. `tools/csv_contract.py --write` writes
both from the contract and from the input sheets of
`src/workbook/FRTB_Template.xlsx`, and `tools/csv_contract.py` fails when one
of them is not current.

A long-format file, with one row per instrument and risk factor as risk
systems often export it, becomes the Delta, Vega and Curvature files with
`tools/convert_sensitivities.py` and a mapping file
([long-format files](LONG_FORMAT.md), #639).

## Format

| Item | Rule |
| --- | --- |
| Encoding | UTF-8, with or without a byte order mark; any other encoding is refused, not guessed |
| Delimiter | Semicolon `;` |
| Decimal separator | Point `.`; no thousands separator |
| Quoting | RFC 4180: a field that holds `;`, `"` or a line end is quoted with `"`, and a `"` inside it is doubled |
| Line end | CRLF or LF; the last line end is optional |
| Header | One line, with the field names of the contract (`RiskClass`, not the caption of the sheet), matched by name and case; every column exactly once, in any order |
| Size | At most 64 MiB and 100,000 records |
| Text | At most 500 characters, counted as VBA counts them; no control character; a text column cannot start with `=`, `+`, `-` or `@`, so that no value becomes a formula on the sheet |
| Number | `-?(0\|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?`, at most 15 significant digits, zero or between 1E-307 and 9.99E307 in absolute value |
| Code | Exactly one of the values of the list of its column (`RiskClass`, `RefReportingCcy`), with case |
| Empty field | Allowed in an optional column; a required column needs a value |

A column whose presence depends on the other fields of the row (a tenor
required for `GIRR` `YIELD`, for instance) is optional in the file; a column
whose values come from a parameter table or depend on the risk class is text
in the file. `contract.json` lists these rules under `validated_later`: the
validation step checks them, with the codes of the run.

## Findings

A finding is written as `CODE|line|record|column`: the physical line of the
file (1 is the header), the record number (0 for the header or the whole
file) and the field name of the column, empty when the finding is about a
line or the file. Findings are sorted by record, line, column order of the
contract and code; on one line, findings without a column come first.

A **structural** finding means the file cannot be read: no record is staged.
A **value** finding is about one field or one record: the other records are
still read, and the file is accepted only when it has no finding at all.

| Code | Kind | Meaning |
| --- | --- | --- |
| `CSV-TOO-LARGE` | Structural | The file is above the size limit; it is refused before it is read |
| `CSV-ENCODING` | Structural | The bytes are not UTF-8, the file starts with a second byte order mark, or it holds a NUL character |
| `CSV-SYNTAX` | Structural | A quoted field is not closed, text follows a closing quote, a quote is inside an unquoted field, or a carriage return has no line feed, also inside a quoted field |
| `CSV-EMPTY` | Structural | The file has no header line |
| `CSV-DELIMITER` | Structural | The header is one field that holds a comma or a tab |
| `CSV-HEADER-DUPLICATE` | Structural | A column appears more than once in the header |
| `CSV-HEADER-UNKNOWN` | Structural | A header field is not a column of the file |
| `CSV-HEADER-MISSING` | Structural | A column of the file is missing from the header |
| `CSV-TOO-MANY-RECORDS` | Structural | The file is above the record limit |
| `CSV-FIELD-COUNT` | Structural | A record does not have as many fields as the header |
| `CSV-BLANK-RECORD` | Value | A record has only empty fields |
| `CSV-CONTROL` | Value | A field holds a control character |
| `CSV-TOO-LONG` | Value | A field is above the text limit |
| `CSV-REQUIRED` | Value | A required field is empty |
| `CSV-SPACES` | Value | A number or a code has spaces before or after it |
| `CSV-FORMULA` | Value | A text starts with `=`, `+`, `-` or `@` |
| `CSV-NUMBER` | Value | A field of a number column is not a number of the format |
| `CSV-CODE` | Value | A field of a code column is not one of its values |

The messages are in `contract.json`. A field gets at most one finding, the
first in the order control character, length, required, then formula for a
text, or spaces and number or code for the others.

## Reader of the workbook

`CORE_CsvReader.ReadCsvFile` reads a file as bytes and keeps in memory the
text of every record, in the column order of the input sheet, the physical
line of each record and the findings. It writes no sheet: staging is the next
step. It converts no value, so `1E5`, `007` and `0.50` are kept character by
character. It takes the size of the file before it opens it and refuses a file
above the limit without reading it. With a structural finding it keeps no
record, and while it reads it never holds more records than the limit.

`CORE_CsvSchema` gives the reader the limits, the columns, the values of the
code columns and the messages. It is generated from `contract.json` by
`tools/build_csv_modules.py`, which also writes `TEST_CsvData`: the cases with
what the reference reader finds in each.

`M_Main.ReadCsv_Silent(kind, path)` reads one file without a dialog and
returns one line:

| Line | When |
| --- | --- |
| `RESULT=ACCEPTED; records=N` | The file has no finding |
| `RESULT=REJECTED; findings=N; first=CODE\|line\|record\|column` | The file has findings; the first one is shown |
| `RESULT=FAILED; error=message` | The file could not be read at all |

A read fails, without a finding, in these cases; the messages are under
`failures` in `contract.json`:

| When | Message |
| --- | --- |
| The kind is not one of the six files, written as in the table above | `Unknown kind of CSV file '{kind}': the kinds are {kinds}` |
| The file cannot be opened or read | `Cannot read the file '{path}': {reason}` |

The reason is the message of the system, or
`the file does not end where its size says: it has 4 GiB or more, or it changed while it was read`
when the read does not end at the size taken before it.

The staging step fails in these cases, also listed under `failures`:

| When | Message |
| --- | --- |
| The kind asked is not the kind of the file read last, or that file has a structural finding | `No file of the kind {kind} is read: nothing can be staged` |
| A value is longer than a cell holds; nothing is written | `The value of CSV line {line}, column {column}, has {length} characters: a cell holds at most {limit}` |
| A staged cell does not read back as the text of the file; the rows of before are put back | `{sheet} did not keep the value of CSV line {line}, column {column}, as the text of the file` |
| A test asked the next write to fail (`FailNextStagingWrite`); the rows of before are put back | `A test asked this write of a staging sheet to fail` |

The [commit](#commit) fails in these cases, also listed under `failures`; its
outcome line carries the message after `error=`:

| When | Message |
| --- | --- |
| A committed cell does not read back as the value written; every input sheet written is put back | `{cell} does not read as it was written` |
| A row below the committed rows still holds a value or a formula; every input sheet written is put back | `{sheet}: a row below the committed rows still holds a value or a formula` |
| A test asked the commit to fail after its first write (`FailNextCommit "write"`) | `A test asked this commit to fail after its first write` |
| A test asked the read-back to find a difference (`FailNextCommit "verify"`) | `A test asked the read-back of {sheet} to find a difference` |
| A test asked the write-back of a failed commit to fail (`FailNextCommit "rollback"`); the rollback field says so | `A test asked this write-back to fail` |

## Staging

`M_Main.ImportCsv_Silent(kind, path)` reads one file and writes its records on
the staging sheet of its kind, without a dialog:

| File | Staging sheet |
| --- | --- |
| Delta | `Import_Delta` |
| Vega | `Import_Vega` |
| Curvature | `Import_Curvature` |
| DRC | `Import_DRC` |
| DRC_SEC | `Import_DRC_SEC` |
| RRAO | `Import_RRAO` |

A staging sheet has the frame of the other sheets, a block of five rows above
its table and the table from row 11:

| Row | Label | Value |
| --- | --- | --- |
| 5 | File | Name of the file loaded last, without its folder |
| 6 | Loaded | Time of the load, `yyyy-mm-dd hh:mm:ss`, from the clock of the computer |
| 7 | Records | Records staged by that load |
| 8 | Status | `EMPTY`, `LOADED` or `EDITED`; `VALID`, `INVALID` and `OUT OF DATE` after a [validation](#validation); `COMMITTED` after a [commit](#commit) |
| 9 | Fingerprint | Sixteen hexadecimal digits that change with any staged value, its type or its place; columns E and F, `Validation`, hold the fingerprint of the last [validation](#validation), or of the committed rows after a [commit](#commit) |

The first column of the table, `CSV line`, holds the physical line of each
record in the file. It is unlocked with the other columns of the table, so
that a sort on the protected sheet moves whole records (#541); it is part of
the fingerprint, so a sort or a changed line number is an edit; the other columns are those of the input sheet, in its
order, whatever the order of the header of the file. Every value is written as
text: the cells are set to the text format before the values are written, so
`007`, `1E5`, `=1+1`, `1/2` and `TRUE` stay what the file holds, and a value
that starts with an apostrophe keeps it. After the write every cell is read
back and compared with the file; a difference stops the load. A blank record
is not staged, so the count can be below the count of the records of the file.
A value finding does not stop the load: the rows are staged with their
findings, which the [validation](#validation) lists.

The outcome is one line:

| Line | When |
| --- | --- |
| `RESULT=LOADED; records=N; findings=K` | The records are staged; `K` counts the value findings of the file |
| `RESULT=REJECTED; findings=N; first=CODE\|line\|record\|column` | The file has a structural finding; nothing is written |
| `RESULT=REFUSED; reason=<sheet> has changes since its last load` | The staged rows changed since their load; they stay, and the status becomes `EDITED` |
| `RESULT=FAILED; error=message` | The kind is unknown, the file cannot be read, a value is longer than a cell holds or the write failed |

The workbook has no event code, so an edit is found from the rows themselves:
the fingerprint of the staged rows is compared with the one kept at their load,
and a staged cell that holds a formula counts as an edit even when it shows the
loaded text. `CORE_Staging.RefreshStagingStatus` writes `EDITED`, or `LOADED`
again when the edit was undone. The silent entry point never replaces edited
rows. The six commands `ImportDeltaCsv`, `ImportVegaCsv`, `ImportCurvatureCsv`,
`ImportDrcCsv`, `ImportDrcSecCsv` and `ImportRraoCsv` ask for a file, ask before they replace
edited rows, with **No** as the default answer, and show the first ten findings.
They are the **Import ... file** buttons of the staging sheets, and the
**Import CSV** menu of the ribbon does the same for each kind (#529,
[ribbon](../ribbon.md#the-csv-import-group)).

Every staging sheet also has the buttons **Validate staging** and **Commit
import**, the next two steps, and a note on its `Status` label that says what
each status means.

A failed write puts the staging sheet back: the rows of before, their formulas
and numbers, and the five values of the block. When the rows cannot be put
back exactly, the message of the error ends with
` The rows <sheet> had before could not be put back exactly` and the status is
`EDITED`.

The fingerprint is kept in a locked cell of the block, not in a workbook name:
LibreOffice, where the tests run, does not keep a text in a name. It guards
against a change made by mistake, not against a person who wants two blocks
to match.

`TEST_Staging`, run in LibreOffice by `tests/test_staging.py`, stages small
files and checks every cell, the block, the status, the refusal of an edit,
the replacement and two rollbacks.

## Validation

`M_Main.ValidateStaging_Silent()` checks the staged rows of the six staging
sheets together, without a dialog (#527); the command `ValidateStaging` does the
same and shows the counts and the `Log` sheet. Nothing reaches an input sheet:
that is the [commit](#commit) (#528).

It refuses, and writes nothing, while another operation runs, when no staging
sheet holds a row and when a staged cell holds a formula. Otherwise, in order:

1. Every staged value is checked again with the checks of a field of a file,
   since a cell may have been corrected by hand: the same codes as a file,
   such as `CSV-NUMBER`, `CSV-CODE` or `CSV-REQUIRED`. A row with such a
   finding is left out of the next step: one of its values is not what the
   format allows.
2. The parameters and the settings are read and loaded as a run does. A table
   that would stop a run is one `IMPORT-PARAMETERS` error, counted on every
   staging sheet with rows, and the rules of the run are not applied.
3. The other rows are given to the rules of the run, as **Validate inputs**
   gives the rows of the input sheets: the same codes and messages as on
   `Log` after a run, such as `SBM-GIRR-TENOR` or `DRC-OBLIGOR-SPLIT`. A rule
   reads a staged text as it reads an input cell: `0.25`, `1E5`, `TRUE` and `Y`
   are accepted as text.

Every finding of a staged row is a line of `Log` with the origin `IMPORT`: the
staging sheet and its row as source (`Import_Delta row 12`), the message
followed by ` (CSV line N)` or ` (no CSV line)` for a row added by hand, a link
to the cell of its field in `Reference`, shown as the `ID` of the row, the code
and the field. A finding about several rows, such as an obligor in two buckets,
names the staging sheet alone and keeps its reference. An `ERROR` fills its
cell with the fail color and a `WARN` with the warning color; the marks of the
last validation are taken off first. A `WARN`, such as `SBM-COM-SPOT-VERTEX`,
does not block the commit.

Each staging sheet with rows becomes `VALID`, without an error, or `INVALID`,
and keeps the fingerprint of the validation in `F9`: the staged rows of every
sheet, a formula among them, the rows of every input sheet and every table of
`Control` and of the `P_*` sheets. Any change after the validation makes the
status `OUT OF DATE` when a command of the import next reads it
(`CORE_Staging.RefreshStagingStatus`); it stays so until the next validation or
load, also when the change is undone. `CORE_Staging.StagingValidationCurrent`
is true only when some sheet holds rows and every sheet with rows is still
`VALID`.

The outcome is one line, also the last `INFO` line of `Log`,
`IMPORT-VALIDATION-FINISHED`:

| Line | When |
| --- | --- |
| `RESULT=VALID; errors=0; warnings=W; rows=N` | No staged row has an error; `W` counts the warnings and `N` the staged rows of all the sheets |
| `RESULT=INVALID; errors=K; warnings=W; rows=N; first=CODE\|Sheet!Cell` | `K` errors; the first names its staged cell, the staging sheet alone for a finding about several rows, or `-` for `IMPORT-PARAMETERS` |
| `RESULT=REFUSED; reason=...` | `another operation is running`, `nothing is staged` or `<sheet> holds a formula` |
| `RESULT=FAILED; error=message` | A sheet could not be read or written; the error is the line `IMPORT-VALIDATION-FAILED` of `Log` and no status changed |

`TEST_Staging` validates staged rows in LibreOffice: a valid file with a
warning, the four changes that make a validation out of date, a value
corrected into one the format refuses, a row added by hand with a tenor the run
rejects, an obligor in two buckets and a setting that stops a run.

## Commit

`M_Main.CommitStaging_Silent()` replaces the rows of the input sheets with the
validated staged rows, all or nothing, without a dialog (#528); the command
`CommitStaging` first asks, with **Cancel** as the default answer, and names
each input sheet with what happens to it: `In_Delta: its 48 rows replaced by
the 3 staged rows of Import_Delta`, or `In_Vega: left as it is; Import_Vega
holds no rows`.

It refuses, and writes nothing, while another operation runs, when no staging
sheet holds a row and unless the [validation](#validation) is current
(`CORE_Staging.StagingValidationCurrent`): every staging sheet with rows still
`VALID`. A sheet `INVALID`, `OUT OF DATE`, `LOADED`, `EDITED` or already
`COMMITTED` needs a new validation first. Otherwise, in order:

1. The rows, the formulas and the count of the filled rows of each input sheet
   whose staging sheet has rows are kept.
2. Each staged text becomes the value a person types in its column: a number
   column takes a number, read with the format of a file and not with the
   regional settings; the flag `RefReportingCcy` of `Curvature` takes `TRUE` or
   `FALSE`; a numeric bucket of `Delta`, `Vega` or `Curvature` takes a number,
   as the data validation of that column asks (#348); every other code and
   text is written as text, after an apostrophe, so `007`, `1/2` or `TRUE`
   stay texts and no value becomes a formula. A blank is an empty cell.
3. The rows of each such input sheet are cleared and the staged rows written in
   one call; the rows below them that held values are cleared. A filter is
   shown in full first. The format and the data validation of the input rows
   stay, but a cell of the text format that takes a number or a flag gets the
   General format first: Excel keeps a number written into a text cell as a
   text, and the sample writes a currency bucket in such a cell. Rows past the
   200 rows of the template take the format of an input row, but no data
   validation.
4. Every written cell is read back and compared with the staged value; the
   rows below the committed rows must hold neither a value nor a formula.
5. Each committed staging sheet becomes `COMMITTED` and keeps the fingerprint
   of its committed rows in `F9`: an edit of those rows makes it `EDITED`.
6. The outputs are cleared, as **Clear inputs** does, with the note
   `No results yet: the input sheets changed with a commit of the import;
   press Run FRTB-ASA.` on `Results`.

An error at the write or the read-back puts the kept rows, formulas and number
formats of every input sheet written back, reads the rows back, and puts the statuses of the
staging sheets back: a second commit needs no new validation when the first
one failed and the rollback was verified. When the rollback cannot be
verified, the outputs are cleared too and the command says which sheet to
check.

The outcome is one line, also a line of `Log`: `INFO` `IMPORT-COMMIT-FINISHED`
after a commit, `ERROR` `IMPORT-COMMIT-FAILED`, which starts with
`The commit failed: `, after a failure.

| Line | When |
| --- | --- |
| `RESULT=COMMITTED; delta=N; vega=N; curvature=N; drc=N; drc_sec=N; rrao=N` | The rows are on the input sheets; each count is the rows committed to that sheet, `0` for a sheet left as it is |
| `RESULT=REFUSED; reason=...` | `another operation is running`, `nothing is staged` or `no current VALID validation of the staged rows` |
| `RESULT=FAILED; error=message; rollback=R` | The commit failed; `R` is `VERIFIED` when every input sheet written reads as it was, `NONE` when none was written, or `FAILED: <sheet>: message` |

`TEST_Staging` commits staged rows in LibreOffice: the refusals, a fault at the
write, at the read-back and at the rollback, the type of each written value,
the statuses, the outputs, `Log`, an edit after the commit and more rows than
the template formats. `tests/test_staging.py` also imports, validates and
commits the six [examples](#files), runs and checks that the input sheets,
`Out_Summary` and the regression test are those of the sample typed by hand,
and that the commands of the ribbon are enabled as the steps allow.

## Check

```text
python tools/csv_contract.py                    # contract.json, the templates and the examples are current
python tools/csv_contract.py --write            # regenerate them
python tools/csv_contract.py --read Delta a.csv # findings of one file
python tools/build_csv_modules.py --check       # the generated VBA modules are current
python tools/build_csv_modules.py               # regenerate them
```

`check_repository.py` runs the first and the fourth command.

The full profile of the unattended Excel check (`tools\Check-FRTB-Excel.ps1`,
[Excel evidence](../EXCEL_EVIDENCE.md#-unattended-check)) runs the import in
desktop Excel, in a copy of the development workbook (#529):

| Result | What it shows |
| --- | --- |
| `CSV_IMPORT` | After `ClearInputs`, `ImportCsv_Silent` stages each of the six [examples](#files) with no finding and every staging sheet reads `LOADED`; `ValidateStaging_Silent` returns `RESULT=VALID` and every sheet reads `VALID`; `CommitStaging_Silent` returns `RESULT=COMMITTED` and every sheet reads `COMMITTED`; a run then gives the `TOTAL` of `Test_Expected` |
| `CSV_TEMPLATES` | `WriteCsvTemplate_Silent` writes the template of each kind, equal byte for byte to the file of `docs/csv/templates` |
| `CSV_IMPORT_DIALOGS` | Always `NOT_RUN`: the file dialogs, the confirmation of the commit and the enabled state of the commands on the screen need a person |
