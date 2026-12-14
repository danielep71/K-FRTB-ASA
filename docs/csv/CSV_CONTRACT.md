# 📥 CSV import format

The five input sheets can be loaded from CSV files, one file per sheet. The
import has three steps:

1. **Read**: a file is read and its records are written as text to a
   staging sheet. Nothing reaches the input sheets yet.
2. **Validate**: the staged rows are checked against the rules of the input
   sheets and the parameters, with the codes the run writes to `Log`.
3. **Commit**: only when the validation found no error, the staged rows
   replace the rows of the input sheets as a whole.

This page fixes the format of the files and the findings of the first step.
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

| File | Input sheet |
| --- | --- |
| Delta | `In_Delta` |
| Vega | `In_Vega` |
| Curvature | `In_Curvature` |
| DRC | `In_DRC` |
| RRAO | `In_RRAO` |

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
| The kind is not one of the five files, written as in the table above | `Unknown kind of CSV file '{kind}': the kinds are {kinds}` |
| The file cannot be opened or read | `Cannot read the file '{path}': {reason}` |

The reason is the message of the system, or
`the file does not end where its size says: it has 4 GiB or more, or it changed while it was read`
when the read does not end at the size taken before it.

## Check

```text
python tools/csv_contract.py                    # contract.json is current
python tools/csv_contract.py --write            # regenerate contract.json
python tools/csv_contract.py --read Delta a.csv # findings of one file
python tools/build_csv_modules.py --check       # the generated VBA modules are current
python tools/build_csv_modules.py               # regenerate them
```

`check_repository.py` runs the first and the fourth command.
