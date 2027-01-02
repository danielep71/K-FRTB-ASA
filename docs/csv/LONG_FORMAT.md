# 🔁 Long-format sensitivity files

Risk systems often export sensitivities in a long format: one row per
instrument and risk factor, with the risk class, the bucket, the risk factor,
one or two vertices, the sensitivity type and the value. The workbook reads
one row per risk factor, in its own codes, and a CSV file takes at most
100,000 records ([format](CSV_CONTRACT.md#format)). A trading book exported
this way does not fit as it is: its codes are not those of the input sheets,
the same risk factor comes once per instrument, and curvature comes as
separate up and down rows.

`tools/convert_sensitivities.py` converts such a file into the Delta, Vega and
Curvature files of the [CSV import format](CSV_CONTRACT.md), with a mapping
file that says how to read the source (#639):

```sh
python tools/convert_sensitivities.py SOURCE MAPPING OUTDIR [--book BOOK]
```

- `SOURCE` is a `.csv` file (UTF-8, delimiter `;` unless the mapping says
  otherwise) or an `.xlsx` file (the first sheet unless the mapping names
  one), with one header line.
- `MAPPING` is a JSON file; [`K-FRTB-ASA_long_format_mapping.json`](long_format/K-FRTB-ASA_long_format_mapping.json)
  maps the example [`K-FRTB-ASA_long_format_example.csv`](long_format/K-FRTB-ASA_long_format_example.csv).
- `OUTDIR` is a new or empty folder.
- `--book` names the workbook or template whose `CURRENCIES` and
  `CURRENCY_MAP` tables on `P_General` list the codes a GIRR or FX bucket may
  name: the currencies, and the codes the map reads as a currency, such as
  `CNH`; `src/workbook/FRTB_Template.xlsx` by default.

The tool reads and writes files only: it does not open or change a workbook.
The files it writes are then imported, validated and committed like any other
([CSV import](../workbook-guide.md#-csv-import)).

## What it writes

| File | Holds |
| --- | --- |
| `Delta.csv`, `Vega.csv`, `Curvature.csv` | One row per risk factor, the sum of the source rows that map to it. `ID` is a running number and `Comment` the count of source rows, up and down apart for curvature |
| `Delta_unlisted.csv`, `Vega_unlisted.csv`, `Curvature_unlisted.csv` | The GIRR and FX rows whose bucket is not a currency the run accepts, written only when there are some. Do not import them as they are: a commit replaces the rows of an input sheet as a whole, so a second file would replace the first. For a currency outside `CURRENCIES`, add the code to `CURRENCIES` of the workbook and run the tool again with `--book` naming it, so that the rows join the main files. A code that `CURRENCY_MAP` gives to a commodity bucket, such as the precious metal `XAU`, stays here even when `CURRENCIES` lists it: the map prevails, and the run skips its GIRR and FX rows with `SBM-METAL-INVALID`. Enter its price sensitivity as `COM` rows of that bucket instead, with a class rule of the mapping for the FX rows that carry it (`class_rules`, #704), or leave the rows out |
| `left_out.csv` | Each source row that the tool did not use, with its line in the source (the header is line 1) and the reason |
| `conversion_record.json` | The names of the source and the mapping, the rows read, used and left out, the count per reason, the rows each class rule moved (`moved_by_rule`), the records of each file and the findings of the [reference reader](CSV_CONTRACT.md) on each file |

No source row is dropped silently: each row is in the sum of one output row
or in `left_out.csv`. A row is left out when its sensitivity type or risk
class is not in the mapping, its value is not a finite number, a vertex the
risk factor reads is not a number, its currency is not
the reporting currency (the tool does not convert currencies), a value goes
through a map that does not hold it, it has no bucket, or it is an FX row
whose bucket is the reporting currency. The command prints the counts and
exits with 0 when the reference reader accepts every file, 1 when it does
not, and 2 when the mapping cannot be used, the source lacks a column the
mapping reads or has it twice, a CSV source has an unclosed quote or a
record with more fields than its header, or the folder is not empty.

The reference reader checks the form of the files. The rules that need the
parameters, such as a vertex or a sub-type of a risk class, are checked by
**Validate staging** in the workbook, as for any file.

## How rows become risk factors

| Sensitivity | Risk factor, one output row each | Read from the source |
| --- | --- | --- |
| Delta | Risk class, bucket, qualifier, sub-type and tenor | The tenor is `vertex_1`, for GIRR `YIELD`, the three CSR classes and COM only; the qualifier is left blank for FX |
| Vega | Risk class, bucket, qualifier, sub-type, option and underlying maturity | The option maturity is `vertex_1`; the underlying maturity is `vertex_2`, for GIRR `YIELD` only; the qualifier is left blank for GIRR `YIELD` and FX, which do not read it |
| Curvature | Risk class, bucket, qualifier, sub-type and, for FX, `RefReportingCcy` | Up and down rows are added up apart into `CVR_Up` and `CVR_Down`; the qualifier is left blank for GIRR and FX, so the curves of a currency make one risk factor |

The values are added as delivered; a delta value is first multiplied by the
scale of its risk class, a vega or curvature value never is. The
tool does not check the sign or the unit: the delta sensitivities must be
those of CRR Article 325r and the CVRs those of Article 325g(2), positive for
a loss ([curvature input contract](../methodology.md#curvature-input-contract-crr-articles-325g-and-325ax5-6)).
A risk factor whose curvature has an up row and no down row, or the other way
round, keeps 0 on the missing side; its `Comment` shows the counts.

## Mapping file

| Key | Required | Meaning |
| --- | --- | --- |
| `reporting_currency` | Yes | The reporting currency, `REPORTING_CCY` of `Control` |
| `columns` | Yes | A name of your choice for each source column the mapping reads, with its header. `risk_class`, `sensitivity_type` and `value` are required; `bucket`, `vertex_1`, `vertex_2` and `currency` have the meaning their names say; any other name is free for the fields |
| `sensitivity_types` | Yes | Each source value of the sensitivity type, to `DELTA`, `VEGA`, `CURVATURE_UP` or `CURVATURE_DOWN` |
| `risk_classes` | Yes | Each source value of the risk class, to `GIRR`, `CSR_NS`, `CSR_SEC_NCTP`, `CSR_SEC_CTP`, `EQ`, `COM` or `FX` |
| `fields` | No | Per risk class, how to read `bucket` (the `bucket` column by default), `sub_type` and `qualifier` |
| `girr_inflation`, `girr_xccy` | No | For GIRR rows of sub-type `INFLATION` or `XCCY`: the `bucket` when the source files them under a bucket of their own, and for `XCCY` the currency the basis is over, `basis_over`: a `default` and a currency per bucket in `by_bucket` |
| `class_rules` | No | Rules that move a row to another risk class (#704), applied before `bucket_rules`: the first rule whose `risk_class` and `bucket` match, as the fields of that class read them, and whose qualifier starts with `qualifier_starts_with` (any qualifier when it is not given) sets `risk_class_to` and `bucket_to`, the sub-type to `sub_type_to` (blank when it is not given, since the sub-type of one class means nothing in another) and the qualifier to `qualifier_to` (kept when it is not given). A moved delta row takes the tenor `tenor_to` when the rule gives one, else `vertex_1`; a moved row that has no vertex its new class reads is left out with its reason, and a moved FX curvature row has no `RefReportingCcy`. The example moves gold booked in the FX module as `XAU` to commodity bucket 7 with the qualifier `GOLD`, its delta at the tenor 0, which `COM_SPOT_TENOR` then treats as the workbook does (CRR Article 325as, Table 9; #702) |
| `bucket_rules` | No | Rules that move a row to another bucket: the first rule whose `risk_class` and `bucket` match and whose qualifier starts with `qualifier_starts_with` sets `bucket_to`. The example moves carbon allowances under the EU ETS from bucket 3 to `3A` |
| `fx_reference` | No | For FX curvature, the column of the currency pair and its `separator`: `RefReportingCcy` is `TRUE` when the pair holds the reporting currency, else `FALSE` |
| `scale` | No | A factor per risk class for the delta rows only, 1 by default; vega and curvature values are never scaled, so a source whose vega or CVR need a conversion must be converted before. Set 10000 for GIRR and CSR when the source gives the change of value for 1 bp, and 100 for EQ, COM and FX when it gives the change for a 1% shift, since the input sheets take those changes divided by 0.0001 and 0.01 |
| `delimiter`, `sheet` | No | The delimiter of a CSV source and the sheet of an XLSX source |

A field is read by a spec: `{"constant": "X"}`, or `{"column": NAME}` with,
in this order, `word` (the n-th word of the value, from 1), `first` (its first
n characters), `default` (the value when it is blank) and `map` (from source
values to codes; a value not in the map leaves the row out), and `upper`.

## Limits

- The mapping is a choice of the person who converts the file. The tool
  applies it and records what it did; it does not decide how a bank's risk
  factors map to the CRR ones.
- The tool reads the whole source into memory before it adds the rows up,
  so the size of the file it can take depends on the memory of the machine.
- It writes Delta, Vega and Curvature only. DRC, DRC for securitizations and
  RRAO have one row per position and take their own files.
- Bank data does not belong in the repository: keep the source, the mapping of
  a real portfolio and the output outside it.
