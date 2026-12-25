# 🤖 Automated validation runs — December 25, 2026

This is the record of issue #658. Until now each validation record ran its
cases by hand and classified each difference in its text. I wrote
`tools/validation_runs.py`, which runs every case of a suite through every
source it can reach, compares each with my reference and gives each case,
source and level one of six statuses, and `docs/validation-explained.json`,
which holds the differences the records #650 to #656 reviewed, one entry per
source, case and rows. This record is its first full run, on the synthetic
suite of #649.

| | |
| --- | --- |
| Workbook | `release/v0.5.0` at `43c34fdafa250be1e17ce4a5fd33e5574d342423`; the suite exported with `tools/export_benchmark_case.py --suite` |
| Cases | All 54 cases of the suite |
| Sources | **Analytical**: the seven modules `tests/analytical_*.py` of #650 to #656, standard library only. **A**: Python, MIT license, commit `4abda9a2563d786096b9a0ae1ac336667fa69e47`, its EU regime. **B**: Rust with Python bindings, GNU GPL v3 (or a proprietary license), version 0.7.0, its CRR2 set, with and without `--diagnostic`. **C**: Python, GNU AGPL v3 or later, commit `bdce773dc01868f61d8fdd65476c52193a2321e1`, its EU-EBA configuration, with and without `--diagnostic` |
| Compared | Every row of my `results.csv` at the five levels of the benchmark (`risk_class`, `bucket`, `drc_obligor`, `drc_bucket`, `summary`), at the tolerance of the benchmark: max(0.01, 10⁻⁶ relative), unchanged |
| Report | [Markdown](2026-12-25-validation-runs-report.md) and [JSON](2026-12-25-validation-runs-report.json), as the tool wrote them |
| Result | No FAIL. The analytical calculation passes 42 cases; the other 12 are the 9 cases whose rows the workbook rejects and 3 where it labels a CSR bucket otherwise. No implementation passes a whole case, as none gives every summary measure, but each passes or explains every level it gives. 708 rows differ and are explained, by 41 causes the records reviewed. One run of A crashes |

## ▶️ How it was run

```
python tools/export_benchmark_case.py SUITE --suite
python tools/validation_runs.py SUITE OUT --env ENV.json
```

`ENV.json` names the Python of the isolated environment of each
implementation and the checkout of A; it is not part of the repository. The
run took about two minutes. While I wrote the classification file I rebuilt
the report with `--reuse`, without running the sources again; the report
recorded here is that of a last run from scratch.

## 📋 Status by source

Cases by status; the status of a case is the worst of its levels.

| Source | NOT RUN | FAIL | INCOMPLETE INPUT | NOT COVERED | EXPLAINED DIFFERENCE | PASS |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Analytical | 0 | 0 | 9 | 3 | 0 | 42 |
| A | 1 | 0 | 9 | 44 | 0 | 0 |
| B | 0 | 0 | 9 | 45 | 0 | 0 |
| B, diagnostic | 0 | 0 | 9 | 45 | 0 | 0 |
| C | 0 | 0 | 9 | 45 | 0 | 0 |
| C, diagnostic | 0 | 0 | 9 | 45 | 0 | 0 |

Levels by status, over every case.

| Source | NOT RUN | FAIL | INCOMPLETE INPUT | NOT COVERED | EXPLAINED DIFFERENCE | PASS |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Analytical | 0 | 0 | 25 | 3 | 2 | 137 |
| A | 4 | 0 | 21 | 73 | 10 | 45 |
| B | 0 | 0 | 21 | 79 | 19 | 33 |
| B, diagnostic | 0 | 0 | 21 | 79 | 16 | 36 |
| C | 0 | 0 | 21 | 53 | 12 | 66 |
| C, diagnostic | 0 | 0 | 21 | 53 | 11 | 67 |

- **INCOMPLETE INPUT**: the 9 cases in which the workbook rejects rows by
  design, the 7 `REJECT-*` cases, `CCY-METAL-REJECTED` and the rejected rows
  of `GIRR-INFLATION-AND-BASES` and `DRCSEC-GROUPS`. Their run is marked
  `INCOMPLETE` (#640), so they never pass, whatever the values.
- **NOT COVERED**: A gives no multipliers and no total, and leaves out the
  CSR classes; B gives no number of risk factors per bucket and its totals
  only when a case holds default and residual risk rows; C gives no total. A
  level is NOT COVERED as soon as one value of mine is missing, so these
  gaps keep every case of the implementations below PASS. The per-level
  tables of the report show where they pass.
- **NOT COVERED, analytical**: on `CSR-BUCKET-10`, `CSR-EVERY-BUCKET` and
  `VEGA-EVERY-CLASS`, the analytical calculation names the CSR bucket after
  its parts (`10A+10B`, `10B`), where the reference reports bucket `10`. The
  values are not compared, so the bucket level is not covered; the charge of
  the class matches, or is explained on `CSR-EVERY-BUCKET`.
- **NOT RUN**: A stops on `CURV-ACROSS-BUCKETS` with no intra-bucket
  correlation for equity bucket 11. The [curvature
  record](2026-12-24-validation-curvature.md) ran A on that case without the
  equity bucket 11 row, for the same reason; the tool runs the case as it is.

## 🧾 Classification file

`docs/validation-explained.json` holds 88 entries. Each names the source, the
cases, the level and the rows (shell wildcards on the columns of the
results), with the class and reason of [How I classify a
difference](../benchmark.md#how-i-classify-a-difference), the article and the
record that reviewed it. The tool refuses an entry without them, an entry
citing a record the coverage matrix does not list, and a wildcard that would
reach the analytical source without naming it.

| Record | Entries | Rows explained in this run |
| --- | ---: | ---: |
| Delta (#650) | 52 | 471 |
| Vega (#651) | 12 | 136 |
| Curvature (#652) | 3 | 36 |
| Default risk (#653) | 16 | 50 |
| Securitization default risk (#654) | 2 | 6 |
| Aggregation (#656) | 3 | 9 |

The entries restate what each record found; two kinds needed more:

- **The Danish krone** (`GIRR-ERM2`). The delta record ran before #685, which
  divided the GIRR weights of the krone by √2 under Article 325bd(5a); it
  states that A, B and C do not divide them either. The 6 entries for the
  case cite that statement, class B1, for every source.
- **The analytical calculation** (`CSR-EVERY-BUCKET`). Its γ of 45% between
  CSR buckets 1 and 19, against my 22.5% under decision O3, is interpretation
  I1 of the delta record. The 3 entries name the source `analytical`
  exactly.

Where a source gives a value I do not, such as a bucket it labels otherwise,
the row is NOT COVERED and needs no entry.

## 🔧 Changes to make the run comparable

- The analytical modules of delta, vega and curvature also write the number
  of risk factors of each bucket, and `tests/analytical_total.py` also writes
  `TOTAL_WITHOUT_MULTIPLIERS`, the total the implementations report. Without
  them every case would miss a value at the bucket and summary levels.
- The adapter of B stopped on a case holding only securitization rows,
  which B does not carry, as the engine gives no row at all. It now leaves
  the total out, so the comparison lists it as mine only.

## ⚠️ Limitations

- A status says how a source compares with my reference, not whether either
  is right; the analytical calculation and the reference were written from
  the same regulations.
- An entry of the classification file matches rows, not values: a later
  difference on the same rows would be explained by the same entry. When a
  case or an implementation changes, the entries that cite it need a new
  review.
- The tool does not run the VBA engine; it is reconciled with the reference
  on every case in CI (`tests/test_benchmark_suite.py`).
- The suite is synthetic. The bank portfolio of #641 is not part of this run.
