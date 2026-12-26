# 🧭 Benchmark against independent implementations

My reconciliation ties the VBA engine to my own Python reference,
`tests/frtb_reference.py`, and the reference to hand-calculated cases. All of
them read MAR21-MAR23 the way I do, so a misreading we share passes every check
(see [Validation](validation.md)). A benchmark runs the same portfolio through
FRTB SA implementations written by other people and explains every difference.
It does not certify either side: agreement shows that two readings match.

## The benchmark case

`python3 tools/export_benchmark_case.py OUT_DIR` writes the case from the
committed template. `--variant invalid-rows` applies the invalid-row variant of
the acceptance checks first, `--variant crr3-coverage` adds rows for the CRR3
provisions the sample leaves untouched (#488), and `--workbook PATH` reads
another workbook, `.xlsx` or `.xlsm`. The case is read through the reference, so the inputs are
the values the run reads, and the results are the reference's. Those results
reconcile with the VBA engine on the same workbook.

| File | Content |
| --- | --- |
| `delta.csv` | `id`, `risk_class`, `bucket`, `qualifier`, `sub_type`, `tenor`, `sensitivity` |
| `vega.csv` | `id`, `risk_class`, `bucket`, `qualifier`, `sub_type`, `option_maturity`, `underlying_maturity`, `sensitivity` |
| `curvature.csv` | `id`, `risk_class`, `bucket`, `qualifier`, `sub_type`, `cvr_up`, `cvr_down`, `references_reporting_ccy` |
| `drc.csv` | `id`, `obligor`, `bucket`, `credit_quality`, `seniority`, `notional`, `market_value`, `maturity`, `lgd` |
| `drc_sec.csv` | `id`, `portfolio`, `pool`, `tranche`, `bucket`, `product`, `risk_weight`, `credit_quality`, `market_value`, `maturity`, `cash` (#540) |
| `rrao.csv` | `id`, `category`, `gross_notional` |
| `params.csv` | `table`, `key`, `value`: every parameter the run used, one value per row |
| `results.csv` | `level`, `risk_class`, `component`, `scenario`, `bucket`, `name`, `measure`, `value`, `note` |
| `manifest.json` | Format version, commit, workbook, variant, reporting currency, export time, row counts and the IDs of the rows left out |

The input files follow the input sheets and the
[methodology](methodology.md#-inputs):
- amounts are in the reporting currency of the manifest;
- codes are trimmed and in upper case;
- a blank delta sub-type is written as its default (`YIELD`, `BOND`, `SPOT`);
- `references_reporting_ccy` is `TRUE` or `FALSE`;
- numbers keep every digit.

A row my run rejects is not in the input files. The manifest lists its ID, so
every implementation gets only the rows my run accepts. This includes every
row of an obligor entered in two DRC buckets (MAR22.22), and every row of a
securitization tranche entered in two buckets (CRR Article 325aa(5)).

`results.csv` holds four levels:

| `level` | Measures |
| --- | --- |
| `risk_class` | `capital` per risk class, component (`DELTA`, `VEGA`, `CURVATURE`) and scenario (`LOW`, `MEDIUM`, `HIGH`). The note `ALT_SB` marks the alternative S<sub>b</sub> of MAR21.4(5)(b) |
| `bucket` | `K_b`, `S_b` and `risk_factors` per risk class, component, scenario and bucket. The note gives the curvature side (`UP`, `DOWN`), `OTHER` and `ALT_SB` |
| `drc_obligor`, `drc_bucket` | Net long and short JTD and risk weight per obligor (the note is its credit quality); net JTDs, HBR, weighted sums and charge per bucket |
| `summary` | `SBM_LOW`, `SBM_MEDIUM`, `SBM_HIGH`, `SBM_SCENARIO`, `SBM`, `SBM_AFTER_MULTIPLIER`, `DRC_NONSEC`, `RRAO_BEFORE_MULTIPLIER`, `RRAO`, `TOTAL_BEFORE_MULTIPLIER`, `TOTAL`, and `TOTAL_WITHOUT_MULTIPLIERS`: `SBM` plus the DRC plus `RRAO`, without the two multipliers of Delegated Regulation (EU) 2026/1221 (Articles 495s(1) and 495v), the total the other implementations report |

`tests/test_benchmark_case.py` checks every file and column, that the results
equal the reference run, and that the reference run on the exported inputs
alone gives the same results. This holds for the sample and for both
variants.

### The synthetic suite

The sample and its variants test many provisions at once, so one difference can
hide another, and a provision no row reaches is not tested at all.
`tests/benchmark_suite.py` holds a suite of small synthetic portfolios, each
aimed at one provision or one interaction (#649). A case names its purpose,
the requirements of the [validation coverage matrix](validation-coverage.md) it
exercises, the CRR articles it tests (the sources the
[traceability matrix](traceability.md) gives those requirements) and, when it
tests a rejection, the rows the run must leave out. It starts from the
committed template with every input sheet empty, writes its rows and changes
only the parameters it names: the market risk multiplier, the FX curvature
divisor, the cash equity maturity.

`python3 tools/export_benchmark_case.py OUT_DIR --case ID` writes one case in
the format above, with the variant `suite`; its manifest adds `case`, with the
ID, purpose, articles, requirements and the issue that asked for it.
`--suite` writes every case in a folder named after it, with `suite.json`
listing them. The adapters read a suite case as any other.

| Family | Cases | What they reach |
| --- | --- | --- |
| Aggregation | `AGG-*` | A single risk factor whose three scenarios tie, netting to zero, the alternative S<sub>b</sub>, the low and the high scenario as the largest, every risk class empty, the total with both transitional multipliers |
| GIRR delta | `GIRR-*` | One curve at every vertex, several curves with inflation and a basis, inflation curves that make one risk factor, an admitted and a refused basis, currencies across buckets, ERM II |
| Currency map and metals | `CCY-*` | The cases of #640: the offshore yuan in GIRR and FX, gold and silver in commodity bucket 7, a metal and an unknown code refused in FX and GIRR |
| CSR, securitizations, ACTP | `CSR-*`, `SEC-*`, `CTP-*` | Correlations within a bucket, every bucket and risk weight, bucket 10, the other-sector buckets 18, 25 and 18 of the ACTP, indices, vega and curvature |
| Equity, commodity, FX | `EQ-*`, `COM-*`, `FX-*` | Spot and repo, every bucket, the spot vertex, buckets 3a and 3b, the EU ETS tenor correlation, the listed pairs and ERM II weights |
| Vega and curvature | `VEGA-*`, `CURV-*` | Every vega risk class and weight, the GIRR volatility surface, curvature within and across buckets, negative in both directions, the FX divisor |
| DRC | `DRC-*`, `DRCSEC-*` | Every seniority, LGD of a row, netting by seniority, maturity floor and cap, cash equity, every risk weight and bucket, two credit qualities; securitizations within and in the ACTP, the cap of a cash position, conflicting groups |
| RRAO | `RRAO-*` | Every category and its multiplier |
| Rejected rows | `REJECT-*` | One case per input sheet: the rows each rule refuses, beside a valid row |

`tests/test_benchmark_suite.py` checks that every requirement of the matrix
has a case, the gaps of the CRR3 benchmark and the cases of #640 among them;
that every case exports with its purpose, leaves out exactly the rows it
means to reject and gives its results again from its inputs alone; that the
key cases reach their provision (a tie, the alternative S<sub>b</sub>, the
scenario chosen, the divisor); and that the VBA engine, run in LibreOffice on
every case, reconciles with the reference. The cases run in parallel
LibreOffice sessions (`lo_runner.run_many`). Every value is mine: none comes
from a bank file or from another implementation's fixtures. The independent
expected values of each case come from #650 to #656.

## How I compare

1. **Scope first.** I record which risk classes, components, DRC and RRAO
   treatments and which parameter set (BCBS MAR21-MAR23, CRR3, another
   jurisdiction) the other implementation has. I compare only the overlap, and
   I run it with the parameter set closest to the CRR3 when it offers a
   choice (`--regime crr` of both adapters). Its BCBS set compares only the
   areas that still follow MAR.
2. **An adapter per implementation.** The adapter translates the case into its
   input format and reads its output back into the levels above. It lives in
   `tools/`, and the record of its run links it with the steps to repeat it.
   `tools/compare_benchmark.py` then compares the two results files with the
   tolerance below. An adapter maps the risk classes the other side can
   take: the rows of another class, such as the securitizations for the
   Python implementation, stay out of its inputs and are listed under
   `not_carried` in its `run.json`, and their results show as only in mine. The other
   implementation is installed in its own environment at an exact version or
   commit. It is never a dependency of this repository, and its code is never
   copied here.
3. **Top down.** I compare `risk_class` capital per component and scenario
   first, then `bucket`, then DRC and RRAO, then `summary`. A difference at a
   level is traced to the level below before it is classified.
4. **Tolerance.** Two values match when they differ by at most 0.01 currency
   units or one part in a million of my value, whichever is larger. The
   reconciliation between the VBA and the reference is far tighter (1e-9
   relative). The looser tolerance allows for a different summation order and
   for parameters typed to fewer digits, not for a different reading.

## How I classify a difference

Every difference beyond the tolerance gets exactly one class and a reason:

| Class | Meaning | What follows |
| --- | --- | --- |
| Bug on my side | My reading or my code is wrong against the regulatory text (the CRR; MAR for the runs before #472) | A `bug` issue, fixed in the reference and the VBA with a hand-calculated test |
| Interpretation | The text allows both readings; I cite the CRR article, or the MAR paragraph and the FAQ | Recorded in the [methodology](methodology.md) when it is a decision I keep |
| Parameters | A risk weight, correlation or other value differs (version or jurisdiction) | Recorded with both values; compared again with matching parameters when the other side allows it |
| Scope | One side does not implement the treatment | Recorded; the overlap is compared without it |
| Other side | The other implementation departs from the regulatory text | Recorded with the paragraph; reported to its authors when its license and channels allow |

## Automated runs and statuses

`tools/validation_runs.py` runs every case of a suite through every source it
can reach and gives each case, source and level a status (#658):

```
python3 tools/export_benchmark_case.py SUITE --suite
python3 tools/validation_runs.py SUITE OUT [--env ENV.json] [--reuse] [--cases ID ...] [--sources ID ...]
    [--explained FILE] [--report BASE]
```

The sources are the analytical calculations of `tests/` (`analytical`), which
need nothing outside the repository, and the three implementations through
their adapters: `impl-a`, `impl-b` and `impl-c`, the last two also with
`--diagnostic` (`impl-b-diagnostic`, `impl-c-diagnostic`). An implementation
runs only when `ENV.json` names its isolated environment; the format is in the
header of the tool. Nothing installs one, and CI runs none of them. The run
writes `OUT/validation-report.json` and `.md` (or `BASE.json` and `.md`): the
commit of the workbook, the version of each source (the commit or package
version of an implementation, the SHA-256 of the analytical modules), the cases
and the levels of each source by status, a table of every case by level, and
the rows behind every status that is not a pass. `--reuse` rebuilds the report
from the results already in `OUT`. The run on the suite of #649 is in
[the validation runs record](evidence/2026-12-25-validation-runs.md).

| Status | When |
| --- | --- |
| PASS | Every value of mine at the level is given by the source and within the tolerance; at least one value is compared |
| FAIL | A value is outside the tolerance and no reviewed record explains it |
| EXPLAINED DIFFERENCE | Every value outside the tolerance is covered by an entry of `docs/validation-explained.json` |
| NOT COVERED | A value of mine is missing, the source gives a value I do not (such as a bucket it labels otherwise), nothing is compared at the level, or the adapter reports rows it did not carry or settings the source does not apply (`not_carried`, `unsupported_settings` of its `run.json`), even when the values agree |
| NOT RUN | The source has no environment, its run failed or it wrote no results |
| INCOMPLETE INPUT | The workbook rejected rows of the case (the run is marked `INCOMPLETE`, #640), or the source reported rejected or lost rows (`validation`, `checks` of its `run.json`) |

The status of a level is the worst that applies, in the order NOT RUN,
FAIL, INCOMPLETE INPUT, NOT COVERED, EXPLAINED DIFFERENCE, PASS, and that of a
case is the worst of its levels. A missing value, a treatment the source does
not apply and an incomplete input are never a pass. A value of mine that is
exactly zero and that the source leaves out, such as an empty bucket, is
counted and not compared; a level where every value of mine is zero and the
source gives none is left out. The tolerance is that of
[How I compare](#how-i-compare); changing it needs its own decision.

A difference is never explained automatically. Each entry of
`docs/validation-explained.json` names the source, the cases and the rows
(shell wildcards), with the class of [How I classify a
difference](#how-i-classify-a-difference) and its reason, the article and
the record that reviewed it, a key of the records of the
[coverage matrix](validation-coverage.md); an entry without them, or citing
an unknown record, stops the run.

## Records

The [consolidated validation report of v0.6.0](evidence/2026-12-26-v0.6.0-validation-report.md)
(#659, a draft) brings the records of the independent validation together.

Each run is recorded as `docs/evidence/<date>-benchmark-<label>.md`. The record
gives:
- the implementation's license, language and exact version or commit;
- the scope found in step 1;
- the case (commit and variant of the manifest);
- the commands;
- the table of differences with their classes.

| Benchmark | Issue | Record |
| --- | --- | --- |
| Independent Python implementation, MIT license | #445 | [December 11, 2026](evidence/2026-12-11-benchmark-python-mit.md): one bug on my side, fixed in #458, after which the sample matches at every level; one interpretation |
| Independent Rust/Python engine, GPL v3 | #446 | [December 11, 2026](evidence/2026-12-11-benchmark-rust-gpl.md): no bug on my side; three departures on the other side (the CSR γ table, the other-sector `S_b`, the DRC maturity floor and cap) and two interpretations; with my CSR γ and the floored and capped maturity, the sample matches at every level but one reported `S_b` |
| Both, with CRR parameters (the Python EU regime, the Rust CRR2 set) | #488 | [December 15, 2026](evidence/2026-12-15-benchmark-crr3.md): no bug on my side, on the sample and two variants; the record gives the CRR3 coverage area by area. Departures on the other side in the securitizations, the DRC maturity and one reported `S_b`; parameter sets older than CRR3 for the CSR weights and γ, the commodity bucket 3a and the vega table; no ERM II and one factor per inflation curve in the EU regime; two interpretations |

### After the move to CRR3

Both records compare the engine as it followed Basel MAR21-MAR23, and both
other implementations ran with BCBS parameters. The archive tag
`basel-mar-final` (`c8131e7`) is the last benchmarked state: its `src/` is
the engine of both runs after #458. #472 moves the engine to the EU CRR3 one
area at a time ([CRR3 differences](crr3-differences.md)), so from its first
engine change these results are no longer directly comparable with the
engine. A later run on the BCBS parameters compares only the areas that still
follow MAR, and the record says which.

The CRR3 profile has a benchmark of its own (#488,
[record](evidence/2026-12-15-benchmark-crr3.md)). Neither implementation has
a CRR3 parameter set, so I ran each with its closest set and recorded, area
by area, what it compares. What neither covers stays checked only by my
reference and the hand-calculated tests: the CSR non-securitization
correlations as published, bucket 25 of the securitizations not in the
ACTP, the other-sector bucket of the ACTP, the DRC securitization, the
separate commodity buckets 3a and 3b, and the vega table to the last digit.
The [validation coverage matrix](validation-coverage.md) maps every
requirement to these records, provision by provision, and names the issue of
v0.6.0 that closes each gap (#645).

### A third implementation

A Python implementation under the GNU AGPL v3 is qualified as a third
benchmark (#646, [record](evidence/2026-12-23-benchmark-agpl-qualification.md)).
It shares no code, data or authorship with the other two, and its EU
configuration has several of the provisions they leave out: the 20 CSR
buckets with 10a and 10b, the other-sector buckets of the securitizations
and the ACTP, the DRC securitization and the commodity buckets 3a and 3b. It
has no transitional rule of Delegated Regulation (EU) 2026/1221, no FX
curvature divisor and no total. It runs only in its own environment; its
code, configuration and test data never enter this repository. Its
parameters are reconciled with the CRR3 in #647 and its adapter is #648.

The delta cases of the suite were run on all three implementations and on an
analytical calculation written from the CRR text (#650,
[record](evidence/2026-12-23-validation-delta.md)): every difference is
classified, none of the implementations shows a bug on my side, and the
analytical calculation found one, the krone √2, fixed by #685. The CSR
correlations as published, bucket 25, the other-sector bucket of the ACTP
and buckets 3a and 3b are now covered by the analytical calculation, and all
but 3a and 3b by the third implementation.

The vega cases were run the same way (#651,
[record](evidence/2026-12-24-validation-vega.md)): the analytical calculation
matches on every case and every cell of the vega risk weight table, and no
difference with the implementations is a bug on my side. All three still
apply the liquidity-horizon formula that Regulation (EU) 2024/1623 deleted,
77.7817% for the 77.78% of Article 325ax(2), Table 1.

The curvature cases followed (#652,
[record](evidence/2026-12-24-validation-curvature.md)): the analytical
calculation matches on every case, and no difference with the
implementations is a bug on my side. The third implementation has no FX
curvature divisor and matches on the CVR divided beforehand; the first stops
on equity bucket 11.

The default risk cases of the non-securitizations followed (#653,
[record](evidence/2026-12-24-validation-drc.md)): the analytical calculation
matches on every case, and no difference with the implementations is a bug
on my side. All three weigh an obligor with two credit qualities at each
position's own, where I take the highest weight; the first has no LGD input.

The securitization cases followed (#654,
[record](evidence/2026-12-25-validation-drc-sec.md)): the analytical
calculation matches on every case, and the third implementation, the only one
with this charge, matches but for a tranche entered with two risk weights,
which it weighs row by row where I take the highest.

The residual risk cases followed (#655,
[record](evidence/2026-12-25-validation-rrao.md)): the analytical calculation
and the three implementations match on every case. Only the first applies the
multipliers of 0, through an exemption flag the adapter sets.

The aggregation closed the series (#656,
[record](evidence/2026-12-25-validation-aggregation.md)): the analytical
calculation matches the scenario totals, the multipliers and the total on
every case but the one of decision O3, and on each transitional rule switched
on and off. The first and second implementations match the scenario totals
and the total wherever they carry every component; none has the multipliers,
and the third gives no total.

### Parameters of the three implementations

Each implementation's parameters are reconciled, value by value, with those
the workbook delivers under CRR3 (#647,
[record](evidence/2026-12-23-benchmark-parameters.md)). None of mine differs
from the CRR. The record classifies each difference as equal, different,
absent or not comparable, and says whether a run can pass my value through
the implementation's configuration, at run time or through the adapter, or
only by a change to its code. In a later run, a value it lists as different
is a Parameters difference; a treatment one side does not have stays Scope,
and a reading of mine or a rule of theirs keeps its own class.

### The adapter of the third implementation

`tools/benchmark_python_agpl.py` runs a case through the third
implementation (#648). I wrote it from the implementation's documented input
format and from reading its interfaces; it holds none of its code,
configuration or data. It imports the implementation's modules, but only
inside that environment, as the adapter of the Rust engine imports its
engine: the implementation has no script that runs a portfolio of its own,
so driving it only through files, the alternative the qualification record
left open, would still need a runner that imports it. Its tests,
`tests/tooling/test_benchmark_adapter_agpl.py`, use a synthetic case and run
in the repository gate without the implementation.

Create its environment outside this repository, at the commit of the
[qualification record](evidence/2026-12-23-benchmark-agpl-qualification.md),
and run the adapter with that environment's Python:

```bash
git clone <its repository> FRTB      # it finds its configuration through this folder name
git -C FRTB checkout bdce773dc01868f61d8fdd65476c52193a2321e1
python3.13 -m venv venv
venv/bin/pip install -r FRTB/requirements.txt
python3 tools/export_benchmark_case.py case
venv/bin/python -s -E tools/benchmark_python_agpl.py case FRTB out [--diagnostic]
python3 tools/compare_benchmark.py case out/results.csv
```

The adapter writes `out/inputs/case.json` in the implementation's format,
loads it through the implementation's loader and runs its calculators under
its EU configuration. It writes `out/results.csv` and `out/run.json`:
- `not_carried`: every case row its input cannot carry, with the reason,
  such as a tenor that is not one of its vertices or an RRAO category with a
  multiplier of 0;
- `checks`: the rows loaded against the rows written, any row left
  without a risk weight, and any table whose run failed. A value the
  implementation does not know either gets no weight without an error or
  stops the run of its table; the other tables still run.

`--diagnostic` passes, in the memory of the run only, the values #647 found
configurable: my CSR γ between buckets and my ERM II currencies. Buckets 10A
and 10B, and 3A and 3B, are the implementation's sub-buckets of one bucket;
its result for such a bucket is named after the case buckets it holds, such
as `3+3A+3B`. It has no SBM or overall total, so its summary holds only
`DRC_NONSEC`, `DRC_SEC_NCTP`, `DRC_SEC_CTP` and `RRAO`.

On December 23, 2026 the run on the sample case completed with Python 3.13
and the packages of its requirements file. It translated every row: 95
rows in 25 tables, none left out, and no check failed. Comparing its results
is the work of #650 to #656.
