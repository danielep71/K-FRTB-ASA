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
the acceptance checks first, and `--workbook PATH` reads another workbook,
`.xlsx` or `.xlsm`. The case is read through the reference, so the inputs are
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
| `summary` | `SBM_LOW`, `SBM_MEDIUM`, `SBM_HIGH`, `SBM_SCENARIO`, `SBM`, `SBM_AFTER_MULTIPLIER`, `DRC_NONSEC`, `RRAO_BEFORE_MULTIPLIER`, `RRAO`, `TOTAL_BEFORE_MULTIPLIER`, `TOTAL` |

`tests/test_benchmark_case.py` checks every file and column, that the results
equal the reference run, and that the reference run on the exported inputs
alone gives the same results. This holds for the sample and for the variant.

## How I compare

1. **Scope first.** I record which risk classes, components, DRC and RRAO
   treatments and which parameter set (BCBS MAR21-MAR23, CRR3, another
   jurisdiction) the other implementation has. I compare only the overlap, and
   I run it with the BCBS parameters when it offers a choice.
2. **An adapter per implementation.** The adapter translates the case into its
   input format and reads its output back into the levels above. It lives in
   `tools/`, and the record of its run links it with the steps to repeat it.
   `tools/compare_benchmark.py` then compares the two results files with the
   tolerance below. An adapter maps the risk classes it was written for: the
   rows of another class, such as `CSR_SEC_NCTP` and `CSR_SEC_CTP` since #538
   and #539, stay out of its
   inputs and are listed under `not_carried` in its `run.json`, and their
   results show as only in mine. The other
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
| Bug on my side | My reading or my code is wrong against the MAR text | A `bug` issue, fixed in the reference and the VBA with a hand-calculated test |
| Interpretation | The text allows both readings; I cite the MAR paragraph and the FAQ, if any | Recorded in the [methodology](methodology.md) when it is a decision I keep |
| Parameters | A risk weight, correlation or other value differs (version or jurisdiction) | Recorded with both values; compared again with matching parameters when the other side allows it |
| Scope | One side does not implement the treatment | Recorded; the overlap is compared without it |
| Other side | The other implementation departs from the MAR text | Recorded with the paragraph; reported to its authors when its license and channels allow |

## Records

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

### After the move to CRR3

Both records compare the engine as it followed Basel MAR21-MAR23, and both
other implementations ran with BCBS parameters. The archive tag
`basel-mar-final` (`c8131e7`) is the last benchmarked state: its `src/` is
the engine of both runs after #458. #472 moves the engine to the EU CRR3 one
area at a time ([CRR3 differences](crr3-differences.md)), so from its first
engine change these results are no longer directly comparable with the
engine. A later run on the BCBS parameters compares only the areas that still
follow MAR, and the record says which.

The CRR3 profile gets a benchmark of its own before v1.0, against an
implementation run with CRR3 parameters; an issue tracks it once #472 is
done.
