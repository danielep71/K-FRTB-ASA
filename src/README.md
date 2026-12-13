# 🧩 Production source

This directory is the production-source boundary. It holds the exported VBA
of the ASA prototype, milestone v0.2.0 (issue #20), and the macro-free [workbook template](workbook/README.md).
The prototype uses Excel/VBA to evaluate the approach; it is not the platform
decision, which stays open in [Scope](../docs/SCOPE.md).

[Repository structure](../docs/REPOSITORY_STRUCTURE.md) owns placement and the
source-of-truth policy; the [workbook guide](../docs/workbook-guide.md) owns
the module layout, build and sheet conventions.

| Path | Content |
| --- | --- |
| `modules/CORE_Config.bas` | Product name, sheet names, layout, palette and the risk class, component and scenario codes |
| `modules/CORE_Util.bas` | Sheet access, lookup in the parameter tables held in memory, conversions, table formatting and the run log, kept in memory |
| `modules/CORE_Params.bas` | Loading of the Control settings and `P_*` parameters from the tables the input layer read; risk weight and correlation accessors |
| `modules/CORE_SBM.bas` | Sensitivities-based method (delta, vega, curvature) under the three correlation scenarios |
| `modules/CORE_DRC.bas` | Default risk charge for non-securitizations |
| `modules/CORE_RRAO.bas` | Residual risk add-on |
| `modules/CORE_Total.bas` | Total requirement: the binding scenario, the multiplier of the sensitivities-based method, the sum of the three components and the multiplier of the total |
| `modules/CORE_Input.bas` | Input layer: reads the rows of the five input sheets and the tagged tables of `Control` and the `P_*` sheets into arrays for the calculation modules |
| `modules/CORE_Output.bas` | Output layer: writes what the calculation modules hold in memory to the output sheets: `Results`, `Out_Summary`, `Out_RiskClass`, `Out_Buckets`, `Out_DRC` and the `Log` |
| `modules/M_Main.bas` | Sheet-button macros and automation entry points |
| `modules/M_Setup.bas` | Workbook builder (sheets, palette, parameters, sample portfolio, expected results) and `FinishWorkbook` |
| `modules/M_Dev.bas` | Export of the modules back to the repository |
| `workbook/FRTB_Template.xlsx` | Macro-free template generated from the modules; see [workbook/README.md](workbook/README.md) |

`CORE_` modules declare `Option Private Module`. Known deviation: `CORE_Util`
holds the sheet helpers, so core is not yet free of worksheet access. The
[map of worksheet access](../docs/sheet-access.md) lists each procedure and the
step that moves it. Seven parts are done: `CORE_Output` writes the `Log` from
the lines the run keeps in memory, `CORE_RRAO`, `CORE_DRC` and `CORE_SBM` work
on the rows of the five input sheets that `CORE_Input` reads, `CORE_Output`
writes `Out_DRC`, `Out_Buckets` and `Out_RiskClass` from the rows that
`CORE_DRC` and `CORE_SBM` keep, `CORE_Total` calculates the total, which
`CORE_Output` writes to `Out_Summary` and `Results`, and `CORE_Params` loads
the settings and the parameters from the tables that `CORE_Input` reads.
`CORE_Params`, `CORE_SBM`, `CORE_DRC`, `CORE_RRAO` and `CORE_Total` do not
reach a worksheet.

Keep test code under `tests/` and maintenance logic under `tools/` or the
existing `.github/scripts/`. Workbook binaries must never be the only source
record.
