Attribute VB_Name = "CORE_RRAO"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_RRAO
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the residual risk add-on (RRAO): the gross notional of each row of
'   In_RRAO times the risk weight and the multiplier of its residual risk category,
'   summed.
'
' WHY THIS EXISTS
'   The RRAO is a capital component of its own, next to the sensitivities-based
'   method and the default risk charge, so it has its own engine module.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Takes the rows of In_RRAO as an array, logs the rows it rejects and keeps two
'   totals of the last run: the add-on, and the add-on before the multipliers.
'
' ERROR POLICY
'   Invalid rows are logged as ERROR, skipped and counted as rejected.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util, CORE_Params (the parameters must be loaded).
'
' NOTES
'   Reference: CRR Article 325u; Delegated Regulation (EU) 2026/1221, Article 495p.
'
'   The multiplier of a category is a parameter (RRAO_RW on P_RRAO). A multiplier of 0
'   is the transitional rule of Article 495p and the hedge exemption of Article
'   325u(4a); the total before the multipliers keeps the calculated requirement of those
'   rows visible, which Article 325u(4a) asks institutions to report.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
'   The module does not reach a worksheet (#475): the caller reads the rows with
'   CORE_Input.ReadInputRows and passes them to RunRRAO.
'
' PUBLIC SURFACE
'   RunRRAO; RraoTotal; RraoBeforeMultiplier; RRAO_INPUT_COLUMNS.
'
' STATE OWNERSHIP
'   Owns the two totals of the last run. Logs rejected rows.
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const RRAO_INPUT_COLUMNS As Long = 3 'Columns of In_RRAO the calculation reads: ID, category, gross notional

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mTotal  As Double   'RRAO of the last run
    Private mGross  As Double   'RRAO of the last run before the multipliers

Public Function RraoTotal() As Double

'
'-------------------------------------------------------------------------------
'                          RETURN THE LAST RRAO TOTAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the RRAO total of the last RunRRAO call.
'
' WHY THIS EXISTS
'   The total stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The total, or 0 when RunRRAO has not run.
'
' BEHAVIOR
'   Returns the module's total.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the total of the last run
        RraoTotal = mTotal

End Function

Public Function RraoBeforeMultiplier() As Double

'
'-------------------------------------------------------------------------------
'                  RETURN THE LAST RRAO BEFORE THE MULTIPLIERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the RRAO of the last RunRRAO call before the multipliers of the categories.
'
' WHY THIS EXISTS
'   The summary shows the calculated requirement next to the applied one, so that the
'   effect of the categories with a multiplier of 0 stays visible.
'
' INPUTS
'   None
'
' RETURNS
'   The sum of gross notional times risk weight, or 0 when RunRRAO has not run.
'
' BEHAVIOR
'   Returns the module's total before the multipliers.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the total of the last run before the multipliers
        RraoBeforeMultiplier = mGross

End Function

Public Sub RunRRAO(ByRef inputRows As Variant, ByVal rowCount As Long)

'
'-------------------------------------------------------------------------------
'                              CALCULATE THE RRAO
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the RRAO of the rows of In_RRAO and stores the total, with and without
'   the multipliers of the categories.
'
' WHY THIS EXISTS
'   The run needs the add-on for the capital total, and a row that cannot be used
'   must show in the Log and not stop the run.
'
' INPUTS
'   inputRows
'     Rows of In_RRAO as CORE_Input.ReadInputRows returns them: an array (1 To
'     rowCount, 1 To RRAO_INPUT_COLUMNS) of the ID, the category and the gross
'     notional of each row; it is not read when rowCount is 0
'
'   rowCount
'     Number of rows
'
' RETURNS
'   Nothing. The totals are read with RraoTotal and RraoBeforeMultiplier.
'
' BEHAVIOR
'   Walks the rows. For each row:
'     - an unknown category is logged as ERROR and skipped
'     - a gross notional that is not a number is logged as ERROR and skipped
'     - a negative gross notional is logged as ERROR and skipped
'     - a skipped row is counted with CountRejectedRows (#640)
'     - otherwise the risk weight of the category times the gross notional is
'       added to the total before the multipliers, and the same amount times the
'       multiplier of the category to the total
'   A finding names the sheet row, the first data row for row 1, and the ID of the
'   row.
'
' ERROR POLICY
'   Does not raise for a bad row.
'
' DEPENDENCIES
'   IsNumber, ToText, ToDouble, RowId, LogMessage, CountRejectedRows (CORE_Util);
'   RraoRiskWeight, RraoMultiplier (CORE_Params).
'
' NOTES
'   The parameters must be loaded before the call. The procedure does not reach a
'   worksheet (#475).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_RRAO.RunRRAO"

    Dim Index                   As Long         'Row of inputRows being read
    Dim RowIndex                As Long         'Sheet row of that row
    Dim Source                  As String       'Row reference for the Log
    Dim Reference               As String       'ID of the row for the Log
    Dim Category                As String       'Residual risk category of the row
    Dim RiskWeight              As Double       'Risk weight of the category
    Dim Calculated              As Double       'Gross notional of the row times the risk weight
    Dim Found                   As Boolean      'True when the category is defined

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the totals at zero
        mTotal = 0#
        mGross = 0#

'-------------------------------------------------------------------------------
' SUM ROWS
'-------------------------------------------------------------------------------
    'Walk the rows
        For Index = 1 To rowCount
            'Name the row for the Log by its sheet row and its ID
            RowIndex = LAYOUT_FIRST_DATA_ROW + Index - 1
            Source = SH_IN_RRAO & " row " & RowIndex
            Reference = RowId(inputRows(Index, 1))
            'Look up the risk weight of the category
            Category = ToText(inputRows(Index, 2))
            RiskWeight = RraoRiskWeight(Category, Found)
            'Log and skip a row that cannot be used, add the others
            If Not Found Then
                LogMessage "ERROR", Source, "Unknown RRAO category '" & Category & "'; row skipped", _
                    findingReference:=Reference, findingCode:="RRAO-CATEGORY-UNKNOWN", findingField:="Category"
                CountRejectedRows 1
            ElseIf Not IsNumber(inputRows(Index, 3)) Then
                LogMessage "ERROR", Source, "Gross notional is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="RRAO-NOTIONAL-NOT-NUMERIC", findingField:="GrossNotional"
                CountRejectedRows 1
            ElseIf ToDouble(inputRows(Index, 3), 0#) < 0# Then
                LogMessage "ERROR", Source, "Gross notional must be non-negative; row skipped", _
                    findingReference:=Reference, findingCode:="RRAO-NOTIONAL-NEGATIVE", findingField:="GrossNotional"
                CountRejectedRows 1
            Else
                Calculated = RiskWeight * ToDouble(inputRows(Index, 3), 0#)
                mGross = mGross + Calculated
                mTotal = mTotal + Calculated * RraoMultiplier(Category)
            End If
        Next Index

End Sub
