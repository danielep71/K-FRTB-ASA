Attribute VB_Name = "TEST_Performance"

Option Explicit

'
'===============================================================================
' MODULE: TEST_Performance
'-------------------------------------------------------------------------------
' PURPOSE
'   Times the run on synthetic portfolios of growing size, made of copies of
'   the sample portfolio, so the cost of reading the input sheets one cell at a
'   time can be measured before it is changed (#438).
'
' WHY THIS EXISTS
'   The sample run takes about a second; nothing measured how the run grows
'   with the number of input rows.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Test_MeasureRunSizes loads the sample, writes 1, 15, 74 and 294 copies of
'   its 68 input rows (about 68, 1,000, 5,000 and 20,000 rows) into the six
'   input sheets, times RunFRTB_Silent on each, prints one RUN_TIMING line per
'   size to the Immediate window and shows them in a message box; then puts the
'   sample back and clears the outputs. Test_MeasureRunSizes_Silent does the
'   same on 1 and 3 copies without a message box and returns 1 when every run
'   is OK, every ratio is 1 and the sample is back, for the LibreOffice test.
'
' ERROR POLICY
'   An error puts the sample back and is raised again.
'
' DEPENDENCIES
'   M_Setup (LoadSampleData), M_Main (RunFRTB_Silent, LastRunStatus,
'   OutSummaryValue, ClearOutputs), CORE_Sheet (GetSheet, BeginWrite, EndWrite),
'   CORE_Util (IsBlank), CORE_Config.
'
' NOTES
'   Development build only: tools/Build-Workbook.ps1 -Production leaves this
'   module out. Desktop Excel only; it never saves the workbook.
'
'   Every copy repeats the same risk factors, so the copies measure reading
'   and validating rows, not a portfolio with more risk factors. The total
'   capital is homogeneous of degree one in the inputs, so each total must be
'   the sample's times the number of copies: the ratio column shows it.
'
' PUBLIC SURFACE
'   Test_MeasureRunSizes, Test_MeasureRunSizes_Silent.
'
' STATE OWNERSHIP
'   Rewrites the six input sheets and the outputs; puts the sample back.
'
' UPDATED
'   2026-12-07
'===============================================================================

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const COPY_COUNTS           As String = "1,15,74,294" 'Copies of the sample input rows per size
    Private Const SILENT_COUNTS         As String = "1,3"         'Copies the LibreOffice test runs
    Private Const RATIO_TOLERANCE       As Double = 0.000000001   'Largest accepted distance of a ratio from 1

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mAllAsExpected  As Boolean  'True when every run of the last measure was OK with a ratio of 1


'
'-------------------------------------------------------------------------------
'
'                                 PUBLIC MACROS
'
'-------------------------------------------------------------------------------
'

Public Sub Test_MeasureRunSizes()

'
'-------------------------------------------------------------------------------
'                  TIME THE RUN ON PORTFOLIOS OF GROWING SIZE
'-------------------------------------------------------------------------------
' PURPOSE
'   Times RunFRTB_Silent on 1, 15, 74 and 294 copies of the sample input rows
'   and shows the times.
'
' WHY THIS EXISTS
'   The cost of the run on a large portfolio is to be measured before the input
'   reading is changed (#438).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs MeasureRunSizes on COPY_COUNTS, which prints one line per size to the
'   Immediate window, and shows the lines in a message box.
'
' ERROR POLICY
'   An error of MeasureRunSizes is raised after it has put the sample back.
'
' DEPENDENCIES
'   MeasureRunSizes.
'
' NOTES
'   Run it from the Immediate window (Ctrl+G): Test_MeasureRunSizes. It takes
'   from a few seconds to a few minutes, depending on the host.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.Test_MeasureRunSizes"

'-------------------------------------------------------------------------------
' MEASURE
'-------------------------------------------------------------------------------
    'Measure every size and show the lines
        MsgBox MeasureRunSizes(COPY_COUNTS), vbInformation, "Run timing (#438)"

End Sub

Public Function Test_MeasureRunSizes_Silent() As Long

'
'-------------------------------------------------------------------------------
'                     CHECK THE MEASURE ON TWO SMALL SIZES
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the measure on 1 and 3 copies of the sample and checks its results.
'
' WHY THIS EXISTS
'   The LibreOffice tests run it, so the measure is known to work before it is
'   run by hand in desktop Excel.
'
' INPUTS
'   None
'
' RETURNS
'   1 when every run is OK, every ratio is 1 and the sample is back.
'
' BEHAVIOR
'   Runs MeasureRunSizes on SILENT_COUNTS, then counts the rows of In_Delta.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when a run is not OK, a ratio is not 1 or
'   the sample is not back; shows no dialog.
'
' DEPENDENCIES
'   MeasureRunSizes, CopySheetRows.
'
' NOTES
'   The times of LibreOffice say nothing of desktop Excel.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.Test_MeasureRunSizes_Silent"

    Dim Report                  As String       'Lines of the measure

'-------------------------------------------------------------------------------
' MEASURE AND CHECK
'-------------------------------------------------------------------------------
    'Measure the two sizes
        Report = MeasureRunSizes(SILENT_COUNTS)
    'Check the runs, the ratios and the sample
        If Not mAllAsExpected Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, "A run was not OK or its total is not the sample's times the copies: " & Report
        End If
        If CopySheetRows(GetSheet(SH_IN_DELTA), 1) <> 48 Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, "The sample is not back on " & SH_IN_DELTA
        End If
        Test_MeasureRunSizes_Silent = 1

End Function

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function MeasureRunSizes(ByVal copyCounts As String) As String

'
'-------------------------------------------------------------------------------
'                        TIME THE RUN ON THE GIVEN SIZES
'-------------------------------------------------------------------------------
' PURPOSE
'   Times RunFRTB_Silent on each count of copies of the sample input rows.
'
' WHY THIS EXISTS
'   Test_MeasureRunSizes and Test_MeasureRunSizes_Silent share it.
'
' INPUTS
'   copyCounts
'     Counts of copies separated by commas, the first one 1
'
' RETURNS
'   One line per size, separated by line breaks.
'
' BEHAVIOR
'   For each count, writes the copies (FillInputs), times the run with Timer,
'   and prints a line:
'     RUN_TIMING copies=<n> rows=<input rows> seconds=<s> status=<status>
'     total=<capital> ratio=<total / (n * sample total)>
'   Sets mAllAsExpected. Then puts the sample back and clears the outputs.
'
' ERROR POLICY
'   An error puts the sample back and is raised again.
'
' DEPENDENCIES
'   FillInputs, RunFRTB_Silent, LastRunStatus, OutSummaryValue, ClearOutputs.
'
' NOTES
'   Timer restarts at midnight; a negative time is corrected by a day.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.MeasureRunSizes"

    Dim Counts                  As Variant      'Copies of the sample per size
    Dim Index                   As Long         'Size being measured
    Dim Copies                  As Long         'Copies of this size
    Dim RowCount                As Long         'Input rows of this size
    Dim Started                 As Double       'Timer before the run
    Dim Seconds                 As Double       'Duration of the run
    Dim Total                   As Double       'Total capital of the run
    Dim SampleTotal             As Double       'Total capital of one copy
    Dim Ratio                   As Double       'Total over copies times the sample total
    Dim TimingLine              As String       'Line printed for this size
    Dim Report                  As String       'Every line
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler, which puts the sample back
        On Error GoTo Failed
    'Start with every size as expected
        mAllAsExpected = True

'-------------------------------------------------------------------------------
' MEASURE
'-------------------------------------------------------------------------------
    'Time the run on each size
        Counts = Split(copyCounts, ",")
        For Index = LBound(Counts) To UBound(Counts)
            Copies = CLng(Counts(Index))
            RowCount = FillInputs(Copies)
            Started = Timer
            RunFRTB_Silent
            Seconds = Timer - Started
            If Seconds < 0 Then Seconds = Seconds + 86400
            Total = 0
            If LastRunStatus() = "OK" Then Total = CDbl(OutSummaryValue("TOTAL"))
            If Index = LBound(Counts) Then SampleTotal = Total
            Ratio = 0
            If SampleTotal <> 0 Then Ratio = Total / (Copies * SampleTotal)
            If LastRunStatus() <> "OK" Or Abs(Ratio - 1) > RATIO_TOLERANCE Then mAllAsExpected = False
            TimingLine = "RUN_TIMING copies=" & Copies & " rows=" & RowCount & _
                " seconds=" & Format(Seconds, "0.00") & " status=" & LastRunStatus() & _
                " total=" & Format(Total, "0.00") & " ratio=" & Format(Ratio, "0.000000000")
            ' LibreOffice has no Debug object: a host without one only skips the print
            On Error Resume Next
            Debug.Print TimingLine
            On Error GoTo Failed
            Report = Report & TimingLine & vbCrLf
        Next Index

'-------------------------------------------------------------------------------
' RESTORE
'-------------------------------------------------------------------------------
    'Put the sample back, clear the outputs and return the lines
        FillInputs 0
        ClearOutputs
        MeasureRunSizes = Report

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Keep the error, put the sample back and raise the error again
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        Resume CleanUp
CleanUp:
        On Error Resume Next
        FillInputs 0
        ClearOutputs
        On Error GoTo 0
        Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'Keeps the source of the first error; style-ignore: RaiseSource

End Function

Private Function FillInputs(ByVal copies As Long) As Long

'
'-------------------------------------------------------------------------------
'                     WRITE COPIES OF THE SAMPLE INPUT ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the sample and replaces the rows of each input sheet with the given
'   number of copies of them.
'
' WHY THIS EXISTS
'   Test_MeasureRunSizes needs portfolios of a known size whose results are
'   known from the sample.
'
' INPUTS
'   copies
'     Copies of the sample rows; 0 or 1 leaves the sample as it is
'
' RETURNS
'   The number of input rows on the six sheets.
'
' BEHAVIOR
'   Empties the data rows of the six input sheets, loads the sample
'   (LoadSampleData), then, for each sheet, reads its rows in one call, writes
'   the copies in one call, the ID of copy k ending in -k from the second copy
'   on, and counts the rows.
'
' ERROR POLICY
'   The write window is closed before an error is raised again.
'
' DEPENDENCIES
'   LoadSampleData, CopySheetRows, ClearSheetRows, BeginWrite, EndWrite.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.FillInputs"

    Dim SheetNames              As Variant      'The six input sheets
    Dim Index                   As Long         'Sheet being written
    Dim RowCount                As Long         'Input rows written so far
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Empty the input rows and load the sample
        SheetNames = Array(SH_IN_DELTA, SH_IN_VEGA, SH_IN_CURV, SH_IN_DRC, SH_IN_DRC_SEC, SH_IN_RRAO)
        BeginWrite
        On Error Resume Next
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If Err.Number = 0 Then ClearSheetRows GetSheet(CStr(SheetNames(Index)))
        Next Index
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0
        EndWrite
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource
        LoadSampleData
    'Write the copies of each sheet
        BeginWrite
        On Error Resume Next
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If Err.Number = 0 Then RowCount = RowCount + CopySheetRows(GetSheet(CStr(SheetNames(Index))), copies)
        Next Index
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0
        EndWrite
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of input rows
        FillInputs = RowCount

End Function

Private Function CopySheetRows(ByVal ws As Object, ByVal copies As Long) As Long

'
'-------------------------------------------------------------------------------
'                     WRITE COPIES OF THE ROWS OF ONE SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Replaces the data rows of an input sheet with copies of them.
'
' WHY THIS EXISTS
'   FillInputs writes each input sheet with it.
'
' INPUTS
'   ws
'     Input sheet holding the sample
'
'   copies
'     Copies to write; 1 or less writes nothing
'
' RETURNS
'   The number of data rows on the sheet afterwards.
'
' BEHAVIOR
'   Counts the table columns on the header row and the data rows as the run
'   does (until a row whose first two columns are blank), reads them in one
'   call, builds the copies in an array, the ID of copy k ending in -k from
'   the second copy on, and writes the array in one call.
'
' ERROR POLICY
'   Not handled here; FillInputs runs it inside a write window.
'
' DEPENDENCIES
'   IsBlank, TableColumnCount.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.CopySheetRows"

    Dim ColumnCount             As Long         'Table columns of the sheet
    Dim SampleRows              As Long         'Data rows of the sample
    Dim Sample                  As Variant      'Sample rows read in one call
    Dim Copied                  As Variant      'Rows to write
    Dim CopyIndex               As Long         'Copy being built
    Dim RowIndex                As Long         'Sample row being copied
    Dim ColumnIndex             As Long         'Column being copied
    Dim TargetRow               As Long         'Row of the copy in the array

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Count the columns and the sample rows
        ColumnCount = TableColumnCount(ws)
        Do While Not (IsBlank(ws.Cells(LAYOUT_FIRST_DATA_ROW + SampleRows, LAYOUT_FIRST_COL).Value) And _
            IsBlank(ws.Cells(LAYOUT_FIRST_DATA_ROW + SampleRows, LAYOUT_FIRST_COL + 1).Value))
            SampleRows = SampleRows + 1
        Loop
        CopySheetRows = SampleRows
        If copies <= 1 Or SampleRows = 0 Then Exit Function
    'Read the sample rows
        Sample = ws.Range(ws.Cells(LAYOUT_FIRST_DATA_ROW, LAYOUT_FIRST_COL), _
            ws.Cells(LAYOUT_FIRST_DATA_ROW + SampleRows - 1, LAYOUT_FIRST_COL + ColumnCount - 1)).Value

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Build the copies, each ID made unique from the second copy on
        ReDim Copied(1 To SampleRows * copies, 1 To ColumnCount)
        For CopyIndex = 1 To copies
            For RowIndex = 1 To SampleRows
                TargetRow = (CopyIndex - 1) * SampleRows + RowIndex
                For ColumnIndex = 1 To ColumnCount
                    Copied(TargetRow, ColumnIndex) = Sample(RowIndex, ColumnIndex)
                Next ColumnIndex
                If CopyIndex > 1 Then Copied(TargetRow, 1) = CStr(Sample(RowIndex, 1)) & "-" & CopyIndex
            Next RowIndex
        Next CopyIndex
    'Write them in one call
        ws.Range(ws.Cells(LAYOUT_FIRST_DATA_ROW, LAYOUT_FIRST_COL), _
            ws.Cells(LAYOUT_FIRST_DATA_ROW + SampleRows * copies - 1, _
            LAYOUT_FIRST_COL + ColumnCount - 1)).Value = Copied
        CopySheetRows = SampleRows * copies

End Function

Private Sub ClearSheetRows(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                        EMPTY THE DATA ROWS OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the values of the data rows of an input sheet, keeping formats.
'
' WHY THIS EXISTS
'   A larger portfolio written before must not stay below the sample.
'
' INPUTS
'   ws
'     Input sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds the last row of the used range and empties the table columns from
'   the first data row to it.
'
' ERROR POLICY
'   Not handled here; FillInputs runs it inside a write window.
'
' DEPENDENCIES
'   TableColumnCount.
'
' NOTES
'   Range.End needs a window in LibreOffice; the used range does not.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.ClearSheetRows"

    Dim LastRow                 As Long         'Last row of the used range

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Find the last used row and empty the rows below the header
        LastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        If LastRow >= LAYOUT_FIRST_DATA_ROW Then
            ws.Range(ws.Cells(LAYOUT_FIRST_DATA_ROW, LAYOUT_FIRST_COL), _
                ws.Cells(LastRow, LAYOUT_FIRST_COL + TableColumnCount(ws) - 1)).ClearContents
        End If

End Sub

Private Function TableColumnCount(ByVal ws As Object) As Long

'
'-------------------------------------------------------------------------------
'                        COUNT THE COLUMNS OF THE TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of table columns of an input sheet.
'
' WHY THIS EXISTS
'   The input sheets have from 4 to 10 columns.
'
' INPUTS
'   ws
'     Input sheet
'
' RETURNS
'   The number of headers on the header row from the first table column.
'
' BEHAVIOR
'   Counts the cells of the header row until the first blank one.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsBlank.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Performance.TableColumnCount"

'-------------------------------------------------------------------------------
' COUNT
'-------------------------------------------------------------------------------
    'Count the headers
        Do While Not IsBlank(ws.Cells(LAYOUT_HEADER_ROW, LAYOUT_FIRST_COL + TableColumnCount).Value)
            TableColumnCount = TableColumnCount + 1
        Loop

End Function
