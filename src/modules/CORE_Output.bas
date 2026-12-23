Attribute VB_Name = "CORE_Output"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Output
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes what the calculation modules hold in memory to the output sheets: the Log,
'   from the lines of a run that CORE_Util keeps, Out_Buckets and Out_RiskClass, from
'   the rows that CORE_SBM keeps, Out_DRC, from the obligor and bucket rows that
'   CORE_DRC keeps, and Out_Summary and Results, from the figures of the three engines
'   and of CORE_Total.
'
' WHY THIS EXISTS
'   The calculation modules do not reach a worksheet (#475): they work on arrays, and
'   this module is the only one that writes their results. The check of
'   tools/sheet_access.py lists it among the modules that may hold a sheet.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   WriteLog clears the Log sheet, writes its header and the lines of the current run
'   with their formats. WriteSbmBucketOutput and WriteSbmRiskClassOutput clear
'   Out_Buckets and Out_RiskClass and write their tables with their formats.
'   WriteDrcOutput clears Out_DRC and writes the obligor table and the bucket table
'   with their formats. The rows of these tables are written in one pass.
'   WriteSummaryOutput writes the seventeen items of Out_Summary, and
'   WriteResultsOutput the Results sheet: the capital table, the capital requirement
'   block and the notes of the run.
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting ignores errors from the
'   host.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util (the lines of the run), CORE_Sheet (the sheet helpers), CORE_SBM and
'   CORE_DRC (the rows of the last run), CORE_RRAO and CORE_Total (the figures of the
'   last run).
'
' NOTES
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   WriteLog; WriteSbmBucketOutput; WriteSbmRiskClassOutput; WriteDrcOutput;
'   WriteSummaryOutput; WriteResultsOutput.
'   WriteOutputsState, ShownOutputsState: the state of the outputs on Results and
'   Out_Summary (#596). WriteRunFingerprint, StoredRunFingerprint: the fingerprint of what
'   the last run read, in a hidden cell of Results.
'
' STATE OWNERSHIP
'   Owns no state. Writes the Log sheet, Out_Buckets, Out_RiskClass, Out_DRC,
'   Out_DRC_SEC, Out_Summary and Results; reads the first column of an input sheet for the ID of a
'   row that a line names. The state of the outputs and the fingerprint of the last run live
'   in the brand bar of Results and Out_Summary.
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DRC_BUCKET_COL        As Long = 8     'Bucket table of Out_DRC: 8th table column (J)
    Private Const DRC_SEC_BUCKET_COL    As Long = 12    'Bucket table of Out_DRC_SEC: 12th table column (N)

Public Sub WriteLog()

'
'-------------------------------------------------------------------------------
'                               WRITE THE RUN LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the lines of the current run to the Log sheet.
'
' WHY THIS EXISTS
'   The run keeps its lines in memory (CORE_Util.LogMessage), so that the calculation
'   modules do not reach a worksheet (#475). The caller writes them when the run or
'   the validation ends, also when it fails.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - clears the table area of the Log sheet and writes the header (Level, Source,
'       Message, Row, Reference, Code, Field, Origin)
'     - builds the block of the lines: level, source, message, row, reference, code,
'       field and origin; a line that names a row of a sheet and has no reference
'       takes the ID in the first column of that row; a line with a link gets a
'       HYPERLINK formula to its cell in Reference, which shows the reference, or the
'       address of the cell when the line has none or a long one (#527); the formulas
'       are written after the block, by WriteLinks
'     - formats the cell of each other reference as text, so that an ID such as 00123
'       stays text
'     - writes the block at once; when the host refuses it, writes it cell by cell
'     - writes the HYPERLINK formulas (WriteLinks)
'     - formats the lines, with the fail colors for the level of an ERROR and the
'       warn colors for the level of a WARN
'
' ERROR POLICY
'   A missing Log sheet raises the error of GetSheet. Formatting ignores errors from
'   the host (On Error Resume Next). A block the host refuses is written cell by
'   cell, and an error of that write is raised.
'
' DEPENDENCIES
'   LogLineCount, LogLineField, GetSheet, ClearTableArea, WriteTableHeader, TableCell,
'   FormatDataRows (CORE_Sheet), RowReference, WriteBlock, WriteLinks, SH_LOG,
'   LOG_COLUMNS and the COLOR_* constants (CORE_Config)
'
' NOTES
'   The sheet shows what LogMessage wrote line by line before #475: the same cells,
'   formats and order.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteLog"
    Const MAX_LINK_TEXT         As Long = 200       'Longest reference a link shows; a text in a formula holds 255 characters

    Dim LogSheet                As Object   'Log sheet
    Dim Block()                 As Variant  'Values of the lines, one row per line
    Dim LineCount               As Long     'Lines of the run
    Dim LineIndex               As Long     'Line being written
    Dim ColumnIndex             As Long     'Column being written
    Dim FirstRow                As Long     'Sheet row of the first line
    Dim SheetRow                As Long     'Sheet row a line names, 0 when none
    Dim LevelText               As String   'Level of the line
    Dim ReferenceText           As String   'ID or key of the line
    Dim LookupSheet             As String   'Sheet that holds the ID of the line, blank for none
    Dim LinkText                As String   'Cell the line points to, as 'Sheet'!A1; blank for none
    Dim ShownText               As String   'What the link of the line shows
    Dim Links()                 As String   'HYPERLINK formula of each line, blank for none
    Dim LinkCount               As Long     'Lines with a link

'-------------------------------------------------------------------------------
' RESET LOG SHEET
'-------------------------------------------------------------------------------
    'Get the Log sheet, clear it and write the header
        Set LogSheet = GetSheet(SH_LOG)
        ClearTableArea LogSheet
        WriteTableHeader LogSheet, LAYOUT_HEADER_ROW, _
            Array("Level", "Source", "Message", "Row", "Reference", "Code", "Field", "Origin"), COLOR_OUTPUT_HEADER
    'Do nothing more for a run without lines
        LineCount = LogLineCount()
        If LineCount = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' BUILD BLOCK
'-------------------------------------------------------------------------------
    'Size the block: one row per line, one column per column of the Log
        FirstRow = LAYOUT_HEADER_ROW + 1
        ReDim Block(1 To LineCount, 1 To LOG_COLUMNS)
        ReDim Links(1 To LineCount)
    'Fill the block line by line
        For LineIndex = 1 To LineCount
            'Level, source and message
            Block(LineIndex, 1) = LogLineField(LineIndex, 1)
            Block(LineIndex, 2) = LogLineField(LineIndex, 2)
            Block(LineIndex, 3) = LogLineField(LineIndex, 3)
            'Row, when there is one
            SheetRow = CLng(LogLineField(LineIndex, 4))
            If SheetRow > 0 Then Block(LineIndex, 4) = SheetRow
            'Reference; without one, the ID of the row the line names
            ReferenceText = CStr(LogLineField(LineIndex, 5))
            LookupSheet = CStr(LogLineField(LineIndex, 9))
            If ReferenceText = vbNullString And LookupSheet <> vbNullString Then
                ReferenceText = RowReference(LookupSheet, SheetRow)
            End If
            'A line with a link shows its cell as a link; a formula, unlike a hyperlink
            'object, goes with the value when the next run clears the Log
            LinkText = CStr(LogLineField(LineIndex, 11))
            If LinkText <> vbNullString Then
                ShownText = ReferenceText
                If ShownText = vbNullString Or Len(ShownText) > MAX_LINK_TEXT Then
                    ShownText = Mid$(LinkText, InStrRev(LinkText, "!") + 1)
                End If
                Links(LineIndex) = "=HYPERLINK(""#" & LinkText & """,""" & _
                    Replace(ShownText, """", """""") & """)"
                LinkCount = LinkCount + 1
            'Keep any other reference as text, so that an ID such as 00123 stays text
            ElseIf ReferenceText <> vbNullString Then
                On Error Resume Next
                TableCell(LogSheet, FirstRow + LineIndex - 1, 5).NumberFormat = "@"
                On Error GoTo 0
                Block(LineIndex, 5) = ReferenceText
            End If
            'Code, field and origin, when the line has them
            For ColumnIndex = 6 To 8
                If CStr(LogLineField(LineIndex, ColumnIndex)) <> vbNullString Then
                    Block(LineIndex, ColumnIndex) = LogLineField(LineIndex, ColumnIndex)
                End If
            Next ColumnIndex
        Next LineIndex

'-------------------------------------------------------------------------------
' WRITE BLOCK
'-------------------------------------------------------------------------------
    'Write the block at once, or cell by cell when the host refuses it
        WriteBlock LogSheet, FirstRow, 1, Block, LineCount, LOG_COLUMNS
    'Write the links as formulas
        If LinkCount > 0 Then WriteLinks LogSheet, FirstRow, Links, LineCount

'-------------------------------------------------------------------------------
' FORMAT LINES
'-------------------------------------------------------------------------------
    'Format the lines
        FormatDataRows LogSheet, FirstRow, FirstRow + LineCount - 1, LOG_COLUMNS, 0, vbNullString, False
    'Color the level cell of each error and warning, ignoring host errors
        On Error Resume Next
        For LineIndex = 1 To LineCount
            LevelText = CStr(Block(LineIndex, 1))
            Select Case LevelText
                Case "ERROR"
                    TableCell(LogSheet, FirstRow + LineIndex - 1, 1).Interior.Color = COLOR_FAIL_FILL
                    TableCell(LogSheet, FirstRow + LineIndex - 1, 1).Font.Color = COLOR_FAIL_TEXT
                Case "WARN"
                    TableCell(LogSheet, FirstRow + LineIndex - 1, 1).Interior.Color = COLOR_WARN_FILL
                    TableCell(LogSheet, FirstRow + LineIndex - 1, 1).Font.Color = COLOR_WARN_TEXT
                Case Else
                    'Other levels keep the default colors; nothing is done
            End Select
        Next LineIndex
        On Error GoTo 0
    'Release the object reference
        Set LogSheet = Nothing

End Sub

Public Sub WriteSbmBucketOutput()

'
'-------------------------------------------------------------------------------
'                         WRITE THE BUCKET OUTPUT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Out_Buckets from the rows CORE_SBM keeps: one row per risk class,
'   component, scenario and bucket with Kb, Sb, the number of risk factors and a note.
'
' WHY THIS EXISTS
'   RunSBM keeps its results in memory, so that the calculation does not reach a
'   worksheet (#475). The run writes them here, after the calculation.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - clears the table area of Out_Buckets and writes the header
'     - writes the bucket rows at once and formats them
'     - centers the bucket column
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting errors are ignored (On
'   Error Resume Next). A block the host refuses is written cell by cell, and an
'   error of that write is raised.
'
' DEPENDENCIES
'   SbmBucketRows, SBM_BUCKET_COLUMNS (CORE_SBM); GetSheet, ClearTableArea,
'   WriteTableHeader, TableCell, FormatDataRows (CORE_Sheet); WriteBlock.
'
' NOTES
'   The sheet shows what CORE_SBM wrote cell by cell before #475: the same cells,
'   formats and order.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteSbmBucketOutput"

    Dim OutputSheet             As Object   'Out_Buckets sheet
    Dim BucketRows              As Variant  'Bucket rows of the last run
    Dim BucketCount             As Long     'Number of bucket rows

'-------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'-------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_BUCKETS)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, _
            Array("RiskClass", "Component", "Scenario", "Bucket", "Kb", "Sb", "RiskFactors", "Note"), COLOR_OUTPUT_HEADER

'-------------------------------------------------------------------------------
' WRITE ROWS
'-------------------------------------------------------------------------------
    'Write one row per risk class, component, scenario and bucket
        BucketRows = SbmBucketRows(BucketCount)
        If BucketCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, 1, BucketRows, BucketCount, SBM_BUCKET_COLUMNS
        End If

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Format the data rows
        FormatDataRows OutputSheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_HEADER_ROW + BucketCount, _
            SBM_BUCKET_COLUMNS, 5, "#,##0", False
    'Stop when no row was written
        If BucketCount = 0 Then Exit Sub
    'Center the bucket column; ignore formatting errors
        On Error Resume Next
        OutputSheet.Range(TableCell(OutputSheet, LAYOUT_FIRST_DATA_ROW, 4), _
            TableCell(OutputSheet, LAYOUT_HEADER_ROW + BucketCount, 4)).HorizontalAlignment = -4108
        On Error GoTo 0
    'Release the object reference
        Set OutputSheet = Nothing

End Sub

Public Sub WriteSbmRiskClassOutput()

'
'-------------------------------------------------------------------------------
'                       WRITE THE RISK CLASS OUTPUT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Out_RiskClass from the rows CORE_SBM keeps: the capital of every risk
'   class, component and scenario, with the number of buckets and a Y or N flag for
'   the alternative Sb.
'
' WHY THIS EXISTS
'   RunSBM keeps its results in memory, so that the calculation does not reach a
'   worksheet (#475). The run writes them here, after the calculation.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - clears the table area of Out_RiskClass and writes the header
'     - writes the rows at once and formats them
'     - centers the flag column
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting errors are ignored (On
'   Error Resume Next). A block the host refuses is written cell by cell, and an
'   error of that write is raised.
'
' DEPENDENCIES
'   SbmRiskClassRows, SBM_CLASS_COLUMNS (CORE_SBM); GetSheet, ClearTableArea,
'   WriteTableHeader, TableCell, FormatDataRows (CORE_Sheet); WriteBlock.
'
' NOTES
'   The flag column is centered because of #206.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteSbmRiskClassOutput"

    Dim OutputSheet             As Object   'Out_RiskClass sheet
    Dim ClassRows               As Variant  'Risk class rows of the last run
    Dim ClassCount              As Long     'Number of those rows

'-------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'-------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_CLASS)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, _
            Array("RiskClass", "Component", "Scenario", "Capital", "Buckets", "AltSbUsed"), COLOR_OUTPUT_HEADER

'-------------------------------------------------------------------------------
' WRITE ROWS
'-------------------------------------------------------------------------------
    'Write one row per risk class, component and scenario
        ClassRows = SbmRiskClassRows(ClassCount)
        WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, 1, ClassRows, ClassCount, SBM_CLASS_COLUMNS

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Format the data rows
        FormatDataRows OutputSheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_HEADER_ROW + ClassCount, _
            SBM_CLASS_COLUMNS, 4, "#,##0", False
    'Center the flag column (#206); ignore formatting errors
        On Error Resume Next
        OutputSheet.Range(TableCell(OutputSheet, LAYOUT_FIRST_DATA_ROW, 6), _
            TableCell(OutputSheet, LAYOUT_HEADER_ROW + ClassCount, 6)).HorizontalAlignment = -4108
        On Error GoTo 0
    'Release the object reference
        Set OutputSheet = Nothing

End Sub

Public Sub WriteDrcOutput()

'
'-------------------------------------------------------------------------------
'                          WRITE THE DRC OUTPUT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Out_DRC from the rows CORE_DRC keeps: the obligor table (obligor, bucket,
'   credit quality, risk weight, net long and net short) and, to its right, the
'   bucket table with the charge of each bucket.
'
' WHY THIS EXISTS
'   RunDRC keeps its results in memory, so that the calculation does not reach a
'   worksheet (#475). The run writes them here, after the calculation.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - clears the table area of Out_DRC and writes the header of the obligor table
'     - writes the obligor rows at once, formats them and shows the risk weight as a
'       percentage
'     - writes the header of the bucket table, the bucket rows at once and their
'       formats
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting errors are ignored (On
'   Error Resume Next). A block the host refuses is written cell by cell, and an
'   error of that write is raised.
'
' DEPENDENCIES
'   DrcObligorRows, DrcBucketRows, DRC_OBLIGOR_COLUMNS, DRC_BUCKET_COLUMNS (CORE_DRC);
'   GetSheet, ClearTableArea, WriteTableHeader, TableCell, FormatDataRows (CORE_Sheet);
'   WriteBlock, WriteBucketHeader, FormatBucketRows.
'
' NOTES
'   The sheet shows what RunDRC wrote cell by cell before #475: the same cells,
'   formats and order.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteDrcOutput"

    Dim OutputSheet             As Object   'Out_DRC sheet
    Dim ObligorRows             As Variant  'Obligor rows of the last run
    Dim ObligorCount            As Long     'Number of obligor rows
    Dim BucketRows              As Variant  'Bucket rows of the last run
    Dim BucketCount             As Long     'Number of bucket rows

'-------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'-------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_DRC)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header of the obligor table
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, _
            Array("Obligor", "Bucket", "CreditQuality", "RW", "NetLong", "NetShort"), COLOR_OUTPUT_HEADER

'-------------------------------------------------------------------------------
' WRITE OBLIGOR TABLE
'-------------------------------------------------------------------------------
    'Write one row per obligor
        ObligorRows = DrcObligorRows(ObligorCount)
        If ObligorCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, 1, ObligorRows, ObligorCount, DRC_OBLIGOR_COLUMNS
        End If
    'Format the data rows
        FormatDataRows OutputSheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_HEADER_ROW + ObligorCount, _
            DRC_OBLIGOR_COLUMNS, 5, "#,##0", False
    'Show the risk weight as a percentage; ignore formatting errors
        On Error Resume Next
        If ObligorCount > 0 Then
            OutputSheet.Range(TableCell(OutputSheet, LAYOUT_FIRST_DATA_ROW, 4), _
                TableCell(OutputSheet, LAYOUT_HEADER_ROW + ObligorCount, 4)).NumberFormat = "0.0%"
        End If
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE BUCKET TABLE
'-------------------------------------------------------------------------------
    'Write the header, one row per bucket and the formats of the rows
        WriteBucketHeader OutputSheet, DRC_BUCKET_COL, _
            Array("Bucket", "NetLong", "NetShort", "HBR", "WeightedLong", "WeightedShort", "DRC")
        BucketRows = DrcBucketRows(BucketCount)
        If BucketCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, DRC_BUCKET_COL, BucketRows, BucketCount, DRC_BUCKET_COLUMNS
        End If
        FormatBucketRows OutputSheet, BucketCount, DRC_BUCKET_COL, DRC_BUCKET_COLUMNS, 3, 1
    'Release the object reference
        Set OutputSheet = Nothing

End Sub

Public Sub WriteDrcSecOutput()

'
'-------------------------------------------------------------------------------
'                   WRITE THE SECURITIZATION DRC OUTPUT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Out_DRC_SEC from the rows CORE_DRC keeps: the table of the netted
'   securitization groups (portfolio, pool, tranche, product, bucket, risk weight,
'   net long, net short, weighted amount and the fair value cap flag) and, to its
'   right, the bucket table with the charge of each bucket.
'
' WHY THIS EXISTS
'   RunDrcSec keeps its results in memory, as RunDRC does (#475); the run writes
'   them here, after the calculation (#540).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - clears the table area of Out_DRC_SEC and writes the header of the group
'       table
'     - writes the group rows at once, formats them and shows the risk weight as a
'       percentage
'     - writes the header of the bucket table, the bucket rows at once and their
'       formats
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting errors are ignored (On
'   Error Resume Next). A block the host refuses is written cell by cell, and an
'   error of that write is raised.
'
' DEPENDENCIES
'   DrcSecGroupRows, DrcSecBucketRows, DRC_SEC_GROUP_COLUMNS,
'   DRC_SEC_BUCKET_COLUMNS (CORE_DRC); GetSheet, ClearTableArea, WriteTableHeader,
'   TableCell, FormatDataRows (CORE_Sheet); WriteBlock, WriteBucketHeader,
'   FormatBucketRows.
'
' NOTES
'   The bucket table lists the ACTP buckets after the others; its WtS column is
'   the ratio of the bucket outside the ACTP and the ratio of the whole ACTP inside
'   it (CRR Articles 325aa(6), 325ad(3)).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteDrcSecOutput"

    Dim OutputSheet             As Object   'Out_DRC_SEC sheet
    Dim GroupRows               As Variant  'Group rows of the last run
    Dim GroupCount              As Long     'Number of group rows
    Dim BucketRows              As Variant  'Bucket rows of the last run
    Dim BucketCount             As Long     'Number of bucket rows

'-------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'-------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_DRC_SEC)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header of the group table
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, Array("Portfolio", "Pool", "Tranche", "Product", "Bucket", _
            "RW", "NetLong", "NetShort", "Weighted", "Capped"), COLOR_OUTPUT_HEADER

'-------------------------------------------------------------------------------
' WRITE GROUP TABLE
'-------------------------------------------------------------------------------
    'Write one row per netted group
        GroupRows = DrcSecGroupRows(GroupCount)
        If GroupCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, 1, GroupRows, GroupCount, DRC_SEC_GROUP_COLUMNS
        End If
    'Format the data rows
        FormatDataRows OutputSheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_HEADER_ROW + GroupCount, _
            DRC_SEC_GROUP_COLUMNS, 7, "#,##0", False
    'Show the risk weight as a percentage and the flag as text; ignore formatting errors
        On Error Resume Next
        If GroupCount > 0 Then
            OutputSheet.Range(TableCell(OutputSheet, LAYOUT_FIRST_DATA_ROW, 6), _
                TableCell(OutputSheet, LAYOUT_HEADER_ROW + GroupCount, 6)).NumberFormat = "0.00%"
            OutputSheet.Range(TableCell(OutputSheet, LAYOUT_FIRST_DATA_ROW, 10), _
                TableCell(OutputSheet, LAYOUT_HEADER_ROW + GroupCount, 10)).HorizontalAlignment = -4108
        End If
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE BUCKET TABLE
'-------------------------------------------------------------------------------
    'Write the header, one row per bucket and the formats of the rows
        WriteBucketHeader OutputSheet, DRC_SEC_BUCKET_COL, _
            Array("Portfolio", "Bucket", "NetLong", "NetShort", "WtS", "WeightedLong", "WeightedShort", "DRC")
        BucketRows = DrcSecBucketRows(BucketCount)
        If BucketCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, DRC_SEC_BUCKET_COL, BucketRows, BucketCount, _
                DRC_SEC_BUCKET_COLUMNS
        End If
        FormatBucketRows OutputSheet, BucketCount, DRC_SEC_BUCKET_COL, DRC_SEC_BUCKET_COLUMNS, 4, 2
    'Release the object reference
        Set OutputSheet = Nothing

End Sub

Public Sub WriteSummaryOutput()

'
'-------------------------------------------------------------------------------
'                            WRITE THE SUMMARY SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Out_Summary: the SBM total of each scenario, the binding scenario,
'   the SBM capital before and after its multiplier, the three parts of the DRC
'   and their sum, the RRAO
'   before and after the multipliers of its categories, the total before and
'   after the multiplier of the total requirement, the error and warning
'   counts, the parameter status, the time of the run, whether the results are
'   complete, the number of rejected input rows and the two treatments of
'   COM_SPOT_TENOR and OFFSHORE_CCY_MAP (#669).
'
' WHY THIS EXISTS
'   The summary is the table that OutSummaryValue and the tests read. The
'   calculation modules keep its figures in memory, so that they do not reach a
'   worksheet (#475); the run writes them here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the table area of Out_Summary, writes the header and the twenty-two
'   summary rows and formats them. LAST_RUN is text, yyyy-mm-dd hh:mm:ss: its
'   cell takes the text format before the write, so Excel does not turn it into
'   a date, and the Cover sheet shows it as it is (#611). RESULT_STATUS is
'   INCOMPLETE when the loaders rejected an input row, otherwise COMPLETE, and
'   REJECTED_ROWS is the number of rows rejected; Cover and Results read both to
'   show their warning (#640). COM_SPOT_TENOR is CRR or MAR and OFFSHORE_CCY_MAP
'   the text TRUE or FALSE, so that every host shows it alike (#669).
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting errors are ignored
'   (On Error Resume Next).
'
' DEPENDENCIES
'   SbmScenarioTotal (CORE_SBM), DrcTotal, DrcSecTotal (CORE_DRC), RraoTotal,
'   RraoBeforeMultiplier (CORE_RRAO), TotalScenario, TotalSbm,
'   TotalSbmAfterMultiplier, TotalDrc, TotalBeforeMultiplier, TotalRequirement
'   (CORE_Total), LogErrorCount, LogWarningCount, RejectedRowCount (CORE_Util),
'   ParametersStatus, ComSpotTenor, OffshoreCcyMapOn (CORE_Params), RESULT_COMPLETE, RESULT_INCOMPLETE
'   (CORE_Config), the table helpers (CORE_Sheet), PutSummary.
'
' NOTES
'   RunTotal must have run: the figures are those of its last call.
'
'   The sheet shows what M_Main wrote before #475: the same cells, formats and
'   order; RESULT_STATUS and REJECTED_ROWS follow LAST_RUN (#640), and the two
'   treatments follow them (#669).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteSummaryOutput"

    Dim SummarySheet            As Object        'Out_Summary sheet
    Dim ResultStatus            As String        'COMPLETE, or INCOMPLETE when input rows were rejected
    Dim MapFlag                 As String        'TRUE or FALSE, the value of OFFSHORE_CCY_MAP

'-------------------------------------------------------------------------------
' WRITE THE TABLE
'-------------------------------------------------------------------------------
    'Clear the sheet and write the header
        Set SummarySheet = GetSheet(SH_OUT_SUMMARY)
        ClearTableArea SummarySheet
        WriteTableHeader SummarySheet, LAYOUT_HEADER_ROW, Array("Item", "Value"), COLOR_OUTPUT_HEADER
    'Write the twenty-two summary rows; the time of the run is text
        PutSummary SummarySheet, 1, "SBM_LOW", SbmScenarioTotal(SCEN_LOW)
        PutSummary SummarySheet, 2, "SBM_MEDIUM", SbmScenarioTotal(SCEN_MEDIUM)
        PutSummary SummarySheet, 3, "SBM_HIGH", SbmScenarioTotal(SCEN_HIGH)
        PutSummary SummarySheet, 4, "SBM_SCENARIO", ScenarioName(TotalScenario())
        PutSummary SummarySheet, 5, "SBM", TotalSbm()
        PutSummary SummarySheet, 6, "SBM_AFTER_MULTIPLIER", TotalSbmAfterMultiplier()
        PutSummary SummarySheet, 7, "DRC_NONSEC", DrcTotal()
        PutSummary SummarySheet, 8, "DRC_SEC_NCTP", DrcSecTotal(DRC_SEC_NCTP)
        PutSummary SummarySheet, 9, "DRC_SEC_CTP", DrcSecTotal(DRC_SEC_CTP)
        PutSummary SummarySheet, 10, "DRC", TotalDrc()
        PutSummary SummarySheet, 11, "RRAO_BEFORE_MULTIPLIER", RraoBeforeMultiplier()
        PutSummary SummarySheet, 12, "RRAO", RraoTotal()
        PutSummary SummarySheet, 13, "TOTAL_BEFORE_MULTIPLIER", TotalBeforeMultiplier()
        PutSummary SummarySheet, 14, "TOTAL", TotalRequirement()
        PutSummary SummarySheet, 15, "ERRORS", LogErrorCount()
        PutSummary SummarySheet, 16, "WARNINGS", LogWarningCount()
        PutSummary SummarySheet, 17, "PARAMETERS", ParametersStatus()
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 18, 2).NumberFormat = "@"
        PutSummary SummarySheet, 18, "LAST_RUN", Format$(Now, "yyyy-mm-dd hh:mm:ss")
    'Mark the results incomplete when the loaders rejected an input row (#640)
        ResultStatus = RESULT_COMPLETE
        If RejectedRowCount() > 0 Then ResultStatus = RESULT_INCOMPLETE
        PutSummary SummarySheet, 19, "RESULT_STATUS", ResultStatus
        PutSummary SummarySheet, 20, "REJECTED_ROWS", RejectedRowCount()
    'Name the treatments of the run, as text (#669)
        PutSummary SummarySheet, 21, "COM_SPOT_TENOR", ComSpotTenor()
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 22, 2).NumberFormat = "@"
        MapFlag = "FALSE"
        If OffshoreCcyMapOn() Then MapFlag = "TRUE"
        PutSummary SummarySheet, 22, "OFFSHORE_CCY_MAP", MapFlag
    'Format the rows
        FormatDataRows SummarySheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_HEADER_ROW + 22, 2, 2, "#,##0", False
    'Align the scenario name, the parameter status, the time, the result status and the
    'treatments with the numbers (#206, #534, #611, #640, #669)
        On Error Resume Next
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 4, 2).HorizontalAlignment = -4152
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 17, 2).HorizontalAlignment = -4152
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 18, 2).NumberFormat = "@"
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 18, 2).HorizontalAlignment = -4152
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 19, 2).HorizontalAlignment = -4152
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 21, 2).HorizontalAlignment = -4152
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 22, 2).NumberFormat = "@"
        TableCell(SummarySheet, LAYOUT_HEADER_ROW + 22, 2).HorizontalAlignment = -4152
        On Error GoTo 0
    'Release the sheet
        Set SummarySheet = Nothing

End Sub

Public Sub WriteResultsOutput()

'
'-------------------------------------------------------------------------------
'                            WRITE THE RESULTS SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Results: the capital by risk class, component and scenario, the
'   capital requirement block, the run note and, on a scenario tie, the tie
'   note.
'
' WHY THIS EXISTS
'   The Results sheet is the page that a person reads after a run. The
'   calculation modules keep its figures in memory, so that they do not reach a
'   worksheet (#475); the run writes them here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes one row per risk class and component, the SBM total of each
'   scenario, the capital requirement block with its heading, the time of the
'   run with the error and warning counts and, when scenarios tie, the tie
'   note.
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting errors are ignored
'   (On Error Resume Next).
'
' DEPENDENCIES
'   SbmCapital, SbmScenarioTotal (CORE_SBM), DrcTotal (CORE_DRC), RraoTotal,
'   RraoBeforeMultiplier (CORE_RRAO), TotalScenario, TotalSbm,
'   TotalSbmAfterMultiplier, TotalBeforeMultiplier, TotalRequirement
'   (CORE_Total), RiskClassCode, ComponentName, ScenarioName (CORE_Config),
'   LogErrorCount, LogWarningCount (CORE_Util), the table helpers (CORE_Sheet),
'   WriteKeyRow, WriteSectionHeading, StyleTotalRow, StyleNote.
'
' NOTES
'   RunTotal must have run: the figures are those of its last call.
'
'   The binding scenario's total is in navy, because red would read as an error
'   (#206).
'
'   Ties resolve in the order low, medium, high: a reporting convention, not a
'   reading of CRR Article 325h(4), since the capital is the same (#29, item 5).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteResultsOutput"

    Dim ResultsSheet            As Object        'Results sheet
    Dim BestScenario            As Long          'Binding scenario
    Dim RowIndex                As Long          'Row being written
    Dim ClassIndex              As Long          'Risk class being written
    Dim ComponentIndex          As Long          'Component being written
    Dim ScenarioIndex           As Long          'Scenario being written
    Dim BlockRow                As Long          'Heading row of the requirement block
    Dim TiedNames               As String        'Names of the tied scenarios
    Dim TiedCount               As Long          'Number of tied scenarios

'-------------------------------------------------------------------------------
' PREPARE THE SHEET
'-------------------------------------------------------------------------------
    'Read the binding scenario
        BestScenario = TotalScenario()
    'Clear the sheet and write the header
        Set ResultsSheet = GetSheet(SH_RESULTS)
        ClearTableArea ResultsSheet
        WriteTableHeader ResultsSheet, LAYOUT_HEADER_ROW, Array("Risk class", "Component", "Low", "Medium", "High"), _
            COLOR_OUTPUT_HEADER

'-------------------------------------------------------------------------------
' WRITE THE CAPITAL TABLE
'-------------------------------------------------------------------------------
    'Write one row per risk class and component
        RowIndex = LAYOUT_HEADER_ROW
        For ClassIndex = 1 To RC_COUNT
            For ComponentIndex = 1 To COMP_COUNT
                RowIndex = RowIndex + 1
                TableCell(ResultsSheet, RowIndex, 1).Value = RiskClassCode(ClassIndex)
                TableCell(ResultsSheet, RowIndex, 2).Value = ComponentName(ComponentIndex)
                For ScenarioIndex = SCEN_LOW To SCEN_HIGH
                    TableCell(ResultsSheet, RowIndex, 2 + ScenarioIndex).Value = SbmCapital(ClassIndex, _
                        ComponentIndex, ScenarioIndex)
                Next ScenarioIndex
            Next ComponentIndex
        Next ClassIndex
    'Write the SBM total of each scenario
        RowIndex = RowIndex + 1
        TableCell(ResultsSheet, RowIndex, 1).Value = "SBM total"
        For ScenarioIndex = SCEN_LOW To SCEN_HIGH
            TableCell(ResultsSheet, RowIndex, 2 + ScenarioIndex).Value = SbmScenarioTotal(ScenarioIndex)
        Next ScenarioIndex
    'Format the table and its total row
        FormatDataRows ResultsSheet, LAYOUT_FIRST_DATA_ROW, RowIndex, 5, 3, "#,##0", False
        StyleTotalRow ResultsSheet, RowIndex, 5
    'Show the binding scenario's total in navy (#206)
        On Error Resume Next
        TableCell(ResultsSheet, RowIndex, 2 + BestScenario).Font.Color = COLOR_INPUT_HEADER
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE THE REQUIREMENT BLOCK
'-------------------------------------------------------------------------------
    'Write the capital requirement rows
        BlockRow = RowIndex + 2
        WriteKeyRow ResultsSheet, BlockRow + 1, "Binding correlation scenario", ScenarioName(BestScenario)
        WriteKeyRow ResultsSheet, BlockRow + 2, "SBM capital (max over scenarios)", TotalSbm()
        WriteKeyRow ResultsSheet, BlockRow + 3, "SBM capital after the multiplier", TotalSbmAfterMultiplier()
        WriteKeyRow ResultsSheet, BlockRow + 4, "DRC (non-securitization)", DrcTotal()
        WriteKeyRow ResultsSheet, BlockRow + 5, "DRC (securitization, not in the ACTP)", DrcSecTotal(DRC_SEC_NCTP)
        WriteKeyRow ResultsSheet, BlockRow + 6, "DRC (securitization, ACTP)", DrcSecTotal(DRC_SEC_CTP)
        WriteKeyRow ResultsSheet, BlockRow + 7, "Residual risk add-on before multipliers", RraoBeforeMultiplier()
        WriteKeyRow ResultsSheet, BlockRow + 8, "Residual risk add-on", RraoTotal()
        WriteKeyRow ResultsSheet, BlockRow + 9, "Total before the multiplier", TotalBeforeMultiplier()
        WriteKeyRow ResultsSheet, BlockRow + 10, "Total capital requirement", TotalRequirement()
    'Format the rows
        FormatDataRows ResultsSheet, BlockRow + 1, BlockRow + 10, 3, 3, "#,##0", False
        StyleTotalRow ResultsSheet, BlockRow + 10, 3
    'Add the heading after the rows, so that their borders do not replace its rule (#206)
        WriteSectionHeading ResultsSheet, BlockRow, "Capital requirement", 3

'-------------------------------------------------------------------------------
' WRITE THE NOTES
'-------------------------------------------------------------------------------
    'Write the run note
        TableCell(ResultsSheet, BlockRow + 12, 1).Value = "Last run " & Format(Now, "yyyy-mm-dd hh:mm:ss") & _
            " - " & LogErrorCount() & " error(s), " & LogWarningCount() & " warning(s) on Log"
        StyleNote TableCell(ResultsSheet, BlockRow + 12, 1), (LogErrorCount() > 0)
    'List the scenarios that share the binding total
        For ScenarioIndex = SCEN_LOW To SCEN_HIGH
            If SbmScenarioTotal(ScenarioIndex) = SbmScenarioTotal(BestScenario) Then
                TiedCount = TiedCount + 1
                If TiedCount > 1 Then TiedNames = TiedNames & ", "
                TiedNames = TiedNames & ScenarioName(ScenarioIndex)
            End If
        Next ScenarioIndex
    'Write the tie note when several scenarios tie
        If TiedCount > 1 Then
            TableCell(ResultsSheet, BlockRow + 13, 1).Value = "Scenario tie (" & TiedNames & "): same SBM total, " & _
                ScenarioName(BestScenario) & " reported; ties resolve in the order low, medium, high"
            StyleNote TableCell(ResultsSheet, BlockRow + 13, 1), False
        End If
    'Release the object reference
        Set ResultsSheet = Nothing

End Sub

Private Sub WriteBucketHeader(ByVal ws As Object, ByVal firstCol As Long, ByVal headers As Variant)

'
'-------------------------------------------------------------------------------
'                         WRITE THE BUCKET TABLE HEADER
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes and formats the header of the bucket table of Out_DRC or Out_DRC_SEC.
'
' WHY THIS EXISTS
'   The bucket table sits to the right of the obligor or group table, from column
'   DRC_BUCKET_COL (column J) or DRC_SEC_BUCKET_COL (column N) of the table area,
'   and needs its own header.
'
' INPUTS
'   ws
'     Out_DRC or Out_DRC_SEC sheet
'
'   firstCol
'     Table column of the first caption
'
'   headers
'     Array of the column captions
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the column captions, then applies the header font, fill, alignment and
'   borders.
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   TableCell, FormatBorders (CORE_Sheet); HeaderCaption (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteBucketHeader"

    Dim ColumnIndex             As Long          'Column being written
    Dim LastOffset              As Long          'Offset of the last caption

'-------------------------------------------------------------------------------
' WRITE CAPTIONS
'-------------------------------------------------------------------------------
    'Write the caption of each column
        LastOffset = UBound(headers) - LBound(headers)
        For ColumnIndex = 0 To LastOffset
            TableCell(ws, LAYOUT_HEADER_ROW, firstCol + ColumnIndex).Value = _
                HeaderCaption(headers(LBound(headers) + ColumnIndex))
        Next ColumnIndex

'-------------------------------------------------------------------------------
' FORMAT HEADER
'-------------------------------------------------------------------------------
    'Format the header cells; ignore formatting errors, then draw the borders
        On Error Resume Next
        With ws.Range(TableCell(ws, LAYOUT_HEADER_ROW, firstCol), _
            TableCell(ws, LAYOUT_HEADER_ROW, firstCol + LastOffset))
            .Font.Bold = True
            .Font.Size = HEADER_FONT_SIZE
            .Font.Color = COLOR_WHITE
            .Interior.Color = COLOR_OUTPUT_HEADER
            .VerticalAlignment = -4108
            .HorizontalAlignment = -4108
            .WrapText = True
        End With
        On Error GoTo 0
        FormatBorders ws.Range(TableCell(ws, LAYOUT_HEADER_ROW, firstCol), _
            TableCell(ws, LAYOUT_HEADER_ROW, firstCol + LastOffset)), COLOR_GRID, 1

End Sub

Private Sub FormatBucketRows( _
    ByVal ws As Object, _
    ByVal nB As Long, _
    ByVal firstCol As Long, _
    ByVal columnCount As Long, _
    ByVal ratioOffset As Long, _
    ByVal textCount As Long)
'
'-------------------------------------------------------------------------------
'                            FORMAT THE BUCKET ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Formats the data rows of the bucket table of Out_DRC or Out_DRC_SEC.
'
' WHY THIS EXISTS
'   The bucket rows need their own number formats next to the obligor or group
'   table.
'
' INPUTS
'   ws
'     Out_DRC or Out_DRC_SEC sheet
'
'   nB
'     Number of bucket rows
'
'   firstCol
'     Table column of the first column of the bucket table
'
'   columnCount
'     Number of columns of the bucket table
'
'   ratioOffset
'     Offset from firstCol of the ratio column, shown with four decimals
'
'   textCount
'     Number of leading columns shown as text
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Do nothing when there are no bucket rows; format the others and ignore formatting errors
        If nB < 1 Then Exit Sub
        On Error Resume Next
        With ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, firstCol), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, firstCol + columnCount - 1))
            .Font.Size = 10
            .RowHeight = 20.1
            .NumberFormat = "#,##0"
        End With
        FormatBorders ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, firstCol), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, firstCol + columnCount - 1)), COLOR_GRID, 1
        ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, firstCol + ratioOffset), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, firstCol + ratioOffset)).NumberFormat = "0.0000"
        ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, firstCol), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, firstCol + textCount - 1)).NumberFormat = "@"
        On Error GoTo 0

End Sub

Private Sub PutSummary(ByVal ws As Object, ByVal i As Long, ByVal item As String, ByVal value As Variant)

'
'-------------------------------------------------------------------------------
'                              WRITE A SUMMARY ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one item name and its value to a row of Out_Summary.
'
' INPUTS
'   ws
'     Out_Summary sheet
'
'   i
'     Row number below the header
'
'   item, value
'     The item name and its value
'
' RETURNS
'   Nothing
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Write the item and its value
        TableCell(ws, LAYOUT_HEADER_ROW + i, 1).Value = item
        TableCell(ws, LAYOUT_HEADER_ROW + i, 2).Value = value

End Sub

Private Sub WriteKeyRow(ByVal ws As Object, ByVal r As Long, ByVal label As String, ByVal value As Variant)

'
'-------------------------------------------------------------------------------
'                                WRITE A KEY ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a label and a value of the capital requirement block and merges the
'   label cells.
'
' INPUTS
'   ws, r
'     Sheet and row
'
'   label, value
'     The label and its value
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' NOTES
'   A scenario name aligns with the amounts (#206).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Write the label and the value
        TableCell(ws, r, 1).Value = label
        TableCell(ws, r, 3).Value = value
    'Align, merge and embolden, ignoring errors
        On Error Resume Next
        TableCell(ws, r, 3).HorizontalAlignment = -4152
        ws.Range(TableCell(ws, r, 1), TableCell(ws, r, 2)).Merge
        TableCell(ws, r, 1).Font.Bold = True
        On Error GoTo 0

End Sub

Private Sub WriteSectionHeading(ByVal ws As Object, ByVal r As Long, ByVal text As String, ByVal nCols As Long)

'
'-------------------------------------------------------------------------------
'                            WRITE A SECTION HEADING
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a heading with a rule under it, across a number of columns.
'
' INPUTS
'   ws, r
'     Sheet and row
'
'   text
'     The heading
'
'   nCols
'     Number of columns the rule spans
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Write the heading text
        TableCell(ws, r, 1).Value = text
    'Format the text and draw the rule, ignoring errors
        On Error Resume Next
        With TableCell(ws, r, 1).Font
            .Bold = True
            .Size = 14
            .Color = COLOR_INPUT_HEADER
        End With
        With ws.Range(TableCell(ws, r, 1), TableCell(ws, r, nCols)).Borders(9)
            .LineStyle = 1
            .Weight = -4138
            .Color = COLOR_INPUT_HEADER
        End With
        ws.Rows(r).RowHeight = 30
        On Error GoTo 0

End Sub

Private Sub StyleTotalRow(ByVal ws As Object, ByVal r As Long, ByVal nCols As Long)

'
'-------------------------------------------------------------------------------
'                               STYLE A TOTAL ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes a row bold on the total fill.
'
' INPUTS
'   ws, r
'     Sheet and row
'
'   nCols
'     Number of columns to style
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Style the row, ignoring errors
        On Error Resume Next
        With ws.Range(TableCell(ws, r, 1), TableCell(ws, r, nCols))
            .Font.Bold = True
            .Interior.Color = COLOR_TOTAL_FILL
        End With
        On Error GoTo 0

End Sub

Private Sub StyleNote(ByVal cell As Object, ByVal isAlert As Boolean)

'
'-------------------------------------------------------------------------------
'                                 STYLE A NOTE
'-------------------------------------------------------------------------------
' PURPOSE
'   Formats a note cell in italics, as an alert or not.
'
' INPUTS
'   cell
'     The note cell
'
'   isAlert
'     True for the alert colors
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Format the note, ignoring errors
        On Error Resume Next
        cell.Font.Italic = True
        cell.Font.Size = 10
        If isAlert Then
            cell.Font.Color = COLOR_FAIL_TEXT
            cell.Interior.Color = COLOR_FAIL_FILL
        Else
            cell.Font.Color = COLOR_NOTE
        End If
        On Error GoTo 0

End Sub

Private Sub WriteLinks( _
    ByVal logSheet As Object, _
    ByVal firstRow As Long, _
    ByRef links() As String, _
    ByVal lineCount As Long)
'
'-------------------------------------------------------------------------------
'                       WRITE THE LINKS OF THE LOG LINES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the HYPERLINK formula of each Log line that has one in its Reference cell.
'
' WHY THIS EXISTS
'   A finding of a validation of the staged rows links to its staged cell (#527). A
'   formula written with the values of a block is not read as a formula by every host
'   of the tests; written as a formula, it is.
'
' INPUTS
'   logSheet
'     Log sheet
'
'   firstRow
'     Sheet row of the first line
'
'   links
'     Formula of each line (1 To lineCount), blank for a line without a link
'
'   lineCount
'     Number of lines
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds each run of consecutive lines with a link and writes its formulas in one
'   call; when the host refuses the run, writes its formulas cell by cell.
'
' ERROR POLICY
'   An error of the cell by cell write is raised.
'
' DEPENDENCIES
'   TableCell (CORE_Sheet).
'
' NOTES
'   The findings of a validation are consecutive lines, so a validation writes few
'   runs.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteLinks"
    Const REFERENCE_COLUMN      As Long = 5         'Table column of Reference

    Dim RunStart                As Long         'First line of the run
    Dim RunEnd                  As Long         'Last line of the run
    Dim RunFormulas()           As Variant      'Formulas of the run, one row per line
    Dim LineIndex               As Long         'Line being taken
    Dim RunRefused              As Boolean      'True when the host refused the run

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Take each run of lines with a link
        RunStart = 1
        Do While RunStart <= lineCount
            If Len(links(RunStart)) = 0 Then
                RunStart = RunStart + 1
            Else
                RunEnd = RunStart
                Do While RunEnd < lineCount
                    If Len(links(RunEnd + 1)) = 0 Then Exit Do
                    RunEnd = RunEnd + 1
                Loop
    'Write the run in one call, or cell by cell when the host refuses it
                ReDim RunFormulas(1 To RunEnd - RunStart + 1, 1 To 1)
                For LineIndex = RunStart To RunEnd
                    RunFormulas(LineIndex - RunStart + 1, 1) = links(LineIndex)
                Next LineIndex
                On Error Resume Next
                Err.Clear
                logSheet.Range(TableCell(logSheet, firstRow + RunStart - 1, REFERENCE_COLUMN), _
                    TableCell(logSheet, firstRow + RunEnd - 1, REFERENCE_COLUMN)).Formula = RunFormulas
                RunRefused = (Err.Number <> 0)
                On Error GoTo 0
                If RunRefused Then
                    For LineIndex = RunStart To RunEnd
                        TableCell(logSheet, firstRow + LineIndex - 1, REFERENCE_COLUMN).Formula = links(LineIndex)
                    Next LineIndex
                End If
                RunStart = RunEnd + 1
            End If
        Loop

End Sub

Private Sub WriteBlock( _
    ByVal targetSheet As Object, _
    ByVal firstRow As Long, _
    ByVal firstColumn As Long, _
    ByRef block As Variant, _
    ByVal rowCount As Long, _
    ByVal columnCount As Long)
'
'-------------------------------------------------------------------------------
'                      WRITE A BLOCK OF VALUES TO A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the rows of a table to a sheet in one pass.
'
' WHY THIS EXISTS
'   One write of a block is much faster than one write per cell, and every table of
'   this module is written the same way.
'
' INPUTS
'   targetSheet
'     Sheet to write
'
'   firstRow
'     Sheet row of the first row of the block
'
'   firstColumn
'     Table column of the first column of the block
'
'   block
'     Values to write, an array (1 To rowCount, 1 To columnCount)
'
'   rowCount
'     Number of rows, at least 1
'
'   columnCount
'     Number of columns, at least 1
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the block at once. When the host refuses it, for example for a very long
'   text, writes it cell by cell and leaves the cell of an Empty value untouched.
'
' ERROR POLICY
'   An error of the write cell by cell is raised.
'
' DEPENDENCIES
'   TableCell (CORE_Sheet)
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteBlock"

    Dim Target                  As Object   'Cells of the block
    Dim RowIndex                As Long     'Row being written
    Dim ColumnIndex             As Long     'Column being written
    Dim BlockRefused            As Boolean  'True when the host refused the block

'-------------------------------------------------------------------------------
' WRITE BLOCK
'-------------------------------------------------------------------------------
    'Write the block at once
        Set Target = targetSheet.Range(TableCell(targetSheet, firstRow, firstColumn), _
            TableCell(targetSheet, firstRow + rowCount - 1, firstColumn + columnCount - 1))
        On Error Resume Next
        Err.Clear
        Target.Value = block
        BlockRefused = (Err.Number <> 0)
        On Error GoTo 0
    'Write cell by cell when the host refused the block, for example for a very long text
        If BlockRefused Then
            For RowIndex = 1 To rowCount
                For ColumnIndex = 1 To columnCount
                    If Not IsEmpty(block(RowIndex, ColumnIndex)) Then
                        TableCell(targetSheet, firstRow + RowIndex - 1, firstColumn + ColumnIndex - 1).Value = _
                            block(RowIndex, ColumnIndex)
                    End If
                Next ColumnIndex
            Next RowIndex
        End If
    'Release the object reference
        Set Target = Nothing

End Sub

Private Function RowReference(ByVal sheetName As String, ByVal sheetRow As Long) As String

'
'-------------------------------------------------------------------------------
'                             READ THE ID OF A ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the ID in the first column of a row of an input sheet, trimmed; blank when
'   there is none.
'
' INPUTS
'   sheetName
'     Name of the sheet
'
'   sheetRow
'     Row to read
'
' RETURNS
'   The trimmed text of the first table cell of the row, or an empty string when the
'   sheet does not exist or the cell is blank.
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ REFERENCE
'-------------------------------------------------------------------------------
    'Read the first table cell of the row when the sheet exists, ignoring errors
        On Error Resume Next
        If SheetExists(sheetName) Then
            If Not IsBlank(TableCell(GetSheet(sheetName), sheetRow, 1).Value) Then
                RowReference = Trim$(CStr(TableCell(GetSheet(sheetName), sheetRow, 1).Value))
            End If
        End If
        On Error GoTo 0

End Function

'
'-------------------------------------------------------------------------------
'
'                           THE STATE OF THE OUTPUTS
'
'-------------------------------------------------------------------------------
'

Public Sub WriteOutputsState(ByVal state As String)

'
'-------------------------------------------------------------------------------
'                        WRITE THE STATE OF THE OUTPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows the state of the outputs in the brand bar of Results and Out_Summary.
'
' WHY THIS EXISTS
'   A total that no longer matches the inputs must not be read, copied or exported as
'   current (#596).
'
' INPUTS
'   state
'     OUTPUTS_CURRENT, OUTPUTS_OUT_OF_DATE or OUTPUTS_NONE
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes "Outputs: " and the state, right-aligned and in bold, in the state cell of
'   each of the two sheets that exists: light green for CURRENT, light amber for OUT OF
'   DATE and grey for NONE. Then calculates Cover, whose status reads these sheets, and
'   Results, whose warning of incomplete results reads Out_Summary (#640).
'
' ERROR POLICY
'   The text writes raise; the formatting and the calculations are best effort.
'
' DEPENDENCIES
'   SheetExists, GetSheet (CORE_Sheet); SH_RESULTS, SH_OUT_SUMMARY, SH_COVER, OUTPUTS_*,
'   RESULTS_STATE_COLUMN, SUMMARY_STATE_COLUMN, the COLOR_* palette (CORE_Config).
'
' NOTES
'   The caller opens the write window: the sheets are protected. Every command that
'   changes the outputs ends here, so calculating Cover and Results here keeps their
'   status, total, last run and warning current also when Excel calculates by hand.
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
    Const PROC_NAME             As String = "CORE_Output.WriteOutputsState"

    Dim SheetNames              As Variant      'The two sheets
    Dim StateColumns            As Variant      'The column of the state on each
    Dim SheetIndex              As Long         'Sheet being written
    Dim StateCell               As Object       'Cell of the state
    Dim TextColor               As Long         'Color of the text

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Pick the color of the state
        Select Case state
            Case OUTPUTS_CURRENT
                TextColor = COLOR_PASS_FILL
            Case OUTPUTS_OUT_OF_DATE
                TextColor = COLOR_WARN_FILL
            Case Else
                TextColor = COLOR_NAV_TEXT
        End Select
    'Write the state on each sheet that exists
        SheetNames = Array(SH_RESULTS, SH_OUT_SUMMARY)
        StateColumns = Array(RESULTS_STATE_COLUMN, SUMMARY_STATE_COLUMN)
        For SheetIndex = LBound(SheetNames) To UBound(SheetNames)
            If SheetExists(CStr(SheetNames(SheetIndex))) Then
                Set StateCell = GetSheet(CStr(SheetNames(SheetIndex))).Cells(OUTPUTS_STATE_ROW, _
                    CLng(StateColumns(SheetIndex)))
                StateCell.Value = OUTPUTS_STATE_PREFIX & state
                On Error Resume Next
                StateCell.HorizontalAlignment = -4152  'xlRight
                StateCell.Font.Bold = True
                StateCell.Font.Size = 10
                StateCell.Font.Color = TextColor
                On Error GoTo 0
            End If
        Next SheetIndex
    'Calculate Cover and the warning of Results, which Excel leaves as they were when it
    'calculates by hand (#640)
        On Error Resume Next
        If SheetExists(SH_COVER) Then GetSheet(SH_COVER).Calculate
        If SheetExists(SH_RESULTS) Then GetSheet(SH_RESULTS).Calculate
        On Error GoTo 0
    'Release the cell
        Set StateCell = Nothing

End Sub

Public Function ShownOutputsState() As String

'
'-------------------------------------------------------------------------------
'                        READ THE STATE THE OUTPUTS SHOW
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the state of the outputs as Results shows it.
'
' WHY THIS EXISTS
'   A check writes the state only when it changed, so that it opens no write window
'   for nothing (#596).
'
' INPUTS
'   None
'
' RETURNS
'   The state after "Outputs: ", or an empty text when Results is missing or shows none.
'
' BEHAVIOR
'   Reads the state cell of Results.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   SheetExists, GetSheet (CORE_Sheet); SH_RESULTS, OUTPUTS_STATE_ROW,
'   RESULTS_STATE_COLUMN, OUTPUTS_STATE_PREFIX (CORE_Config).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.ShownOutputsState"

    Dim Shown                   As String       'Text of the state cell

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Read the cell and drop the prefix
        On Error Resume Next
        If SheetExists(SH_RESULTS) Then
            Shown = CStr(GetSheet(SH_RESULTS).Cells(OUTPUTS_STATE_ROW, RESULTS_STATE_COLUMN).Value)
        End If
        On Error GoTo 0
        If Left$(Shown, Len(OUTPUTS_STATE_PREFIX)) = OUTPUTS_STATE_PREFIX Then
            ShownOutputsState = Mid$(Shown, Len(OUTPUTS_STATE_PREFIX) + 1)
        End If

End Function

Public Sub WriteRunFingerprint(ByVal fingerprint As String)

'
'-------------------------------------------------------------------------------
'                     KEEP THE FINGERPRINT OF THE LAST RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the fingerprint of what the last run read in a hidden cell of Results, or
'   clears it.
'
' WHY THIS EXISTS
'   The check of the state of the outputs compares the workbook with it (#596); it
'   lives in the workbook, so it survives a save and a reopening.
'
' INPUTS
'   fingerprint
'     Sixteen hexadecimal digits; an empty text clears the cell
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes "FP" and the digits in the brand bar of Results, so that no host reads them as
'   a number, with the number format ;;; so that the cell shows nothing, and hides it
'   from the formula bar of the protected sheet.
'
' ERROR POLICY
'   The text write raises; the formatting is best effort.
'
' DEPENDENCIES
'   GetSheet (CORE_Sheet); SH_RESULTS, OUTPUTS_STATE_ROW, RESULTS_MARK_COLUMN,
'   RUN_MARK_PREFIX (CORE_Config).
'
' NOTES
'   The caller opens the write window.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteRunFingerprint"

    Dim MarkCell                As Object       'Cell of the fingerprint

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Write the fingerprint, or clear it, and keep it out of sight
        Set MarkCell = GetSheet(SH_RESULTS).Cells(OUTPUTS_STATE_ROW, RESULTS_MARK_COLUMN)
        If Len(fingerprint) = 0 Then
            MarkCell.Value = vbNullString
        Else
            MarkCell.Value = RUN_MARK_PREFIX & fingerprint
        End If
        On Error Resume Next
        MarkCell.NumberFormat = ";;;"
        MarkCell.FormulaHidden = True
        On Error GoTo 0
    'Release the object reference
        Set MarkCell = Nothing

End Sub

Public Function StoredRunFingerprint() As String

'
'-------------------------------------------------------------------------------
'                     READ THE FINGERPRINT OF THE LAST RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the fingerprint that the last successful run kept on Results.
'
' WHY THIS EXISTS
'   The check of the state of the outputs compares the workbook with it (#596).
'
' INPUTS
'   None
'
' RETURNS
'   The digits of the hidden cell without "FP"; an empty text when there is none or
'   Results is missing.
'
' BEHAVIOR
'   Reads the cell that WriteRunFingerprint writes.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   SheetExists, GetSheet (CORE_Sheet); SH_RESULTS, OUTPUTS_STATE_ROW,
'   RESULTS_MARK_COLUMN, RUN_MARK_PREFIX (CORE_Config).
'
' NOTES
'   A cell without the prefix holds no fingerprint. The cell is read by its Value, then
'   by its Formula: LibreOffice returns no Value for a text whose number format hides
'   it, once the workbook is saved and opened again, and Excel may return no Formula
'   for a cell whose formula is hidden on a protected sheet.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.StoredRunFingerprint"

    Dim MarkCell                As Object       'Cell of the fingerprint
    Dim Stored                  As String       'Text of the hidden cell

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Read the cell, ignoring a missing sheet
        On Error Resume Next
        If SheetExists(SH_RESULTS) Then
            Set MarkCell = GetSheet(SH_RESULTS).Cells(OUTPUTS_STATE_ROW, RESULTS_MARK_COLUMN)
            Stored = Trim$(CStr(MarkCell.Value))
            If Left$(Stored, Len(RUN_MARK_PREFIX)) <> RUN_MARK_PREFIX Then Stored = Trim$(CStr(MarkCell.Formula))
        End If
        On Error GoTo 0
        If Left$(Stored, Len(RUN_MARK_PREFIX)) = RUN_MARK_PREFIX Then
            StoredRunFingerprint = Mid$(Stored, Len(RUN_MARK_PREFIX) + 1)
        End If
    'Release the object reference
        Set MarkCell = Nothing

End Function
