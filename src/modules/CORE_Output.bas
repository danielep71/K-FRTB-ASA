Attribute VB_Name = "CORE_Output"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Output
'------------------------------------------------------------------------------
' PURPOSE
'   Writes what the calculation modules hold in memory to the output sheets. It holds
'   four of them today: the Log, from the lines of a run that CORE_Util keeps,
'   Out_Buckets and Out_RiskClass, from the rows that CORE_SBM keeps, and Out_DRC,
'   from the obligor and bucket rows that CORE_DRC keeps.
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
'   with their formats. The rows of a table are written in one pass.
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting ignores errors from the
'   host.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util (the lines of the run and the sheet helpers), CORE_SBM and
'   CORE_DRC (the rows of the last run).
'
' NOTES
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   WriteLog; WriteSbmBucketOutput; WriteSbmRiskClassOutput; WriteDrcOutput.
'
' STATE OWNERSHIP
'   Owns no state. Writes the Log sheet, Out_Buckets, Out_RiskClass and Out_DRC; reads
'   the first column of an input sheet for the ID of a row that a line names.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const DRC_BUCKET_COL    As Long = 8 'Bucket table of Out_DRC: 8th table column (J)

Public Sub WriteLog()

'
'------------------------------------------------------------------------------
'                               WRITE THE RUN LOG
'------------------------------------------------------------------------------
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
'       takes the ID in the first column of that row
'     - formats the cell of each reference as text, so that an ID such as 00123
'       stays text
'     - writes the block at once; when the host refuses it, writes it cell by cell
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
'   FormatDataRows (CORE_Util), RowReference, WriteBlock, SH_LOG, LOG_COLUMNS and the
'   COLOR_* constants (CORE_Config)
'
' NOTES
'   The sheet shows what LogMessage wrote line by line before #475: the same cells,
'   formats and order.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteLog"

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

'------------------------------------------------------------------------------
' RESET LOG SHEET
'------------------------------------------------------------------------------
    'Get the Log sheet, clear it and write the header
        Set LogSheet = GetSheet(SH_LOG)
        ClearTableArea LogSheet
        WriteTableHeader LogSheet, LAYOUT_HEADER_ROW, _
            Array("Level", "Source", "Message", "Row", "Reference", "Code", "Field", "Origin"), COLOR_OUTPUT_HEADER
    'Do nothing more for a run without lines
        LineCount = LogLineCount()
        If LineCount = 0 Then Exit Sub

'------------------------------------------------------------------------------
' BUILD BLOCK
'------------------------------------------------------------------------------
    'Size the block: one row per line, one column per column of the Log
        FirstRow = LAYOUT_HEADER_ROW + 1
        ReDim Block(1 To LineCount, 1 To LOG_COLUMNS)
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
            'Keep the reference as text, so that an ID such as 00123 stays text
                If ReferenceText <> vbNullString Then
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

'------------------------------------------------------------------------------
' WRITE BLOCK
'------------------------------------------------------------------------------
    'Write the block at once, or cell by cell when the host refuses it
        WriteBlock LogSheet, FirstRow, 1, Block, LineCount, LOG_COLUMNS

'------------------------------------------------------------------------------
' FORMAT LINES
'------------------------------------------------------------------------------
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

End Sub

Public Sub WriteSbmBucketOutput()

'
'------------------------------------------------------------------------------
'                        WRITE THE BUCKET OUTPUT SHEET
'------------------------------------------------------------------------------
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
'   WriteTableHeader, TableCell, FormatDataRows (CORE_Util); WriteBlock.
'
' NOTES
'   The sheet shows what CORE_SBM wrote cell by cell before #475: the same cells,
'   formats and order.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteSbmBucketOutput"

    Dim OutputSheet             As Object   'Out_Buckets sheet
    Dim BucketRows              As Variant  'Bucket rows of the last run
    Dim BucketCount             As Long     'Number of bucket rows

'------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_BUCKETS)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, _
            Array("RiskClass", "Component", "Scenario", "Bucket", "Kb", "Sb", "RiskFactors", "Note"), COLOR_OUTPUT_HEADER

'------------------------------------------------------------------------------
' WRITE ROWS
'------------------------------------------------------------------------------
    'Write one row per risk class, component, scenario and bucket
        BucketRows = SbmBucketRows(BucketCount)
        If BucketCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, 1, BucketRows, BucketCount, SBM_BUCKET_COLUMNS
        End If

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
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

End Sub

Public Sub WriteSbmRiskClassOutput()

'
'------------------------------------------------------------------------------
'                      WRITE THE RISK CLASS OUTPUT SHEET
'------------------------------------------------------------------------------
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
'   WriteTableHeader, TableCell, FormatDataRows (CORE_Util); WriteBlock.
'
' NOTES
'   The flag column is centered because of #206.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteSbmRiskClassOutput"

    Dim OutputSheet             As Object   'Out_RiskClass sheet
    Dim ClassRows               As Variant  'Risk class rows of the last run
    Dim ClassCount              As Long     'Number of those rows

'------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_CLASS)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, _
            Array("RiskClass", "Component", "Scenario", "Capital", "Buckets", "AltSbUsed"), COLOR_OUTPUT_HEADER

'------------------------------------------------------------------------------
' WRITE ROWS
'------------------------------------------------------------------------------
    'Write one row per risk class, component and scenario
        ClassRows = SbmRiskClassRows(ClassCount)
        WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, 1, ClassRows, ClassCount, SBM_CLASS_COLUMNS

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Format the data rows
        FormatDataRows OutputSheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_HEADER_ROW + ClassCount, _
            SBM_CLASS_COLUMNS, 4, "#,##0", False
    'Center the flag column (#206); ignore formatting errors
        On Error Resume Next
        OutputSheet.Range(TableCell(OutputSheet, LAYOUT_FIRST_DATA_ROW, 6), _
            TableCell(OutputSheet, LAYOUT_HEADER_ROW + ClassCount, 6)).HorizontalAlignment = -4108
        On Error GoTo 0

End Sub

Public Sub WriteDrcOutput()

'
'------------------------------------------------------------------------------
'                          WRITE THE DRC OUTPUT SHEET
'------------------------------------------------------------------------------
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
'   GetSheet, ClearTableArea, WriteTableHeader, TableCell, FormatDataRows (CORE_Util);
'   WriteBlock, WriteBucketHeader, FormatBucketRows.
'
' NOTES
'   The sheet shows what RunDRC wrote cell by cell before #475: the same cells,
'   formats and order.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteDrcOutput"

    Dim OutputSheet             As Object   'Out_DRC sheet
    Dim ObligorRows             As Variant  'Obligor rows of the last run
    Dim ObligorCount            As Long     'Number of obligor rows
    Dim BucketRows              As Variant  'Bucket rows of the last run
    Dim BucketCount             As Long     'Number of bucket rows

'------------------------------------------------------------------------------
' RESET OUTPUT SHEET
'------------------------------------------------------------------------------
    'Locate the output sheet
        Set OutputSheet = GetSheet(SH_OUT_DRC)
    'Clear the table area
        ClearTableArea OutputSheet
    'Write the header of the obligor table
        WriteTableHeader OutputSheet, LAYOUT_HEADER_ROW, _
            Array("Obligor", "Bucket", "CreditQuality", "RW", "NetLong", "NetShort"), COLOR_OUTPUT_HEADER

'------------------------------------------------------------------------------
' WRITE OBLIGOR TABLE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' WRITE BUCKET TABLE
'------------------------------------------------------------------------------
    'Write the header, one row per bucket and the formats of the rows
        WriteBucketHeader OutputSheet
        BucketRows = DrcBucketRows(BucketCount)
        If BucketCount > 0 Then
            WriteBlock OutputSheet, LAYOUT_FIRST_DATA_ROW, DRC_BUCKET_COL, BucketRows, BucketCount, DRC_BUCKET_COLUMNS
        End If
        FormatBucketRows OutputSheet, BucketCount

End Sub

Private Sub WriteBucketHeader(ByVal ws As Object)

'
'------------------------------------------------------------------------------
'                        WRITE THE BUCKET TABLE HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   Writes and formats the header of the bucket table of Out_DRC.
'
' WHY THIS EXISTS
'   The bucket table sits to the right of the obligor table, from column
'   DRC_BUCKET_COL of the table area (column J), and needs its own header.
'
' INPUTS
'   ws
'     Out_DRC sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the seven column captions, then applies the header font, fill, alignment and
'   borders.
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   TableCell, HeaderCaption, FormatBorders (CORE_Util).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteBucketHeader"

    Dim Headers                 As Variant       'Column captions
    Dim ColumnIndex             As Long          'Column being written

'------------------------------------------------------------------------------
' WRITE CAPTIONS
'------------------------------------------------------------------------------
    'Write the caption of each of the seven columns
        Headers = Array("Bucket", "NetLong", "NetShort", "HBR", "WeightedLong", "WeightedShort", "DRC")
        For ColumnIndex = 0 To 6
            TableCell(ws, LAYOUT_HEADER_ROW, DRC_BUCKET_COL + ColumnIndex).Value = HeaderCaption(Headers(ColumnIndex))
        Next ColumnIndex

'------------------------------------------------------------------------------
' FORMAT HEADER
'------------------------------------------------------------------------------
    'Format the header cells; ignore formatting errors, then draw the borders
        On Error Resume Next
        With ws.Range(TableCell(ws, LAYOUT_HEADER_ROW, DRC_BUCKET_COL), _
            TableCell(ws, LAYOUT_HEADER_ROW, DRC_BUCKET_COL + 6))
            .Font.Bold = True
            .Font.Size = HEADER_FONT_SIZE
            .Font.Color = COLOR_WHITE
            .Interior.Color = COLOR_OUTPUT_HEADER
            .VerticalAlignment = -4108
            .HorizontalAlignment = -4108
            .WrapText = True
        End With
        On Error GoTo 0
        FormatBorders ws.Range(TableCell(ws, LAYOUT_HEADER_ROW, DRC_BUCKET_COL), _
            TableCell(ws, LAYOUT_HEADER_ROW, DRC_BUCKET_COL + 6)), COLOR_GRID, 1

End Sub

Private Sub FormatBucketRows(ByVal ws As Object, ByVal nB As Long)

'
'------------------------------------------------------------------------------
'                            FORMAT THE BUCKET ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Formats the data rows of the bucket table of Out_DRC.
'
' WHY THIS EXISTS
'   The bucket rows need their own number formats next to the obligor table.
'
' INPUTS
'   ws
'     Out_DRC sheet
'
'   nB
'     Number of bucket rows
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Formatting errors are ignored (On Error Resume Next).
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Do nothing when there are no bucket rows; format the others and ignore formatting errors
        If nB < 1 Then Exit Sub
        On Error Resume Next
        With ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, DRC_BUCKET_COL), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, DRC_BUCKET_COL + 6))
            .Font.Size = 10
            .RowHeight = 20.1
            .NumberFormat = "#,##0"
        End With
        FormatBorders ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, DRC_BUCKET_COL), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, DRC_BUCKET_COL + 6)), COLOR_GRID, 1
        ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, DRC_BUCKET_COL + 3), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, DRC_BUCKET_COL + 3)).NumberFormat = "0.0000"
        ws.Range(TableCell(ws, LAYOUT_FIRST_DATA_ROW, DRC_BUCKET_COL), _
            TableCell(ws, LAYOUT_HEADER_ROW + nB, DRC_BUCKET_COL)).NumberFormat = "@"
        On Error GoTo 0

End Sub

Private Sub WriteBlock( _
    ByVal targetSheet As Object, _
    ByVal firstRow As Long, _
    ByVal firstColumn As Long, _
    ByRef block As Variant, _
    ByVal rowCount As Long, _
    ByVal columnCount As Long)
'
'------------------------------------------------------------------------------
'                      WRITE A BLOCK OF VALUES TO A SHEET
'------------------------------------------------------------------------------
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
'   TableCell (CORE_Util)
'
' NOTES
'   None
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Output.WriteBlock"

    Dim Target                  As Object   'Cells of the block
    Dim RowIndex                As Long     'Row being written
    Dim ColumnIndex             As Long     'Column being written
    Dim BlockRefused            As Boolean  'True when the host refused the block

'------------------------------------------------------------------------------
' WRITE BLOCK
'------------------------------------------------------------------------------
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

End Sub

Private Function RowReference(ByVal sheetName As String, ByVal sheetRow As Long) As String

'
'------------------------------------------------------------------------------
'                             READ THE ID OF A ROW
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ REFERENCE
'------------------------------------------------------------------------------
    'Read the first table cell of the row when the sheet exists, ignoring errors
        On Error Resume Next
        If SheetExists(sheetName) Then
            If Not IsBlank(TableCell(GetSheet(sheetName), sheetRow, 1).Value) Then
                RowReference = Trim$(CStr(TableCell(GetSheet(sheetName), sheetRow, 1).Value))
            End If
        End If
        On Error GoTo 0

End Function
