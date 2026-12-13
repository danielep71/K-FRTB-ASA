Attribute VB_Name = "CORE_Output"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Output
'------------------------------------------------------------------------------
' PURPOSE
'   Writes what the calculation modules hold in memory to the output sheets. It holds
'   the Log today: the lines of a run, which CORE_Util keeps in memory, are written to
'   the Log sheet in one pass.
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
'   with their formats.
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet. Formatting ignores errors from the
'   host.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util (the lines of the run and the sheet helpers).
'
' NOTES
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   WriteLog.
'
' STATE OWNERSHIP
'   Owns no state. Writes the Log sheet; reads the first column of an input sheet for
'   the ID of a row that a line names.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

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
'   FormatDataRows (CORE_Util), RowReference, SH_LOG, LOG_COLUMNS and the COLOR_*
'   constants (CORE_Config)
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
    Dim Target                  As Object   'Cells of the lines
    Dim Block()                 As Variant  'Values of the lines, one row per line
    Dim LineCount               As Long     'Lines of the run
    Dim LineIndex               As Long     'Line being written
    Dim ColumnIndex             As Long     'Column being written
    Dim FirstRow                As Long     'Sheet row of the first line
    Dim SheetRow                As Long     'Sheet row a line names, 0 when none
    Dim LevelText               As String   'Level of the line
    Dim ReferenceText           As String   'ID or key of the line
    Dim LookupSheet             As String   'Sheet that holds the ID of the line, blank for none
    Dim BlockRefused            As Boolean  'True when the host refused the block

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
    'Write the block at once
        Set Target = LogSheet.Range(TableCell(LogSheet, FirstRow, 1), _
            TableCell(LogSheet, FirstRow + LineCount - 1, LOG_COLUMNS))
        On Error Resume Next
        Err.Clear
        Target.Value = Block
        BlockRefused = (Err.Number <> 0)
        On Error GoTo 0
    'Write cell by cell when the host refused the block, for example for a very long text
        If BlockRefused Then
            For LineIndex = 1 To LineCount
                For ColumnIndex = 1 To LOG_COLUMNS
                    If Not IsEmpty(Block(LineIndex, ColumnIndex)) Then
                        TableCell(LogSheet, FirstRow + LineIndex - 1, ColumnIndex).Value = Block(LineIndex, ColumnIndex)
                    End If
                Next ColumnIndex
            Next LineIndex
        End If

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
