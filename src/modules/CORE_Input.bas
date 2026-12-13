Attribute VB_Name = "CORE_Input"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Input
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the rows of the input sheets into arrays for the calculation modules.
'
' WHY THIS EXISTS
'   The calculation modules do not reach a worksheet (#475): they work on arrays, and
'   this module is the only one that reads the input rows for them. The check of
'   tools/sheet_access.py lists it among the modules that may hold a sheet.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   ReadInputRows returns the data rows of an input sheet as one array of cell values,
'   read from the sheet in one pass. In the column the caller names as a flag, a number
'   that the cell shows as TRUE or FALSE becomes that flag, so the calculation module
'   tells a flag from its value alone on every host (#144).
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util (the sheet helpers).
'
' NOTES
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   ReadInputRows.
'
' STATE OWNERSHIP
'   Owns no state. Reads the input sheets.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

Public Function ReadInputRows( _
    ByVal sheetName As String, _
    ByVal columnCount As Long, _
    ByRef rowCount As Long, _
    Optional ByVal flagColumn As Long = 0) As Variant
'
'------------------------------------------------------------------------------
'                        READ THE ROWS OF AN INPUT SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the data rows of an input sheet as an array of the values of their cells.
'
' WHY THIS EXISTS
'   A calculation module works on the rows without holding the sheet (#475), and the
'   rows are read from the sheet at once and not cell by cell.
'
' INPUTS
'   sheetName
'     Name of the input sheet
'
'   columnCount
'     Number of table columns to read, from the first; fewer than 2 are read as 2
'
'   rowCount
'     Receives the number of data rows
'
'   flagColumn
'     Table column that holds a flag, 0 or omitted for none
'
' RETURNS
'   An array (1 To rowCount, 1 To columnCount) of the values of the cells, as the cell
'   gives them; row 1 is the first data row of the sheet (LAYOUT_FIRST_DATA_ROW).
'   Empty when the sheet has no data row. In the flag column, a number that its cell
'   shows as TRUE or FALSE is that Boolean.
'
' BEHAVIOR
'   The data rows go from the first data row to the row before the first one whose
'   first two cells are both blank. In order:
'     - reads the cells from the first data row to the last row of the used range as
'       one block
'     - counts the rows of the block before the first one whose first two cells are
'       both blank
'     - copies those rows to an array with lower bounds of 1, whatever bounds the host
'       gave the block
'     - in the flag column, replaces each number by the flag its cell shows, when it
'       shows one (ShownFlag); a blank, a Boolean, a text and an error value stay as
'       they are
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet.
'
' DEPENDENCIES
'   ShownFlag; GetSheet, TableCell, IsBlank (CORE_Util); LAYOUT_FIRST_DATA_ROW
'   (CORE_Config)
'
' NOTES
'   A row below the first blank row is not read, as before #475.
'
'   A workbook saved by LibreOffice stores a Boolean cell as a number formatted to show
'   TRUE or FALSE, which Excel reads as that number. Only such a cell is read a second
'   time, for its text.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Input.ReadInputRows"

    Dim InputSheet              As Object   'Input sheet
    Dim Block                   As Variant  'Cells from the first data row to the end of the used range
    Dim InputRows()             As Variant  'Data rows to return
    Dim LastRow                 As Long     'Last row of the used range
    Dim RowBase                 As Long     'Lower bound of the rows of the block
    Dim ColumnBase              As Long     'Lower bound of the columns of the block
    Dim BlockRows               As Long     'Rows of the block
    Dim RowIndex                As Long     'Row being read
    Dim ColumnIndex             As Long     'Column being read
    Dim CellValue               As Variant  'Value of a cell of the flag column

'------------------------------------------------------------------------------
' PREPARE
'------------------------------------------------------------------------------
    'Read at least the two columns that tell where the rows end
        If columnCount < 2 Then columnCount = 2

'------------------------------------------------------------------------------
' READ BLOCK
'------------------------------------------------------------------------------
    'Get the sheet and the last row of its used range
        rowCount = 0
        Set InputSheet = GetSheet(sheetName)
        LastRow = InputSheet.UsedRange.Row + InputSheet.UsedRange.Rows.Count - 1
    'Return nothing for a sheet without a data row
        If LastRow < LAYOUT_FIRST_DATA_ROW Then Exit Function
    'Read the cells of the data rows at once
        Block = InputSheet.Range(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW, 1), _
            TableCell(InputSheet, LastRow, columnCount)).Value
        RowBase = LBound(Block, 1)
        ColumnBase = LBound(Block, 2)
        BlockRows = UBound(Block, 1) - RowBase + 1

'------------------------------------------------------------------------------
' COUNT ROWS
'------------------------------------------------------------------------------
    'Count the rows before the first one whose first two cells are both blank
        Do While rowCount < BlockRows
            If IsBlank(Block(RowBase + rowCount, ColumnBase)) And _
                IsBlank(Block(RowBase + rowCount, ColumnBase + 1)) Then Exit Do
            rowCount = rowCount + 1
        Loop
        If rowCount = 0 Then Exit Function

'------------------------------------------------------------------------------
' RETURN ROWS
'------------------------------------------------------------------------------
    'Copy the data rows to an array with lower bounds of 1
        ReDim InputRows(1 To rowCount, 1 To columnCount)
        For RowIndex = 1 To rowCount
            For ColumnIndex = 1 To columnCount
                InputRows(RowIndex, ColumnIndex) = Block(RowBase + RowIndex - 1, ColumnBase + ColumnIndex - 1)
            Next ColumnIndex
        Next RowIndex

'------------------------------------------------------------------------------
' RESOLVE FLAGS
'------------------------------------------------------------------------------
    'In the flag column, replace a number that its cell shows as TRUE or FALSE by that flag
        If flagColumn >= 1 And flagColumn <= columnCount Then
            For RowIndex = 1 To rowCount
                CellValue = InputRows(RowIndex, flagColumn)
                If Not IsBlank(CellValue) And Not IsError(CellValue) Then
                    If VarType(CellValue) <> vbBoolean And VarType(CellValue) <> vbString And IsNumeric(CellValue) Then
                        InputRows(RowIndex, flagColumn) = _
                            ShownFlag(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + RowIndex - 1, flagColumn), CellValue)
                    End If
                End If
            Next RowIndex
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows
        ReadInputRows = InputRows

End Function

Private Function ShownFlag(ByVal cell As Object, ByVal cellValue As Variant) As Variant

'
'------------------------------------------------------------------------------
'                      READ THE FLAG A NUMERIC CELL SHOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True or False for a numeric cell that shows TRUE or FALSE, and the number
'   itself for any other numeric cell.
'
' WHY THIS EXISTS
'   A workbook saved by LibreOffice stores a Boolean cell as a number formatted to show
'   TRUE or FALSE, which Excel reads as that number. A cell holding a plain 1 or 0 is
'   not a flag and keeps its number, which the calculation module rejects (#144).
'
' INPUTS
'   cell
'     Cell to read
'
'   cellValue
'     Value of the cell, a number
'
' RETURNS
'   True when the trimmed upper-case text the cell shows is TRUE, False when it is
'   FALSE, cellValue otherwise.
'
' BEHAVIOR
'   Reads the text the cell shows and compares it.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A Boolean-formatted 2 that shows TRUE is True, as the cell shows it.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the flag the cell shows, or the number when it shows none
        Select Case UCase$(Trim$(CStr(cell.Text)))
            Case "TRUE"
                ShownFlag = True
            Case "FALSE"
                ShownFlag = False
            Case Else
                ShownFlag = cellValue
        End Select

End Function
