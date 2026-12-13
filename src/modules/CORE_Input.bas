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
'   read from the sheet in one pass.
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
    ByRef rowCount As Long) As Variant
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
' RETURNS
'   An array (1 To rowCount, 1 To columnCount) of the values of the cells, as the cell
'   gives them; row 1 is the first data row of the sheet (LAYOUT_FIRST_DATA_ROW).
'   Empty when the sheet has no data row.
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
'
' ERROR POLICY
'   A missing sheet raises the error of GetSheet.
'
' DEPENDENCIES
'   GetSheet, TableCell, IsBlank (CORE_Util); LAYOUT_FIRST_DATA_ROW (CORE_Config)
'
' NOTES
'   A row below the first blank row is not read, as before #475.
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
        ReadInputRows = InputRows

End Function
