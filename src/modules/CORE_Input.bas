Attribute VB_Name = "CORE_Input"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Input
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the rows of the input sheets and the tables of the parameter sheets into
'   arrays for the calculation modules.
'
' WHY THIS EXISTS
'   The calculation modules do not reach a worksheet (#475): they work on arrays, and
'   this module is the only one that reads the input rows and the parameter tables for
'   them. The check of tools/sheet_access.py lists it among the modules that may hold a
'   sheet.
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
'   ReadParameterTables returns the tagged tables of the Control and P_* sheets that the
'   caller names, each with its data rows or with the error met when it was read.
'   FindTagRow returns the row of the heading of a tagged table.
'
' ERROR POLICY
'   ReadInputRows raises the error of GetSheet for a missing sheet. ReadParameterTables
'   does not raise for a table: it keeps a missing sheet, a missing table, a blank key
'   or a blank data row with the table, and CORE_Util.ParameterTable raises it when a
'   loader asks for the table.
'
' DEPENDENCIES
'   CORE_Config, CORE_Sheet (the sheet helpers), CORE_Util (the conversions and the
'   fields of a parameter table).
'
' NOTES
'   A tagged table starts with a heading cell in column C whose text begins with
'   "[TAG]"; the next row is the header and data rows continue to the next tag or
'   used-range end. Blank keys and internal blank rows are errors rather than a silent
'   end of the table.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   ReadInputRows; ReadParameterTables; FindTagRow.
'
' STATE OWNERSHIP
'   Owns no state. Reads the input sheets and the parameter sheets.
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const TAG_SCAN_ROWS     As Long = 1000  'Rows searched for a table tag

Public Function ReadInputRows( _
    ByVal sheetName As String, _
    ByVal columnCount As Long, _
    ByRef rowCount As Long, _
    Optional ByVal flagColumn As Long = 0) As Variant
'
'-------------------------------------------------------------------------------
'                        READ THE ROWS OF AN INPUT SHEET
'-------------------------------------------------------------------------------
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
'   ShownFlag; GetSheet, TableCell (CORE_Sheet); IsBlank (CORE_Util); LAYOUT_FIRST_DATA_ROW
'   (CORE_Config)
'
' NOTES
'   A row below the first blank row is not read, as before #475.
'
'   A workbook saved by LibreOffice stores a Boolean cell as a number formatted to show
'   TRUE or FALSE, which Excel reads as that number. Only such a cell is read a second
'   time, for its text.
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

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Read at least the two columns that tell where the rows end
        If columnCount < 2 Then columnCount = 2

'-------------------------------------------------------------------------------
' READ BLOCK
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' COUNT ROWS
'-------------------------------------------------------------------------------
    'Count the rows before the first one whose first two cells are both blank
        Do While rowCount < BlockRows
            If IsBlank(Block(RowBase + rowCount, ColumnBase)) And _
                IsBlank(Block(RowBase + rowCount, ColumnBase + 1)) Then Exit Do
            rowCount = rowCount + 1
        Loop
        If rowCount = 0 Then Exit Function

'-------------------------------------------------------------------------------
' RETURN ROWS
'-------------------------------------------------------------------------------
    'Copy the data rows to an array with lower bounds of 1
        ReDim InputRows(1 To rowCount, 1 To columnCount)
        For RowIndex = 1 To rowCount
            For ColumnIndex = 1 To columnCount
                InputRows(RowIndex, ColumnIndex) = Block(RowBase + RowIndex - 1, ColumnBase + ColumnIndex - 1)
            Next ColumnIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' RESOLVE FLAGS
'-------------------------------------------------------------------------------
    'In the flag column, replace a number that its cell shows as TRUE or FALSE by that flag
        If flagColumn >= 1 And flagColumn <= columnCount Then
            For RowIndex = 1 To rowCount
                CellValue = InputRows(RowIndex, flagColumn)
                If Not IsBlank(CellValue) And Not IsError(CellValue) Then
                    If VarType(CellValue) <> vbBoolean And VarType(CellValue) <> vbString And IsNumeric(CellValue) Then
                        InputRows(RowIndex, flagColumn) = _
                            ShownFlag(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + RowIndex - 1, flagColumn), _
                            CellValue)
                    End If
                End If
            Next RowIndex
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the rows
        ReadInputRows = InputRows
    'Release the object reference
        Set InputSheet = Nothing

End Function

Public Function ReadParameterTables(ByRef tableNames As Variant) As Variant

'
'-------------------------------------------------------------------------------
'                           READ THE PARAMETER TABLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the tagged tables of the Control and P_* sheets that the caller names and
'   returns them as one array, a row per table.
'
' WHY THIS EXISTS
'   The loaders of the parameters do not reach a worksheet (#475): the tables are read
'   here, before the load, and the loaders take them from the array.
'
' INPUTS
'   tableNames
'     Sheet and tag of each table, as CORE_Params.ParameterTableNames returns them:
'     a 2D array with the sheet name in column 1 and the tag in column 2
'
' RETURNS
'   An array with the bounds of the rows of tableNames and TABLE_FIELDS columns: the
'   sheet, the tag, the data rows as a 1-based 2D array (Empty for a table without
'   rows), the numbers of rows and columns, the number, source and message of the
'   error met when the table was read (0 and empty texts for none), and the captions
'   of the header row (Empty when the table could not be read).
'
' BEHAVIOR
'   Reads each table with ReadTaggedTable, in the order of tableNames. An error of a
'   table is kept with the table and the next table is read.
'
' ERROR POLICY
'   Does not raise for a table: a missing sheet, a missing table, a blank key and a
'   blank data row are kept in the row of the table, and CORE_Util.ParameterTable
'   raises the error when a loader asks for that table. A run then stops on the first
'   problem in the order of the load, as when each loader read its own sheet.
'
' DEPENDENCIES
'   ReadTaggedTable; TABLE_FIELDS and the TABLE_FIELD_* fields (CORE_Util)
'
' NOTES
'   Every cell of a table is read on its own, as before #475: the parameter tables
'   are small, and a cell read alone gives the same value on every host.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Input.ReadParameterTables"

    Dim Tables()                As Variant  'Tables to return
    Dim TableIndex              As Long     'Table being read
    Dim TableData               As Variant  'Data rows of the table
    Dim RowCount                As Long     'Number of data rows of the table
    Dim ColumnCount             As Long     'Number of columns of the table
    Dim ErrorNumber             As Long     'Error met when the table was read; 0 for none
    Dim ErrorSource             As String   'Source of that error
    Dim ErrorText               As String   'Message of that error
    Dim HeaderCaptions          As Variant  'Captions of the header row of the table

'-------------------------------------------------------------------------------
' READ TABLES
'-------------------------------------------------------------------------------
    'Return nothing when no table is named
        If Not IsArray(tableNames) Then Exit Function
    'Read each table and keep its rows or the error of its read
        ReDim Tables(LBound(tableNames, 1) To UBound(tableNames, 1), 1 To TABLE_FIELDS)
        For TableIndex = LBound(tableNames, 1) To UBound(tableNames, 1)
            TableData = Empty
            HeaderCaptions = Empty
            RowCount = 0
            ColumnCount = 0
            On Error Resume Next
            TableData = ReadTaggedTable(CStr(tableNames(TableIndex, 1)), CStr(tableNames(TableIndex, 2)), _
                RowCount, ColumnCount, HeaderCaptions)
            ErrorNumber = Err.Number
            ErrorSource = Err.Source
            ErrorText = Err.Description
            Err.Clear
            On Error GoTo 0
            If ErrorNumber <> 0 Then
                TableData = Empty
                HeaderCaptions = Empty
                RowCount = 0
                ColumnCount = 0
            End If
            Tables(TableIndex, TABLE_FIELD_SHEET) = CStr(tableNames(TableIndex, 1))
            Tables(TableIndex, TABLE_FIELD_TAG) = CStr(tableNames(TableIndex, 2))
            Tables(TableIndex, TABLE_FIELD_DATA) = TableData
            Tables(TableIndex, TABLE_FIELD_ROWS) = RowCount
            Tables(TableIndex, TABLE_FIELD_COLUMNS) = ColumnCount
            Tables(TableIndex, TABLE_FIELD_ERROR) = ErrorNumber
            Tables(TableIndex, TABLE_FIELD_ERROR_SOURCE) = ErrorSource
            Tables(TableIndex, TABLE_FIELD_ERROR_TEXT) = ErrorText
            Tables(TableIndex, TABLE_FIELD_HEADER) = HeaderCaptions
        Next TableIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the tables
        ReadParameterTables = Tables

End Function

Public Function FindTagRow(ByVal ws As Object, ByVal tag As String) As Long

'
'-------------------------------------------------------------------------------
'                          FIND THE ROW OF A TABLE TAG
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the row of the heading cell of a tagged table.
'
' WHY THIS EXISTS
'   A tagged table is found by the text of its heading in column C, not by a fixed
'   position.
'
' INPUTS
'   ws
'     Sheet to search
'
'   tag
'     Tag text without brackets; the case is ignored
'
' RETURNS
'   The row number, or 0 when no heading in the first TAG_SCAN_ROWS rows begins with the
'   tag.
'
' BEHAVIOR
'   Builds the marker "[TAG]" in upper case, then reads column C from row 1 to
'   TAG_SCAN_ROWS and returns the first row whose trimmed upper-case text begins with
'   the marker.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TAG_SCAN_ROWS; LAYOUT_FIRST_COL (CORE_Config)
'
' NOTES
'   The tests look a table up with it, so it is public.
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
    Const PROC_NAME             As String = "CORE_Input.FindTagRow"

    Dim Marker                  As String   'Upper-case tag in brackets
    Dim RowIndex                As Long     'Row being tested

'-------------------------------------------------------------------------------
' BUILD MARKER
'-------------------------------------------------------------------------------
    'Build the upper-case marker and assume the tag is absent
        Marker = "[" & UCase$(tag) & "]"
        FindTagRow = 0

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Return the first row whose heading begins with the marker
        For RowIndex = 1 To TAG_SCAN_ROWS
            If Left$(UCase$(Trim$(CStr(ws.Cells(RowIndex, LAYOUT_FIRST_COL).Value))), Len(Marker)) = Marker Then
                FindTagRow = RowIndex
                Exit Function
            End If
        Next RowIndex

End Function

Private Function ShownFlag(ByVal cell As Object, ByVal cellValue As Variant) As Variant

'
'-------------------------------------------------------------------------------
'                      READ THE FLAG A NUMERIC CELL SHOWS
'-------------------------------------------------------------------------------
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
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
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

Private Function ReadTaggedTable( _
    ByVal sheetName As String, _
    ByVal tag As String, _
    ByRef nRows As Long, _
    ByRef nCols As Long, _
    ByRef headerCaptions As Variant) As Variant
'
'-------------------------------------------------------------------------------
'                              READ A TAGGED TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the data rows of a tagged table as a 1-based 2D array (rows x columns) and
'   sets nRows and nCols.
'
' WHY THIS EXISTS
'   Parameter tables are read by their tag and must not be truncated silently by a blank
'   key or a gap.
'
' INPUTS
'   sheetName
'     Name of the sheet that holds the table
'
'   tag
'     Tag of the table, without brackets
'
'   nRows
'     Receives the number of data rows
'
'   nCols
'     Receives the number of columns of the header row
'
'   headerCaptions
'     Receives the captions of the header row as a 1-based array, or Empty when the
'     header has no caption
'
' RETURNS
'   The array of cell values, or Empty when the table has no data rows or no columns.
'
' BEHAVIOR
'   In order:
'     - gets the sheet and the row of the tag
'     - counts the header cells in the row below the tag until the first blank, and
'       keeps their captions
'     - walks the rows below the header to the next row whose first cell starts with
'       "[" or to the end of the used range, counting the rows that have data
'     - copies the data rows into the array
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when the sheet or the table is not found, when a data
'   row has a blank first cell (blank key) and when a blank data row precedes a row with
'   data. The messages name the table, the data row and the sheet.
'
' DEPENDENCIES
'   FindTagRow; GetSheet, TableCell (CORE_Sheet); ToText, IsBlank, ERR_APP (CORE_Util)
'
' NOTES
'   ReadParameterTables keeps an error of this function with the table, and
'   CORE_Util.ParameterTable raises it again when a loader asks for the table.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Input.ReadTaggedTable"

    Dim SourceSheet             As Object   'Sheet that holds the table
    Dim TagRow                  As Long     'Row of the tag
    Dim RowIndex                As Long     'Row being read
    Dim ColumnIndex             As Long     'Column being read
    Dim LastRow                 As Long     'Last row of the used range
    Dim FirstBlankRow           As Long     'Data row number of the first blank row, 0 when none
    Dim RowHasData              As Boolean  'True when the row has a non-blank cell
    Dim TableData()             As Variant  'Data rows to return
    Dim Captions()              As Variant  'Captions of the header row

'-------------------------------------------------------------------------------
' LOCATE TABLE
'-------------------------------------------------------------------------------
    'Get the sheet and the row of the tag
        Set SourceSheet = GetSheet(sheetName)
        TagRow = FindTagRow(SourceSheet, tag)
    'Reject a table that is not on the sheet
        If TagRow = 0 Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Table [" & tag & "] not found on sheet " & sheetName
        End If

'-------------------------------------------------------------------------------
' COUNT COLUMNS
'-------------------------------------------------------------------------------
    'Count the header cells below the tag until the first blank
        nCols = 0
        Do While Trim$(CStr(TableCell(SourceSheet, TagRow + 1, nCols + 1).Value)) <> vbNullString
            nCols = nCols + 1
        Loop
    'Keep the captions of the header cells
        headerCaptions = Empty
        If nCols > 0 Then
            ReDim Captions(1 To nCols)
            For ColumnIndex = 1 To nCols
                Captions(ColumnIndex) = Trim$(CStr(TableCell(SourceSheet, TagRow + 1, ColumnIndex).Value))
            Next ColumnIndex
            headerCaptions = Captions
        End If

'-------------------------------------------------------------------------------
' COUNT ROWS
'-------------------------------------------------------------------------------
    'Count the data rows to the next tag or the end of the used range
        nRows = 0
        FirstBlankRow = 0
        LastRow = SourceSheet.UsedRange.Row + SourceSheet.UsedRange.Rows.Count - 1
        For RowIndex = TagRow + 2 To LastRow
            If Left$(ToText(TableCell(SourceSheet, RowIndex, 1).Value), 1) = "[" Then Exit For
            RowHasData = False
            For ColumnIndex = 1 To nCols
                If Not IsBlank(TableCell(SourceSheet, RowIndex, ColumnIndex).Value) Then RowHasData = True
            Next ColumnIndex
            If RowHasData Then
                If IsBlank(TableCell(SourceSheet, RowIndex, 1).Value) Then
                    Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                        "Blank key in [" & tag & "] data row " & RowIndex - TagRow - 1 & _
                        " (" & sheetName & ")"
                End If
                If FirstBlankRow > 0 Then
                    Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                        "Blank data row in [" & tag & "] data row " & FirstBlankRow & _
                        " (" & sheetName & ")"
                End If
                nRows = nRows + 1
            ElseIf FirstBlankRow = 0 Then
                FirstBlankRow = RowIndex - TagRow - 1
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' HANDLE EMPTY TABLE
'-------------------------------------------------------------------------------
    'Return Empty when there are no data rows or no columns
        If nRows = 0 Or nCols = 0 Then
            ReadTaggedTable = Empty
            Exit Function
        End If

'-------------------------------------------------------------------------------
' COPY DATA
'-------------------------------------------------------------------------------
    'Copy the data rows into the array
        ReDim TableData(1 To nRows, 1 To nCols)
        For RowIndex = 1 To nRows
            For ColumnIndex = 1 To nCols
                TableData(RowIndex, ColumnIndex) = TableCell(SourceSheet, TagRow + 1 + RowIndex, ColumnIndex).Value
            Next ColumnIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the array
        ReadTaggedTable = TableData
    'Release the object reference
        Set SourceSheet = Nothing

End Function
