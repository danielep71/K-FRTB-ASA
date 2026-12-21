Attribute VB_Name = "CORE_Sheet"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Sheet
'-------------------------------------------------------------------------------
' PURPOSE
'   The sheet layer: looks a sheet up, returns the cells of its table area, formats
'   tables in the workbook palette, writes the empty state of an output sheet and
'   opens the write windows that lift and restore the sheet protection. No regulatory
'   logic and no calculation live here.
'
' WHY THIS EXISTS
'   The input layer, the output layer, the commands and the workbook builder reach the
'   sheets through these helpers, so each of those rules is written once, and no
'   calculation module needs them (#475).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Offers these groups of procedures:
'     - sheets: look up, return a table cell, clear the table area
'     - formatting of table headers, data rows and borders, and the print area
'     - output placeholders
'     - sheet and workbook protection write windows
'
' ERROR POLICY
'   GetSheet raises vbObjectError + ERR_APP for a missing sheet, WriteOutputPlaceholder
'   for a sheet that is not an output. Formatting is cosmetic: a host that rejects a
'   format property leaves the cell unformatted instead of stopping the run. BeginWrite
'   raises vbObjectError + ERR_APP, naming the sheets, when a sheet or the workbook
'   structure has a password of its own.
'
' DEPENDENCIES
'   CORE_Config for sheet names, layout and palette; CORE_Util for ERR_APP and
'   HeaderCaption.
'
' NOTES
'   The procedures were in CORE_Util until the calculation was separated from the
'   sheets (#475). No calculation module calls them: the check of worksheet access
'   (tools/sheet_access.py) fails if one does.
'
'   The sheets and the workbook structure are protected without a password; a command
'   that writes to locked cells opens a write window with BeginWrite and closes it with
'   EndWrite (#349).
'
'   The module also runs in LibreOffice Calc with VBA support for the automated tests.
'   It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   Sheets: SheetExists, GetSheet, TableCell, ClearTableArea.
'   Formatting: WriteTableHeader, WriteHeaderNotes, FormatDataRows, FormatBorders,
'   ExtendPrintArea.
'   Output placeholders: WriteOutputPlaceholder.
'   Protection: BeginWrite, EndWrite, CloseWriteWindows, LiftSheetProtection, RestoreSheetProtection,
'   AllowShapeChanges.
'
' STATE OWNERSHIP
'   Owns the depth of the open write windows (mWriteDepth): the protection comes back
'   when the outermost window closes. Owns what the outermost window holds of the
'   screen (mScreenHeld, mScreenBeforeWrite) and what KeepsInterfaceOnly learned about
'   the host (mUiOnlyRefused, mHostRead, mHostKnowsMode).
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mWriteDepth             As Long         'Open write windows; the sheets are unprotected above 0
    Private mScreenHeld             As Boolean      'True while the outermost write window holds screen updating off
    Private mScreenBeforeWrite      As Boolean      'ScreenUpdating before the outermost write window opened
    Private mUiOnlyRefused          As Boolean      'True once a host took UserInterfaceOnly and did not keep it
    Private mHostRead               As Boolean      'True once KeepsInterfaceOnly has read the host
    Private mHostKnowsMode          As Boolean      'True when the host answers ProtectionMode


'
'-------------------------------------------------------------------------------
'
'                                    SHEETS
'
'-------------------------------------------------------------------------------
'

Public Function SheetExists(ByVal sheetName As String) As Boolean

'
'-------------------------------------------------------------------------------
'                          TEST WHETHER A SHEET EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the workbook has a worksheet with the given name.
'
' WHY THIS EXISTS
'   Callers test for a sheet before reading it, without handling the error of a missing
'   one.
'
' INPUTS
'   sheetName
'     Name of the worksheet to look for
'
' RETURNS
'   True when the worksheet exists, False when it does not.
'
' BEHAVIOR
'   Looks the worksheet up by name with errors suppressed and reports whether one was
'   found.
'
' ERROR POLICY
'   A missing sheet gives False and does not raise; the error of the lookup is cleared.
'
' DEPENDENCIES
'   ThisWorkbook.Worksheets
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.SheetExists"

    Dim FoundSheet              As Object   'Worksheet with the requested name, or Nothing

'-------------------------------------------------------------------------------
' LOOK UP SHEET
'-------------------------------------------------------------------------------
    'Start with no sheet
        Set FoundSheet = Nothing
    'Look the sheet up by name; a missing sheet leaves Nothing
        On Error Resume Next
        Set FoundSheet = ThisWorkbook.Worksheets(sheetName)
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report whether a sheet was found
        SheetExists = Not (FoundSheet Is Nothing)
    'Release the object reference
        Set FoundSheet = Nothing

End Function

Public Function GetSheet(ByVal sheetName As String) As Object

'
'-------------------------------------------------------------------------------
'                            RETURN A SHEET BY NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the worksheet of the given name.
'
' WHY THIS EXISTS
'   Callers get the sheet or a descriptive error naming the missing sheet.
'
' INPUTS
'   sheetName
'     Name of the worksheet
'
' RETURNS
'   The worksheet.
'
' BEHAVIOR
'   Checks that the sheet exists, then returns it.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP, "Sheet not found: " followed by the name, when the
'   sheet does not exist.
'
' DEPENDENCIES
'   SheetExists, ThisWorkbook.Worksheets
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.GetSheet"

'-------------------------------------------------------------------------------
' VALIDATE SHEET
'-------------------------------------------------------------------------------
    'Reject a missing sheet
        If Not SheetExists(sheetName) Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Sheet not found: " & sheetName
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the worksheet
        Set GetSheet = ThisWorkbook.Worksheets(sheetName)

End Function

Public Function TableCell(ByVal ws As Object, ByVal r As Long, ByVal k As Long) As Object

'
'-------------------------------------------------------------------------------
'                              RETURN A TABLE CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the cell in column k of a table that starts in LAYOUT_FIRST_COL, in row r.
'
' WHY THIS EXISTS
'   Tables start in column C, so callers address their columns by position in the table.
'
' INPUTS
'   ws
'     Sheet that holds the table
'
'   r
'     Row of the cell
'
'   k
'     Column of the cell within the table; 1 is column C
'
' RETURNS
'   The cell, as an Object.
'
' BEHAVIOR
'   Adds k - 1 to LAYOUT_FIRST_COL and returns that cell of the row.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LAYOUT_FIRST_COL (CORE_Config)
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the cell at the table column
        Set TableCell = ws.Cells(r, LAYOUT_FIRST_COL + k - 1)

End Function

Public Sub ClearTableArea(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                             CLEAR THE TABLE AREA
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears everything from the table header row down, keeping the banner rows and column A.
'
' WHY THIS EXISTS
'   Clear resets the cells to the Normal style, Arial at the bottom of the cell, while
'   every cell of the workbook is Aptos and vertically centered (#206).
'
' INPUTS
'   ws
'     Sheet to clear
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears columns 2 to 60 from LAYOUT_HEADER_ROW to the last row, then sets the font
'   name to FONT_NAME and the vertical alignment to center for columns 1 to 60.
'
' ERROR POLICY
'   Restoring the font and the alignment ignores errors from the host (On Error Resume
'   Next); the clear itself is not guarded.
'
' DEPENDENCIES
'   LAYOUT_HEADER_ROW, FONT_NAME (CORE_Config)
'
' NOTES
'   The vertical alignment value -4108 is xlCenter. Column A is the black column of the
'   navigation bar and holds no data, so Clear must not reach it: it would leave the bar on
'   white below the banner, on every output sheet after a run.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLEAR CELLS
'-------------------------------------------------------------------------------
    'Clear the cells from the header row down, in columns 2 to 60: column A keeps its fill
        ws.Range(ws.Cells(LAYOUT_HEADER_ROW, 2), ws.Cells(ws.Rows.Count, 60)).Clear

'-------------------------------------------------------------------------------
' RESTORE FORMAT
'-------------------------------------------------------------------------------
    'Restore the font and the vertical centering by column, ignoring host errors
        On Error Resume Next
        With ws.Range(ws.Columns(1), ws.Columns(60))
            .Font.Name = FONT_NAME
            .VerticalAlignment = -4108
        End With
        On Error GoTo 0

End Sub

'
'-------------------------------------------------------------------------------
'
'                   TABLE FORMATTING IN THE WORKBOOK PALETTE
'
'-------------------------------------------------------------------------------
'

Public Sub WriteTableHeader( _
    ByVal ws As Object, _
    ByVal r As Long, _
    ByVal headers As Variant, _
    ByVal headerColor As Long)
'
'-------------------------------------------------------------------------------
'                             WRITE A TABLE HEADER
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a header row starting at column C and formats it: white bold text on
'   headerColor.
'
' WHY THIS EXISTS
'   Input and output tables share one header look; the color tells them apart
'   (COLOR_INPUT_HEADER for inputs, COLOR_OUTPUT_HEADER for outputs).
'
' INPUTS
'   ws
'     Sheet to write to
'
'   r
'     Header row
'
'   headers
'     Array of column captions
'
'   headerColor
'     Fill color of the header
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - writes each caption through HeaderCaption
'     - sets bold, size, white font, fill, centered alignment and wrap for the header
'       cells, the first cell left-aligned, and the row height to HEADER_ROW_HEIGHT
'     - draws the borders and extends the print area
'
' ERROR POLICY
'   Formatting ignores errors from the host (On Error Resume Next).
'
' DEPENDENCIES
'   TableCell, HeaderCaption, FormatBorders, ExtendPrintArea, HEADER_FONT_SIZE, HEADER_ROW_HEIGHT,
'   COLOR_WHITE, COLOR_GRID
'
' NOTES
'   The alignment value -4108 is xlCenter and -4131 is xlLeft.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.WriteTableHeader"

    Dim HeaderIndex             As Long 'Caption being written
    Dim ColumnCount             As Long 'Columns written

'-------------------------------------------------------------------------------
' WRITE CAPTIONS
'-------------------------------------------------------------------------------
    'Write the caption of each header
        ColumnCount = 0
        For HeaderIndex = LBound(headers) To UBound(headers)
            ColumnCount = ColumnCount + 1
            TableCell(ws, r, ColumnCount).Value = HeaderCaption(headers(HeaderIndex))
        Next HeaderIndex

'-------------------------------------------------------------------------------
' FORMAT HEADER
'-------------------------------------------------------------------------------
    'Format the header cells, ignoring host errors; the key column is left-aligned
        On Error Resume Next
        With ws.Range(TableCell(ws, r, 1), TableCell(ws, r, ColumnCount))
            .Font.Bold = True
            .Font.Size = HEADER_FONT_SIZE
            .Font.Color = COLOR_WHITE
            .Interior.Color = headerColor
            .VerticalAlignment = -4108
            .HorizontalAlignment = -4108
            .WrapText = True
        End With
        TableCell(ws, r, 1).HorizontalAlignment = -4131
        ws.Rows(r).RowHeight = HEADER_ROW_HEIGHT
        On Error GoTo 0

'-------------------------------------------------------------------------------
' DRAW BORDERS
'-------------------------------------------------------------------------------
    'Draw the borders and extend the print area
        FormatBorders ws.Range(TableCell(ws, r, 1), TableCell(ws, r, ColumnCount)), COLOR_GRID, 1
        ExtendPrintArea ws, r, LAYOUT_FIRST_COL + ColumnCount - 1

End Sub

Public Sub WriteHeaderNotes(ByVal ws As Object, ByVal r As Long, ByVal notes As Variant)

'
'-------------------------------------------------------------------------------
'                        WRITE THE NOTES OF A HEADER ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Puts a note on each cell of a table header row, which Excel shows when the pointer
'   rests on the header.
'
' WHY THIS EXISTS
'   The input sheets explain each field in a note on its header, as the reference template
'   does (#346).
'
' INPUTS
'   ws
'     Sheet of the table
'
'   r
'     Header row
'
'   notes
'     Array with the text of each column, in the order of the columns; an empty text puts
'     no note
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Leaves a header cell as it is when it already holds the note, or holds none and needs
'   none. Otherwise, opens a protected sheet once (LiftSheetProtection), removes the note of
'   the cell and adds the new one, sized to its text. Protects the sheet again at the end
'   when it opened it (RestoreSheetProtection).
'
' ERROR POLICY
'   Best effort (On Error Resume Next): a host that refuses a note, or its size, leaves the
'   header as it is. A note that cannot be read counts as a note that differs: it is
'   written again, or removed when the header needs none (#427).
'
' DEPENDENCIES
'   TableCell, LiftSheetProtection, RestoreSheetProtection.
'
' NOTES
'   A sheet protected for the interface only may refuse a new note to a macro, as it refuses
'   a conditional format, so the sheet is opened for the notes. Load sample data rebuilds
'   the input sheets, whose 40 notes are already in place: comparing the text first saves
'   removing and adding them each time (#425). A kept note keeps its size, which follows
'   its text.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-05
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.WriteHeaderNotes"
    Const NOTE_WIDTH            As Double = 300     'Width of a note, in points
    Const NOTE_LINE_HEIGHT      As Double = 12.75   'Height of one line of a note, in points
    Const NOTE_LINE_CHARS       As Long = 52        'Characters on one line of a note

    Dim NoteIndex               As Long         'Position of the note in the array
    Dim NoteCell                As Object       'Header cell that takes the note
    Dim NoteText                As String       'Text of the note
    Dim HasNote                 As Boolean      'True when the header cell holds a note
    Dim CurrentText             As String       'Text of the note the cell holds
    Dim Opened                  As Boolean      'True once the protection was asked to lift
    Dim WasLifted               As Boolean      'True when the sheet was protected and is open for the notes

'-------------------------------------------------------------------------------
' WRITE THE NOTES
'-------------------------------------------------------------------------------
    'Ignore errors from the host
        On Error Resume Next
    'Replace the note of each header cell that differs, sized to the lines of its text
        For NoteIndex = LBound(notes) To UBound(notes)
            Set NoteCell = TableCell(ws, r, NoteIndex - LBound(notes) + 1)
            NoteText = CStr(notes(NoteIndex))
            'Read the note the cell holds; an error leaves a note that differs
            HasNote = True
            CurrentText = vbNullString
            HasNote = Not (NoteCell.Comment Is Nothing)
            If HasNote Then CurrentText = NoteCell.Comment.Text
            'Write only a note that differs
            If HasNote <> (Len(NoteText) > 0) Or CurrentText <> NoteText Then
                'Open a protected sheet before the first change
                If Not Opened Then
                    WasLifted = LiftSheetProtection(ws)
                    Opened = True
                End If
                NoteCell.ClearComments
                If Len(NoteText) > 0 Then
                    NoteCell.AddComment NoteText
                    NoteCell.Comment.Shape.Width = NOTE_WIDTH
                    NoteCell.Comment.Shape.Height = NOTE_LINE_HEIGHT * (Len(NoteText) \ NOTE_LINE_CHARS + 2)
                End If
            End If
        Next NoteIndex
    'Protect the sheet again and restore normal error handling
        If WasLifted Then RestoreSheetProtection ws
        On Error GoTo 0
    'Release the object reference
        Set NoteCell = Nothing

End Sub

Public Sub FormatDataRows( _
    ByVal ws As Object, _
    ByVal r1 As Long, _
    ByVal r2 As Long, _
    ByVal nCols As Long, _
    ByVal firstNumCol As Long, _
    ByVal numberFormat As String, _
    ByVal isInput As Boolean)
'
'-------------------------------------------------------------------------------
'                            FORMAT TABLE DATA ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Formats rows r1 to r2 of a table of nCols columns: thin grey borders, 10 pt, an
'   optional number format for columns firstNumCol to nCols, and the input fill when the
'   cells are meant to be edited.
'
' WHY THIS EXISTS
'   Every table shares one data row look, and the input cells stay editable on a
'   protected sheet (#349).
'
' INPUTS
'   ws
'     Sheet to format
'
'   r1, r2
'     First and last row; nothing happens when r2 < r1
'
'   nCols
'     Number of table columns
'
'   firstNumCol
'     First column that takes the number format; 0 for none
'
'   numberFormat
'     Number format text; blank for none
'
'   isInput
'     True to fill the cells with COLOR_INPUT_CELL and unlock them
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the font size to 10 and the row height to 20.1 for the range, then the input
'   fill and unlocked state if isInput, draws the borders, applies the number format and
'   extends the print area.
'
' ERROR POLICY
'   Formatting ignores errors from the host (On Error Resume Next).
'
' DEPENDENCIES
'   TableCell, FormatBorders, ExtendPrintArea, COLOR_INPUT_CELL, COLOR_GRID
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE RANGE
'-------------------------------------------------------------------------------
    'Do nothing for an empty row range
        If r2 < r1 Then Exit Sub

'-------------------------------------------------------------------------------
' FORMAT ROWS
'-------------------------------------------------------------------------------
    'Format the cells, ignoring host errors; an input cell stays editable on a protected sheet (#349)
        On Error Resume Next
        With ws.Range(TableCell(ws, r1, 1), TableCell(ws, r2, nCols))
            .Font.Size = 10
            .RowHeight = 20.1
            If isInput Then
                .Interior.Color = COLOR_INPUT_CELL
                .Locked = False
            End If
        End With
    'Draw the borders
        FormatBorders ws.Range(TableCell(ws, r1, 1), TableCell(ws, r2, nCols)), COLOR_GRID, 1
    'Apply the number format to the numeric columns
        If firstNumCol > 0 And numberFormat <> vbNullString Then
            ws.Range(TableCell(ws, r1, firstNumCol), TableCell(ws, r2, nCols)).NumberFormat = numberFormat
        End If
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXTEND PRINT AREA
'-------------------------------------------------------------------------------
    'Grow the print area to the formatted rows
        ExtendPrintArea ws, r2, LAYOUT_FIRST_COL + nCols - 1

End Sub

Public Sub ExtendPrintArea(ByVal ws As Object, ByVal lastRow As Long, ByVal lastCol As Long)

'
'-------------------------------------------------------------------------------
'                             EXTEND THE PRINT AREA
'-------------------------------------------------------------------------------
' PURPOSE
'   Grows a bounded print area with the explicitly formatted tables.
'
' WHY THIS EXISTS
'   UsedRange is not used because whole-column or whole-row formatting may make it
'   excessively large. Output sheets remain unbounded because their results grow at
'   runtime.
'
' INPUTS
'   ws
'     Sheet to update
'
'   lastRow
'     Last row to include
'
'   lastCol
'     Last column to include
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing for Results, Log and the sheets whose name begins with "Out_".
'   Otherwise, when the sheet has a print area, enlarges lastRow and lastCol to cover
'   it, then sets the print area from cell B1 to the last row and column.
'
' ERROR POLICY
'   Errors from the host are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   ws.PageSetup, SH_RESULTS, SH_LOG (CORE_Config)
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.ExtendPrintArea"

    Dim CurrentArea             As Object   'Existing print area
    Dim OldLast                 As Long     'Last row or column of the existing print area

'-------------------------------------------------------------------------------
' SKIP OUTPUT SHEETS
'-------------------------------------------------------------------------------
    'Leave the output sheets unbounded
        If ws.Name = SH_RESULTS Or ws.Name = SH_LOG Or Left$(ws.Name, 4) = "Out_" Then Exit Sub

'-------------------------------------------------------------------------------
' SET PRINT AREA
'-------------------------------------------------------------------------------
    'Keep an existing print area inside the new one, ignoring host errors
        On Error Resume Next
        If ws.PageSetup.PrintArea <> vbNullString Then
            Set CurrentArea = ws.Range(ws.PageSetup.PrintArea)
            OldLast = CurrentArea.Row + CurrentArea.Rows.Count - 1
            If OldLast > lastRow Then lastRow = OldLast
            OldLast = CurrentArea.Column + CurrentArea.Columns.Count - 1
            If OldLast > lastCol Then lastCol = OldLast
        End If
    'Set the print area from column B to the last row and column
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(1, 2), ws.Cells(lastRow, lastCol)).Address
        On Error GoTo 0
    'Release the object reference
        Set CurrentArea = Nothing

End Sub

Public Sub FormatBorders(ByVal target As Object, ByVal color As Long, ByVal lineStyle As Long)

'
'-------------------------------------------------------------------------------
'                          DRAW THE BORDERS OF A RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Draws thin borders on every edge of a range, addressing each edge explicitly.
'
' WHY THIS EXISTS
'   Collection-wide border setters are not consistently implemented by spreadsheet
'   compatibility hosts.
'
' INPUTS
'   target
'     Range to format
'
'   color
'     Border color
'
'   lineStyle
'     Border line style
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each border index 7 to 12, sets weight 2 (xlThin), the line style and the color.
'
' ERROR POLICY
'   Errors from the host are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   target.Borders
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.FormatBorders"

    Dim EdgeIndex               As Long 'Border index being set

'-------------------------------------------------------------------------------
' DRAW BORDERS
'-------------------------------------------------------------------------------
    'Draw each edge, ignoring host errors
        On Error Resume Next
        For EdgeIndex = 7 To 12
            With target.Borders(EdgeIndex)
                .Weight = 2
                .LineStyle = lineStyle
                .Color = color
            End With
        Next EdgeIndex
        On Error GoTo 0

End Sub

'
'-------------------------------------------------------------------------------
'
'                              OUTPUT PLACEHOLDERS
'
'-------------------------------------------------------------------------------
'

Public Sub WriteOutputPlaceholder( _
    ByVal ws As Object, _
    Optional ByVal note As String = "No results yet: press Run FRTB-ASA.", _
    Optional ByVal isAlert As Boolean = False)
'
'-------------------------------------------------------------------------------
'                          WRITE AN OUTPUT PLACEHOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the empty state of an output sheet (Results, Out_*, Log) below a cleared
'   table area: the column headers in the header row (on Out_DRC also the bucket table
'   from column J, on Out_DRC_SEC from column N) and a note in the first data row.
'
' WHY THIS EXISTS
'   The build, Clear outputs and a failed run all show this state.
'
' INPUTS
'   ws
'     Output sheet
'
'   note
'     Text for the first data row; the default asks to press Run FRTB-ASA
'
'   isAlert
'     True to show the note with the fail colors
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - chooses the column headers of the sheet
'     - writes the header row
'     - on Out_DRC and Out_DRC_SEC writes and formats the bucket table header, in
'       J5:P5 and N5:U5
'     - writes the note in italics in the first data row, in the note color or, for an
'       alert, the fail colors
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP ("Not an output sheet") for any other sheet.
'   Formatting ignores errors from the host (On Error Resume Next).
'
' DEPENDENCIES
'   WriteTableHeader, HeaderCaption, FormatBorders, TableCell, the SH_* names and
'   COLOR_* constants (CORE_Config)
'
' NOTES
'   The alignment value -4108 is xlCenter.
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
    Const PROC_NAME             As String = "CORE_Sheet.WriteOutputPlaceholder"

    Dim Headers                 As Variant  'Column headers of the sheet
    Dim ColumnIndex             As Long     'Bucket header column being written
    Dim BucketHeaders           As Variant  'Headers of the bucket table; Empty for none
    Dim BucketColumn            As Long     'Sheet column of the first bucket header
    Dim BucketRange             As Object   'Cells of the bucket header

'-------------------------------------------------------------------------------
' CHOOSE HEADERS
'-------------------------------------------------------------------------------
    'Pick the column headers of the output sheet
        Select Case ws.Name
            Case SH_RESULTS
                Headers = Array("Risk class", "Component", "Low", "Medium", "High")
            Case SH_OUT_SUMMARY
                Headers = Array("Item", "Value")
            Case SH_OUT_CLASS
                Headers = Array("RiskClass", "Component", "Scenario", "Capital", "Buckets", "AltSbUsed")
            Case SH_OUT_BUCKETS
                Headers = Array("RiskClass", "Component", "Scenario", "Bucket", "Kb", "Sb", "RiskFactors", "Note")
            Case SH_OUT_DRC
                Headers = Array("Obligor", "Bucket", "CreditQuality", "RW", "NetLong", "NetShort")
                BucketHeaders = Array("Bucket", "NetLong", "NetShort", "HBR", "WeightedLong", "WeightedShort", "DRC")
                BucketColumn = 10
            Case SH_OUT_DRC_SEC
                Headers = Array("Portfolio", "Pool", "Tranche", "Product", "Bucket", "RW", "NetLong", "NetShort", _
                    "Weighted", "Capped")
                BucketHeaders = Array("Portfolio", "Bucket", "NetLong", "NetShort", "WtS", "WeightedLong", _
                    "WeightedShort", "DRC")
                BucketColumn = 14
            Case SH_LOG
                Headers = Array("Level", "Source", "Message", "Row", "Reference", "Code", "Field", "Origin")
            Case Else
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    "Not an output sheet: " & ws.Name
        End Select

'-------------------------------------------------------------------------------
' WRITE HEADER
'-------------------------------------------------------------------------------
    'Write the header row
        WriteTableHeader ws, LAYOUT_HEADER_ROW, Headers, COLOR_OUTPUT_HEADER

'-------------------------------------------------------------------------------
' WRITE BUCKET HEADER
'-------------------------------------------------------------------------------
    'On Out_DRC and Out_DRC_SEC, write the bucket table header from column J or N
        If BucketColumn > 0 Then
            For ColumnIndex = 0 To UBound(BucketHeaders)
                ws.Cells(LAYOUT_HEADER_ROW, BucketColumn + ColumnIndex).Value = _
                    HeaderCaption(BucketHeaders(ColumnIndex))
            Next ColumnIndex
            Set BucketRange = ws.Range(ws.Cells(LAYOUT_HEADER_ROW, BucketColumn), _
                ws.Cells(LAYOUT_HEADER_ROW, BucketColumn + UBound(BucketHeaders)))
            ' Aligned as the obligor table (#206); host errors are ignored
            On Error Resume Next
            With BucketRange
                .Font.Bold = True
                .Font.Size = HEADER_FONT_SIZE
                .Font.Color = COLOR_WHITE
                .Interior.Color = COLOR_OUTPUT_HEADER
                .WrapText = True
                .VerticalAlignment = -4108
                .HorizontalAlignment = -4108
            End With
            On Error GoTo 0
            FormatBorders BucketRange, COLOR_GRID, 1
        End If

'-------------------------------------------------------------------------------
' WRITE NOTE
'-------------------------------------------------------------------------------
    'Write the note in the first data row
        TableCell(ws, LAYOUT_FIRST_DATA_ROW, 1).Value = note
    'Show the note in italics, in the fail colors for an alert, ignoring host errors
        On Error Resume Next
        ws.Rows(LAYOUT_FIRST_DATA_ROW).RowHeight = 20.1
        With TableCell(ws, LAYOUT_FIRST_DATA_ROW, 1)
            .Font.Italic = True
            If isAlert Then
                .Font.Color = COLOR_FAIL_TEXT
                .Interior.Color = COLOR_FAIL_FILL
            Else
                .Font.Color = COLOR_NOTE
            End If
        End With
        On Error GoTo 0
    'Release the object reference
        Set BucketRange = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                                  PROTECTION
'
'-------------------------------------------------------------------------------
'

Public Sub BeginWrite()

'
'-------------------------------------------------------------------------------
'                              OPEN A WRITE WINDOW
'-------------------------------------------------------------------------------
' PURPOSE
'   Opens a write window: a command may write to locked cells and to the workbook structure
'   until the outermost window closes.
'
' WHY THIS EXISTS
'   The sheets and the workbook structure are protected, and a command that writes to
'   locked cells needs them open to it (#349).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   At the outermost level, turns screen updating off, then opens the way through
'   SetProtection with errors suppressed and keeps the error. In Excel that protects each
'   sheet for the interface only, once (a sheet already protected that way is left alone),
'   and unprotects the workbook structure; elsewhere it unprotects the sheets and the
'   structure. When that failed, protects again what the call removed, gives screen
'   updating back and raises the kept error. Then adds 1 to the depth of open windows.
'
' ERROR POLICY
'   Raises the error of SetProtection, naming the sheets, when one of them or the
'   workbook structure has a password of its own, and leaves everything as it found it.
'
' DEPENDENCIES
'   SetProtection
'
' NOTES
'   Windows can nest; only the first one opens the way and holds screen updating off. A
'   caller that turned it off before, as a run does, finds it off when the window closes.
'   Protection for the interface only is not saved in the file and is lost when the
'   workbook closes: the first window of a session applies it again, which takes a moment;
'   after that a window costs only the structure.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.BeginWrite"

    Dim ErrorNumber             As Long     'Number of the error of SetProtection
    Dim ErrorSource             As String   'Source of the error of SetProtection
    Dim ErrorDescription        As String   'Description of the error of SetProtection

'-------------------------------------------------------------------------------
' OPEN WINDOW
'-------------------------------------------------------------------------------
    'At the outermost window, hold the screen, lift the protection and keep any error
        If mWriteDepth = 0 Then
            On Error Resume Next
            mScreenBeforeWrite = Application.ScreenUpdating
            Application.ScreenUpdating = False
            mScreenHeld = True
            SetProtection False
            ErrorNumber = Err.Number
            ErrorSource = Err.Source
            ErrorDescription = Err.Description
            ' Put back what this call removed
            If ErrorNumber <> 0 Then
                SetProtection True
                Application.ScreenUpdating = mScreenBeforeWrite
                mScreenHeld = False
            End If
            On Error GoTo 0
            If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource
        End If
    'Count the open window
        mWriteDepth = mWriteDepth + 1

End Sub

Public Sub EndWrite()

'
'-------------------------------------------------------------------------------
'                             CLOSE A WRITE WINDOW
'-------------------------------------------------------------------------------
' PURPOSE
'   Closes a write window and, with the outermost one, protects the sheets and the
'   workbook structure again.
'
' WHY THIS EXISTS
'   A command whose body raised calls it before it raises, so it never raises itself: a
'   host that refuses the protection leaves the workbook unprotected, which the Excel
'   check reports.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Subtracts 1 from the depth of open windows when it is above 0. When the depth is
'   then 0, closes the way through SetProtection (in Excel the workbook structure is protected
'   again and so is a sheet that is not yet protected for the interface only, such as one made
'   inside the window; the others stay as they are) and gives screen updating back the value
'   it had before the window opened.
'
' ERROR POLICY
'   Never raises: the errors of SetProtection are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   SetProtection
'
' NOTES
'   Screen updating is touched only when an outermost window held it off.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLOSE WINDOW
'-------------------------------------------------------------------------------
    'Count the closed window
        If mWriteDepth > 0 Then mWriteDepth = mWriteDepth - 1
    'With the outermost window, protect again and give the screen back, ignoring errors
        If mWriteDepth = 0 Then
            On Error Resume Next
            SetProtection True
            If mScreenHeld Then
                Application.ScreenUpdating = mScreenBeforeWrite
                mScreenHeld = False
            End If
            On Error GoTo 0
        End If

End Sub

Public Sub CloseWriteWindows()

'
'-------------------------------------------------------------------------------
'                            CLOSE ALL WRITE WINDOWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Closes every open write window at once and protects the sheets again.
'
' WHY THIS EXISTS
'   A caller that caught an error between a BeginWrite and its EndWrite needs the
'   protection back.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the depth of open windows to 1 and calls EndWrite.
'
' ERROR POLICY
'   As EndWrite: never raises.
'
' DEPENDENCIES
'   EndWrite
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLOSE WINDOWS
'-------------------------------------------------------------------------------
    'Collapse the open windows to one, then close it
        mWriteDepth = 1
        EndWrite

End Sub

Private Sub SetProtection(ByVal turnOn As Boolean)

'
'-------------------------------------------------------------------------------
'                       PROTECT OR UNPROTECT THE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Protects or unprotects every managed sheet and the workbook structure, all without a
'   password; in Excel the sheets are protected for the interface only.
'
' WHY THIS EXISTS
'   BeginWrite and EndWrite open and close the write windows through it.
'
' INPUTS
'   turnOn
'     True to protect, False to unprotect
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In Excel, for each sheet of ManagedSheets that exists, turning on or off: leaves it alone
'   when it is protected for the interface only; otherwise unprotects it, unlocks its input
'   cells and protects it for the interface only, so that a macro writes to it and the user
'   interface still cannot. A sheet is protected that way once a session; a sheet made inside a
'   window is protected when the window closes. A host that takes the option but does not
'   keep it, such as LibreOffice, is found on the first sheet: that sheet is opened, and
'   protected the old way when turning on. Elsewhere, for each sheet:
'     - unprotects it when protected
'     - when turning on, unlocks its input cells and protects it
'     - records the sheet when an error occurred or, when turning off, when it is
'       still protected
'   Then does the same for the workbook structure, in every host, and raises when anything
'   was recorded.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP, with the source "CORE_Sheet", naming the sheets, and
'   the workbook structure, that have a password of their own. Errors of the host calls
'   are collected, not raised one by one.
'
' DEPENDENCIES
'   ManagedSheets (CORE_Config), SheetExists, GetSheet, UnlockInputCells, ProtectSheet,
'   KeepsInterfaceOnly
'
' NOTES
'   The message asks to remove the password (Review > Unprotect Sheet or Protect
'   Workbook) and run again: the workbook itself needs no password. Protection for the
'   interface only is not saved in the file: a workbook opens protected as before, and
'   its first window protects it that way again.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Sheet.SetProtection"

    Dim SheetNames              As Variant  'Names of the managed sheets
    Dim SheetIndex              As Long     'Sheet being processed
    Dim TargetSheet             As Object   'Sheet being processed
    Dim BlockedNames            As String   'Names of the sheets that refused, separated by commas
    Dim ErrorText               As String   'Message for the sheets and the structure that refused

'-------------------------------------------------------------------------------
' LIST SHEETS
'-------------------------------------------------------------------------------
    'Get the managed sheets
        SheetNames = ManagedSheets()

'-------------------------------------------------------------------------------
' PROCESS SHEETS
'-------------------------------------------------------------------------------
    'Unprotect each sheet, and protect it again when turning on; record a sheet that refuses
        For SheetIndex = LBound(SheetNames) To UBound(SheetNames)
            If SheetExists(CStr(SheetNames(SheetIndex))) Then
                Set TargetSheet = GetSheet(CStr(SheetNames(SheetIndex)))
                On Error Resume Next
                Err.Clear
                If KeepsInterfaceOnly() Then
                    ' Protect for the interface only, once: a macro writes to the sheet, the user cannot.
                    ' Opening and closing a window do the same, so a sheet made inside a window is protected at its end
                    If Not (TargetSheet.ProtectContents And TargetSheet.ProtectionMode) Then
                        ' An empty password never prompts
                        If TargetSheet.ProtectContents Then TargetSheet.Unprotect ""
                        If Err.Number = 0 Then
                            UnlockInputCells TargetSheet
                            ProtectSheet TargetSheet
                        End If
                        ' A host that takes the option and does not keep it: open the sheet, use the old
                        ' way from now on, and protect this sheet the old way when the window closes, as
                        ' the sheets after it are
                        If Err.Number = 0 Then
                            If Not TargetSheet.ProtectionMode Then
                                TargetSheet.Unprotect ""
                                mUiOnlyRefused = True
                                If turnOn Then ProtectSheet TargetSheet
                            End If
                        End If
                    End If
                    If Err.Number <> 0 Then
                        BlockedNames = BlockedNames & IIf(BlockedNames = vbNullString, "", ", ") & TargetSheet.Name
                    End If
                Else
                    ' An empty password never prompts
                    If TargetSheet.ProtectContents Then TargetSheet.Unprotect ""
                    If turnOn And Err.Number = 0 Then
                        UnlockInputCells TargetSheet
                        ProtectSheet TargetSheet
                    End If
                    If Err.Number <> 0 Then
                        BlockedNames = BlockedNames & IIf(BlockedNames = vbNullString, "", ", ") & TargetSheet.Name
                    ElseIf Not turnOn Then
                        If TargetSheet.ProtectContents Then
                            BlockedNames = BlockedNames & IIf(BlockedNames = vbNullString, "", ", ") & TargetSheet.Name
                        End If
                    End If
                End If
                On Error GoTo 0
            End If
        Next SheetIndex

'-------------------------------------------------------------------------------
' PROCESS WORKBOOK STRUCTURE
'-------------------------------------------------------------------------------
    'Unprotect the workbook structure, and protect it again when turning on
        On Error Resume Next
        Err.Clear
        If ThisWorkbook.ProtectStructure Then ThisWorkbook.Unprotect ""
        If turnOn And Err.Number = 0 Then ThisWorkbook.Protect Structure:=True, Windows:=False
    'Record a structure that refuses
        If Err.Number <> 0 Then
            ErrorText = "The workbook structure has a password of its own. "
        ElseIf Not turnOn Then
            If ThisWorkbook.ProtectStructure Then
                ErrorText = "The workbook structure has a password of its own. "
            End If
        End If
        On Error GoTo 0

'-------------------------------------------------------------------------------
' RAISE FOR REFUSALS
'-------------------------------------------------------------------------------
    'Name the sheets that refuse
        If BlockedNames <> vbNullString Then
            ErrorText = ErrorText & "The sheet(s) " & BlockedNames & " have a password of their own. "
        End If
    'Raise one error for everything that refused
        If ErrorText <> vbNullString Then
            Err.Raise vbObjectError + ERR_APP, "CORE_Sheet", ErrorText & _
                "Remove it (Review > Unprotect Sheet or Protect Workbook) and run again: the workbook itself needs no password."
        End If
    'Release the object reference
        Set TargetSheet = Nothing

End Sub

Private Sub UnlockInputCells(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                            UNLOCK THE INPUT CELLS
'-------------------------------------------------------------------------------
' PURPOSE
'   Unlocks the cells in the input fill on the sheets that hold input cells, once,
'   before the first protection.
'
' WHY THIS EXISTS
'   A workbook that the sync updated keeps its own cell formats, and one made before the
'   protection has every cell locked.
'
' INPUTS
'   ws
'     Sheet to unlock
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing for a sheet that is not Control, In_* or P_*. Reads the lock state of
'   the used range and leaves a sheet with an unlocked cell already alone, so a built
'   workbook pays one property read. Otherwise unlocks each cell of the sheet whose fill
'   is COLOR_INPUT_CELL, covering the pre-formatted input rows of an In_* sheet, and on an
'   In_* sheet the rows below them in each column of the input fill, down to the last row
'   of the sheet (#517).
'
' ERROR POLICY
'   Not handled here; the caller (SetProtection) runs it with errors suppressed.
'
' DEPENDENCIES
'   SH_CONTROL, LAYOUT_FIRST_DATA_ROW, INPUT_ROWS, COLOR_INPUT_CELL (CORE_Config)
'
' NOTES
'   The pre-formatted input rows are empty, which a host may leave out of the used
'   range.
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
    Const PROC_NAME             As String = "CORE_Sheet.UnlockInputCells"

    Dim InputCell               As Object   'Cell being tested
    Dim LockState               As Variant  'Lock state of the used range; Null when mixed
    Dim LastRow                 As Long     'Last row to test
    Dim LastColumn              As Long     'Last column to test
    Dim ColumnIndex             As Long     'Column of an input sheet whose rows below the fill are unlocked

'-------------------------------------------------------------------------------
' SELECT SHEETS
'-------------------------------------------------------------------------------
    'Leave the sheets that hold no input cells alone
        If Not (ws.Name = SH_CONTROL Or Left$(ws.Name, 3) = "In_" Or Left$(ws.Name, 2) = "P_") Then Exit Sub
    'Leave a sheet alone when some cells are unlocked already (Null) or none are locked
        LockState = ws.UsedRange.Locked
        If VarType(LockState) <> vbBoolean Then Exit Sub
        If Not LockState Then Exit Sub

'-------------------------------------------------------------------------------
' FIND RANGE
'-------------------------------------------------------------------------------
    'Find the last row and column of the used range
        LastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
        LastColumn = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    'Include the pre-formatted input rows, which a host may leave out of the used range
        If Left$(ws.Name, 3) = "In_" And LastRow < LAYOUT_FIRST_DATA_ROW + INPUT_ROWS - 1 Then
            LastRow = LAYOUT_FIRST_DATA_ROW + INPUT_ROWS - 1
        End If

'-------------------------------------------------------------------------------
' UNLOCK CELLS
'-------------------------------------------------------------------------------
    'Unlock each cell in the input fill
        For Each InputCell In ws.Range(ws.Cells(1, 1), ws.Cells(LastRow, LastColumn)).Cells
            If InputCell.Interior.Color = COLOR_INPUT_CELL Then InputCell.Locked = False
        Next InputCell
    'Unlock the rows below the pre-formatted ones in each input column, so a longer portfolio fits
        If Left$(ws.Name, 3) = "In_" Then
            For ColumnIndex = 1 To LastColumn
                If ws.Cells(LAYOUT_FIRST_DATA_ROW, ColumnIndex).Interior.Color = COLOR_INPUT_CELL Then
                    ws.Range(ws.Cells(LAYOUT_FIRST_DATA_ROW + INPUT_ROWS, ColumnIndex), _
                        ws.Cells(ws.Rows.Count, ColumnIndex)).Locked = False
                End If
            Next ColumnIndex
        End If

End Sub

Public Function LiftSheetProtection(ByVal ws As Object) As Boolean

'
'-------------------------------------------------------------------------------
'                        LIFT THE PROTECTION OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Unprotects a sheet for a change that protection for the interface only does not allow a
'   macro to make, and tells the caller whether it has to protect the sheet again.
'
' WHY THIS EXISTS
'   Excel refuses a macro some changes on a sheet protected for the interface only, such as
'   adding a conditional format; the full check found no key highlight after Reset parameters.
'
' INPUTS
'   ws
'     Sheet to open
'
' RETURNS
'   True when the sheet was protected and is not any more; False when it was not protected,
'   or when it could not be opened.
'
' BEHAVIOR
'   Unprotects the sheet, which has no password, when it is protected.
'
' ERROR POLICY
'   An error from the host counts as a sheet that stays protected (On Error Resume Next).
'
' DEPENDENCIES
'   None
'
' NOTES
'   Pair every call that returns True with RestoreSheetProtection.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' LIFT
'-------------------------------------------------------------------------------
    'Unprotect a protected sheet and report whether it is open now
        On Error Resume Next
        If ws.ProtectContents Then
            ws.Unprotect vbNullString
            LiftSheetProtection = Not ws.ProtectContents
        End If
        On Error GoTo 0

End Function

Public Sub RestoreSheetProtection(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                       RESTORE THE PROTECTION OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Protects a sheet that LiftSheetProtection opened, as every other sheet is protected.
'
' WHY THIS EXISTS
'   A change that Excel refuses on a sheet protected for the interface only is made with the
'   sheet open, and the sheet must not stay open until the write window closes.
'
' INPUTS
'   ws
'     Sheet to protect
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ProtectSheet.
'
' ERROR POLICY
'   An error from the host is ignored (On Error Resume Next): SetProtection protects the sheet
'   again when the window closes.
'
' DEPENDENCIES
'   ProtectSheet
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESTORE
'-------------------------------------------------------------------------------
    'Protect the sheet
        On Error Resume Next
        ProtectSheet ws
        On Error GoTo 0

End Sub

Public Sub AllowShapeChanges(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                   LET A MACRO CHANGE THE SHAPES OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Protects a sheet for the interface only again when it lost that option, so a macro can
'   move a shape and change its fill.
'
' WHY THIS EXISTS
'   Protection for the interface only is not saved in the file: after the workbook is opened
'   again, the first click on a button would find its sheet protected for macros too, and
'   the pressed look would fail before any write window applied the option again (#436).
'
' INPUTS
'   ws
'     Sheet of the clicked shape
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In a host that keeps the option (Excel), when the sheet is protected and not for the
'   interface only, unprotects it, which has no password, and protects it again through
'   ProtectSheet. Otherwise changes nothing. Leaves screen updating and the workbook
'   structure alone, so the press stays visible.
'
' ERROR POLICY
'   Not handled here: an error reaches the caller, PressFeedback, which skips the press.
'
' DEPENDENCIES
'   KeepsInterfaceOnly, ProtectSheet
'
' NOTES
'   SetProtection does the same for every sheet at the first write window of a session.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PROTECT
'-------------------------------------------------------------------------------
    'Protect the sheet again for the interface only when it lost the option
        If KeepsInterfaceOnly() Then
            If ws.ProtectContents And Not ws.ProtectionMode Then
                ws.Unprotect vbNullString
                ProtectSheet ws
            End If
        End If

End Sub

Private Sub ProtectSheet(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                                PROTECT A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Protects a sheet without a password: the input sheets and the staging sheets accept
'   inserted rows, sorting and the autofilter on their unlocked cells; every other sheet
'   is protected completely. In Excel the protection is for the interface only: a macro
'   can still write.
'
' INPUTS
'   ws
'     Sheet to protect
'
' ERROR POLICY
'   Not handled here; the caller (SetProtection) runs it with errors suppressed.
'
' DEPENDENCIES
'   KeepsInterfaceOnly; STAGING_PREFIX (CORE_Config)
'
' NOTES
'   UserInterfaceOnly is set in Excel only: the other hosts do not take it.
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
    Dim TakesRows               As Boolean      'True for a sheet whose rows a person fills: In_* and Import_*

'-------------------------------------------------------------------------------
' PROTECT
'-------------------------------------------------------------------------------
    'Tell the sheets whose rows a person fills
        TakesRows = (Left$(ws.Name, 3) = "In_" Or Left$(ws.Name, Len(STAGING_PREFIX)) = STAGING_PREFIX)
    'Protect the sheet, allowing rows, sorting and filtering on those sheets, for the interface only in Excel
        If KeepsInterfaceOnly() Then
            If TakesRows Then
                ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True, _
                    AllowInsertingRows:=True, AllowSorting:=True, AllowFiltering:=True
            Else
                ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True
            End If
        ElseIf TakesRows Then
            ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                AllowInsertingRows:=True, AllowSorting:=True, AllowFiltering:=True
        Else
            ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
        End If

End Sub

Private Function KeepsInterfaceOnly() As Boolean

'
'-------------------------------------------------------------------------------
'               TELL A HOST THAT PROTECTS FOR THE INTERFACE ONLY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the host protects a sheet for the interface only: Excel.
'
' WHY THIS EXISTS
'   Protection for the interface only is an Excel feature; the LibreOffice tests run the same
'   modules with the sheets unprotected and protected again around each write window. The
'   name LibreOffice gives its application is Excel's, so the host is told by the feature.
'
' INPUTS
'   None
'
' RETURNS
'   True when a sheet answers ProtectionMode and no sheet has refused to keep the option.
'
' BEHAVIOR
'   Reads ProtectionMode of the first sheet once and keeps the answer in the module's state;
'   SetProtection turns the answer to False when a sheet protected for the interface only does
'   not report it.
'
' ERROR POLICY
'   An error reading the property counts as another host (On Error Resume Next).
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
'   2026-11-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Mode                    As Variant      'ProtectionMode of the first sheet, read to test the host

'-------------------------------------------------------------------------------
' READ THE HOST
'-------------------------------------------------------------------------------
    'Read the property the first time: a host that does not know it protects the old way
        If Not mHostRead Then
            On Error Resume Next
            Mode = ThisWorkbook.Worksheets(1).ProtectionMode
            mHostKnowsMode = (Err.Number = 0 And VarType(Mode) = vbBoolean)
            Err.Clear
            On Error GoTo 0
            mHostRead = True
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the answer
        KeepsInterfaceOnly = mHostKnowsMode And Not mUiOnlyRefused

End Function
