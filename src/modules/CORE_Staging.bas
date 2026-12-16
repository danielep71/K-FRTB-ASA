Attribute VB_Name = "CORE_Staging"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Staging
'------------------------------------------------------------------------------
' PURPOSE
'   Stages a CSV input file: writes the records the reader holds, as text, on the
'   staging sheet of their kind, keeps a fingerprint of the staged rows and tells
'   whether they changed since their load. Validates the staged rows of all the kinds
'   against the format of the file and the rules of the run.
'
' WHY THIS EXISTS
'   The import has three steps: read, validate and commit. This module is the write of
'   the first one and the second one. The rows of a file are seen and corrected on a
'   staging sheet before any of them reaches an input sheet (#526), and checked there
'   (#527).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   ImportCsvFile reads a file with CORE_CsvReader and decides: a file with a
'   structural finding is rejected and nothing is written; a staging sheet whose rows
'   changed since their load is not replaced unless the caller asks for it; otherwise
'   the records are staged. StageCsvRead writes the records the reader holds: the new
'   rows are built in memory first, the cells are set to text before the values are
'   written, every cell is read back and compared with the file, and on any error the
'   rows and the block of before are put back. ValidateStagedRows checks the staged rows
'   of every kind, logs the findings on their staging sheet, marks their cells, sets
'   VALID or INVALID and keeps the fingerprint of what it judged; a later change of the
'   staged rows, of an input sheet or of a parameter makes the status OUT OF DATE.
'
' ERROR POLICY
'   A finding of the file is an outcome, not an error. An unknown kind, a missing
'   staging sheet, a file that cannot be read, a value longer than a cell holds and a
'   cell that does not read back as the text of the file raise vbObjectError + ERR_APP.
'   An error during the write is raised again after the staging sheet is put back.
'
' DEPENDENCIES
'   CORE_Config for the sheet names, the layout of a staging sheet and the statuses;
'   CORE_Sheet for sheet access, formatting and the write windows; CORE_CsvReader for
'   the records and the findings; CORE_CsvSchema for the kinds and their columns;
'   CORE_Util for ERR_APP and the log; CORE_Input and CORE_Params for the input rows and
'   the parameters; CORE_SBM, CORE_DRC and CORE_RRAO for the rules of the run.
'
' NOTES
'   The fingerprint is kept in a cell of the block above the table, which is locked on
'   the protected sheet. It is not a workbook name: a host of the automated tests does
'   not keep a text in a name, and the fingerprint must be tested where the tests run.
'
'   The workbook has no event code: an edit changes the status when a command of the
'   import next reads the sheet (RefreshStagingStatus), not when the cell is typed.
'
'   A text that starts with an apostrophe is written with the apostrophe doubled: the
'   first one is taken by the sheet as the mark of a text and is not part of the value.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated tests.
'   It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   StagingSheetName: the staging sheet of a kind of file.
'   ImportCsvFile: read a file and stage it, or tell why not, as one text.
'   StageCsvRead: stage the records the reader holds.
'   ClearStaging: empty a staging sheet.
'   StagingStatus, RefreshStagingStatus: the status of a staging sheet, as written and
'   after a check of its rows.
'   StagingHasEdits, StagingFingerprint, StagedRowCount: the rows of a staging sheet
'   against their last load.
'   StagingRefusal, ValidateStagedRows, StagingValidationCurrent: the validation of the
'   staged rows, why it cannot run, and whether it still holds.
'   ImportFindingsText: the findings of the file read last, as lines of a message.
'   FailNextStagingWrite: makes the next write fail, for the test of the rollback.
'
' STATE OWNERSHIP
'   Owns whether the next write must fail (mFailNextWrite), which a test sets and the
'   next write clears. The staged rows and the block above them live on the staging
'   sheets; the records of a file live in CORE_CsvReader. The fingerprint of the last
'   validation lives on every staging sheet that held rows then.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const BINARY_COMPARE    As Long = 0             'vbBinaryCompare
    Private Const CELL_MAX_LENGTH   As Long = 32767         'Most characters a cell holds
    Private Const TEXT_FORMAT       As String = "@"         'Number format of a cell that keeps what is written as text
    Private Const TEXT_MARK         As String = "'"         'A sheet takes it, at the start of a value, as the mark of a text

    'The fingerprint is two sums of the same values, each a polynomial modulo a prime below 2^31
    Private Const HASH_BASE_A       As Double = 131         'Base of the first sum
    Private Const HASH_PRIME_A      As Double = 2147483647  'Its modulus, 2^31 - 1
    Private Const HASH_BASE_B       As Double = 257         'Base of the second sum
    Private Const HASH_PRIME_B      As Double = 2147483629  'Its modulus, 2^31 - 19

    'What the fingerprint is fed before the value of a cell, by the type of the value
    Private Const FEED_BLANK        As Long = 1             'Empty cell
    Private Const FEED_TEXT         As Long = 2             'Text
    Private Const FEED_NUMBER       As Long = 3             'Number
    Private Const FEED_BOOLEAN      As Long = 4             'TRUE or FALSE
    Private Const FEED_OTHER        As Long = 5             'Error value or anything else
    Private Const FEED_ROW_END      As Long = 6             'After the last cell of a row

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mFailNextWrite          As Boolean      'True: the next write of a staging sheet raises after its rows are written


'
'------------------------------------------------------------------------------
'
'                                  THE IMPORT
'
'------------------------------------------------------------------------------
'

Public Function StagingSheetName(ByVal kind As String) As String

'
'------------------------------------------------------------------------------
'                      RETURN THE STAGING SHEET OF A KIND
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the staging sheet that the files of a kind are loaded on.
'
' WHY THIS EXISTS
'   The builder of the workbook, the import and the tests name the sheet of a kind in
'   one place.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS, with the same case
'
' RETURNS
'   The name of the sheet, or an empty text for an unknown kind.
'
' BEHAVIOR
'   Looks the kind up with a Select Case.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   SH_IMP_DELTA, SH_IMP_VEGA, SH_IMP_CURV, SH_IMP_DRC, SH_IMP_DRC_SEC, SH_IMP_RRAO
'   (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the staging sheet of the kind
        Select Case kind
            Case "Delta"
                StagingSheetName = SH_IMP_DELTA
            Case "Vega"
                StagingSheetName = SH_IMP_VEGA
            Case "Curvature"
                StagingSheetName = SH_IMP_CURV
            Case "DRC"
                StagingSheetName = SH_IMP_DRC
            Case "DRC_SEC"
                StagingSheetName = SH_IMP_DRC_SEC
            Case "RRAO"
                StagingSheetName = SH_IMP_RRAO
            Case Else
                StagingSheetName = vbNullString
        End Select

End Function

Public Function ImportCsvFile(ByVal kind As String, ByVal path As String, ByVal replaceEdits As Boolean) As String

'
'------------------------------------------------------------------------------
'                         READ A CSV FILE AND STAGE IT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads one CSV input file and writes its records on the staging sheet of its kind, or
'   tells why it did not.
'
' WHY THIS EXISTS
'   The command with dialogs and the silent entry point share one decision: what is
'   rejected, what is refused and what is staged.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
'   path
'     Full path of the file
'
'   replaceEdits
'     True to replace a staging sheet whose rows changed since their last load
'
' RETURNS
'   One line:
'     - RESULT=LOADED; records=N; findings=K when the records are staged; K counts the
'       value findings of the file
'     - RESULT=REJECTED; findings=N; first=CODE|line|record|column when the file has a
'       structural finding: nothing is written
'     - RESULT=REFUSED; reason=<sheet> has changes since its last load when the rows of
'       the staging sheet changed and replaceEdits is False: the rows stay, and the
'       status of the sheet becomes EDITED
'
' BEHAVIOR
'   Finds the staging sheet before it reads, so that an unknown kind and a workbook
'   without the sheet stop first. Reads the file, then decides in the order above. The
'   result of the reader is left in memory: the caller lists the findings from it and
'   empties it (ClearCsvResult).
'
' ERROR POLICY
'   Raises what StagingSheetOf, ReadCsvFile and StageCsvRead raise.
'
' DEPENDENCIES
'   StagingSheetOf, SheetChanged, SetStatus, StageCsvRead; ReadCsvFile, CsvReadable,
'   CsvFindingCount, CsvFindingText (CORE_CsvReader).
'
' NOTES
'   A blank record is a value finding and is not staged, so N can be below the count of
'   the records of the file.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ImportCsvFile"

    Dim TargetSheet             As Object       'Staging sheet of the kind

'------------------------------------------------------------------------------
' READ THE FILE
'------------------------------------------------------------------------------
    'Find the staging sheet, then read the file
        Set TargetSheet = StagingSheetOf(kind)
        ReadCsvFile kind, path

'------------------------------------------------------------------------------
' DECIDE AND STAGE
'------------------------------------------------------------------------------
    'A file that cannot be read as records is rejected; rows that changed are not replaced unasked
        If Not CsvReadable() Then
            ImportCsvFile = "RESULT=REJECTED; findings=" & CStr(CsvFindingCount()) & "; first=" & CsvFindingText(1)
        ElseIf SheetChanged(TargetSheet, kind) And Not replaceEdits Then
            SetStatus TargetSheet, STAGING_EDITED
            ImportCsvFile = "RESULT=REFUSED; reason=" & TargetSheet.Name & " has changes since its last load"
        Else
            ImportCsvFile = StageCsvRead(kind, path)
        End If

End Function

Public Function StageCsvRead(ByVal kind As String, ByVal path As String) As String

'
'------------------------------------------------------------------------------
'                    STAGE THE RECORDS THE READER HOLDS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the records of the file read last on the staging sheet of their kind, as text,
'   in place of the rows the sheet has.
'
' WHY THIS EXISTS
'   The command with dialogs asks before it replaces rows that changed, and then stages
'   the file it has already read.
'
' INPUTS
'   kind
'     Kind of file; it must be the kind of the file read last
'
'   path
'     Path of that file; its name is written above the table
'
' RETURNS
'   RESULT=LOADED; records=N; findings=K, with the rows staged and the value findings of
'   the file.
'
' BEHAVIOR
'   Builds the new rows in memory: the line of each record in the file, then its values
'   in the columns of the input sheet; a blank record is left out. Keeps the rows, the
'   formulas and the block of the sheet as they are. Then, inside a write window, clears
'   the rows, writes the new ones as text, reads them back and compares every cell, and
'   writes the block: file name, time, count, the status LOADED and the fingerprint of
'   what was read back. On any error it puts the rows and the block of before back and
'   raises the error again.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when the reader holds no readable file of the kind and
'   when a value is longer than a cell holds, both before the sheet is touched. An error
'   of the write is raised again after the rollback, with a sentence added when the rows
'   of before could not be put back exactly.
'
' DEPENDENCIES
'   StagingSheetOf, BuildNewRows, ReadStagedRows, LastUsedRow, RowsHaveFormula,
'   LastFormulaRow, ReplaceStagedRows, RestoreStagedRows; BeginWrite, EndWrite
'   (CORE_Sheet); CsvKind, CsvReadable,
'   CsvFindingCount (CORE_CsvReader).
'
' NOTES
'   The write runs with errors captured, not in a handler, so that the rollback can
'   capture its own errors too.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StageCsvRead"

    Dim TargetSheet             As Object       'Staging sheet of the kind
    Dim ColumnCount             As Long         'Columns of the table: the line, then the columns of the file
    Dim NewRows()               As Variant      'New rows: the line of the file, then the values as read
    Dim NewCount                As Long         'Number of new rows
    Dim OldRows                 As Variant      'Rows of the sheet before the write
    Dim OldCount                As Long         'Their number, down to the last row with a value
    Dim UsedRows                As Long         'Rows of the table down to the last used row
    Dim KeptCount               As Long         'Rows to put back: down to the last value or formula
    Dim OldFormulas             As Variant      'Their formulas, when a cell of them is a formula
    Dim OldHasFormula           As Boolean      'True when a cell of them is a formula
    Dim OldBlock(0 To 4)        As Variant      'The five values of the block above the table
    Dim ClearTo                 As Long         'Last row to clear: the last used row of the sheet
    Dim ErrorNumber             As Long         'Number of the error of the write
    Dim ErrorSource             As String       'Its source
    Dim ErrorDescription        As String       'Its description
    Dim RestoreProblem          As String       'What the rollback could not do, or an empty text

'------------------------------------------------------------------------------
' BUILD THE NEW ROWS
'------------------------------------------------------------------------------
    'Find the staging sheet; the reader must hold a readable file of this kind
        Set TargetSheet = StagingSheetOf(kind)
        If StrComp(CsvKind(), kind, BINARY_COMPARE) <> 0 Or Not CsvReadable() Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "No file of the kind " & kind & " is read: nothing can be staged"
        End If
    'Build the new rows in memory before the sheet is touched
        ColumnCount = ColumnsOf(kind)
        NewCount = BuildNewRows(NewRows, ColumnCount)

'------------------------------------------------------------------------------
' KEEP THE SHEET AS IT IS
'------------------------------------------------------------------------------
    'Keep the rows, their formulas down to the last used row, and the block above the table
        OldCount = ReadStagedRows(TargetSheet, ColumnCount, OldRows)
        KeptCount = OldCount
        UsedRows = LastUsedRow(TargetSheet) - STAGING_FIRST_DATA_ROW + 1
        If UsedRows > 0 Then OldHasFormula = RowsHaveFormula(TargetSheet, ColumnCount, UsedRows)
        If OldHasFormula Then
            OldFormulas = RowsRange(TargetSheet, ColumnCount, UsedRows).Formula
            KeptCount = LastFormulaRow(OldFormulas, OldRows, UsedRows, ColumnCount, OldCount)
        End If
        ReadBlock TargetSheet, OldBlock
        ClearTo = LastUsedRow(TargetSheet)

'------------------------------------------------------------------------------
' WRITE, OR PUT BACK
'------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Replace the rows and the block, and keep the error raised, if any
        On Error Resume Next
        ReplaceStagedRows TargetSheet, kind, ColumnCount, NewRows, NewCount, FileNameOf(path), ClearTo
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0
    'On an error, put the rows and the block of before back
        If ErrorNumber <> 0 Then
            If ClearTo < STAGING_FIRST_DATA_ROW + NewCount - 1 Then ClearTo = STAGING_FIRST_DATA_ROW + NewCount - 1
            RestoreProblem = RestoreStagedRows(TargetSheet, ColumnCount, OldRows, OldCount, KeptCount, OldFormulas, _
                OldHasFormula, OldBlock, ClearTo)
        End If
    'Close the write window
        EndWrite

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Raise the error of the write again, or return the outcome
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription & RestoreProblem
        StageCsvRead = "RESULT=LOADED; records=" & CStr(NewCount) & "; findings=" & CStr(CsvFindingCount())

End Function

Public Sub ClearStaging(ByVal kind As String)

'
'------------------------------------------------------------------------------
'                         EMPTY A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Removes the rows of the staging sheet of a kind and what the block above the table
'   says of their load, and writes the status EMPTY.
'
' WHY THIS EXISTS
'   A staging sheet goes back to the state of a new workbook without the workbook being
'   built again; the tests start from it and leave it behind.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Inside a write window, clears the rows down to the last used row of the sheet and
'   empties the file name, the time, the count and the fingerprint. The rows are removed
'   whether or not they changed since their load: the caller decides.
'
' ERROR POLICY
'   Raises what StagingSheetOf raises. An error of the write is captured, the write
'   window is closed, then the same number, source and description are raised again.
'   Nothing is put back.
'
' DEPENDENCIES
'   StagingSheetOf, ColumnsOf, LastUsedRow, EmptyStagedRows; BeginWrite, EndWrite
'   (CORE_Sheet).
'
' NOTES
'   No command with a dialog calls it yet.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ClearStaging"

    Dim TargetSheet             As Object       'Staging sheet of the kind
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'------------------------------------------------------------------------------
' EMPTY THE SHEET
'------------------------------------------------------------------------------
    'Find the staging sheet
        Set TargetSheet = StagingSheetOf(kind)
    'Open the write window
        BeginWrite
    'Empty the rows and the block, and keep the error raised, if any
        On Error Resume Next
        EmptyStagedRows TargetSheet, ColumnsOf(kind), LastUsedRow(TargetSheet)
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0
    'Close the write window
        EndWrite
    'Raise the error of the write again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription

End Sub

Public Function ImportFindingsText(ByVal maxItems As Long) As String

'
'------------------------------------------------------------------------------
'                   LIST THE FINDINGS OF THE FILE READ LAST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the findings of the file read last as the lines of a message.
'
' WHY THIS EXISTS
'   The command with dialogs shows the first findings of a file, whether it was staged or
'   rejected.
'
' INPUTS
'   maxItems
'     Most findings to list
'
' RETURNS
'   One line per finding, "Line L, record R, Column: CODE: message", without the record
'   for a finding of the header or of the file and without the column for a finding of a
'   line; then "... and N more." when the file has more findings. An empty text when it
'   has none.
'
' BEHAVIOR
'   Reads the findings from the reader, in its order.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsvFindingCount, CsvFindingLine, CsvFindingRecord, CsvFindingColumn, CsvFindingCode,
'   CsvFindingMessage (CORE_CsvReader).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ImportFindingsText"

    Dim FindingIndex            As Long         'Finding being listed
    Dim Listed                  As Long         'Findings to list
    Dim Lines                   As String       'Lines built so far

'------------------------------------------------------------------------------
' LIST THE FINDINGS
'------------------------------------------------------------------------------
    'List the first findings, one per line
        Listed = CsvFindingCount()
        If Listed > maxItems Then Listed = maxItems
        For FindingIndex = 1 To Listed
            If FindingIndex > 1 Then Lines = Lines & vbCrLf
            Lines = Lines & "Line " & CStr(CsvFindingLine(FindingIndex))
            If CsvFindingRecord(FindingIndex) > 0 Then Lines = Lines & ", record " & CStr(CsvFindingRecord(FindingIndex))
            If Len(CsvFindingColumn(FindingIndex)) > 0 Then Lines = Lines & ", " & CsvFindingColumn(FindingIndex)
            Lines = Lines & ": " & CsvFindingCode(FindingIndex) & ": " & CsvFindingMessage(FindingIndex)
        Next FindingIndex
    'Count the findings left out
        If CsvFindingCount() > Listed Then
            Lines = Lines & vbCrLf & "... and " & CStr(CsvFindingCount() - Listed) & " more."
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the lines
        ImportFindingsText = Lines

End Function

Public Sub FailNextStagingWrite()

'
'------------------------------------------------------------------------------
'                         MAKE THE NEXT WRITE FAIL
'------------------------------------------------------------------------------
' PURPOSE
'   Makes the next write of a staging sheet raise after its new rows are written.
'
' WHY THIS EXISTS
'   The rollback must be tested, and no file makes a write fail half way.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the flag that ReplaceStagedRows reads and clears.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   For the tests only: no command calls it. The flag holds for one write.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET
'------------------------------------------------------------------------------
    'Ask the next write to fail
        mFailNextWrite = True

End Sub


'
'------------------------------------------------------------------------------
'
'                         THE STATE OF A STAGING SHEET
'
'------------------------------------------------------------------------------
'

Public Function StagingStatus(ByVal kind As String) As String

'
'------------------------------------------------------------------------------
'                    RETURN THE STATUS OF A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the status written on the staging sheet of a kind.
'
' WHY THIS EXISTS
'   The commands and the tests read the status in one place.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   The text of the status cell: EMPTY, LOADED, EDITED, VALID, INVALID, OUT OF DATE or
'   COMMITTED.
'
' BEHAVIOR
'   Reads the cell and changes nothing: an edit made since the last command is not in
'   it yet. RefreshStagingStatus checks the rows first.
'
' ERROR POLICY
'   Raises what StagingSheetOf raises.
'
' DEPENDENCIES
'   StagingSheetOf; TableCell (CORE_Sheet); STAGING_STATUS_ROW (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the text of the status cell
        StagingStatus = CStr(TableCell(StagingSheetOf(kind), STAGING_STATUS_ROW, 2).Value)

End Function

Public Function RefreshStagingStatus(ByVal kind As String, Optional ByVal validationPrint As Variant) As String

'
'------------------------------------------------------------------------------
'               CHECK THE ROWS OF A STAGING SHEET AND ITS STATUS
'------------------------------------------------------------------------------
' PURPOSE
'   Compares the rows of a staging sheet with their last load, writes the status that
'   follows and returns it.
'
' WHY THIS EXISTS
'   The workbook has no event code, and events can be off: an edit is found from the
'   rows themselves, when a command of the import reads the sheet (#526).
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
'   validationPrint
'     Optional. The fingerprint of what a validation judges now (ValidationFingerprint),
'     when the caller has it; it is computed when needed otherwise
'
' RETURNS
'   The status after the check.
'
' BEHAVIOR
'   A VALID or INVALID status becomes OUT OF DATE when anything a validation judges
'   changed since the validation (#527); OUT OF DATE stays until the next validation or
'   load. For any other status, rows that differ from their last load make the status
'   EDITED, and rows that are the same again leave EDITED: the status becomes LOADED
'   when a file is named above the table and EMPTY when none is. Any other status stays
'   as it is. The cell is written only when the status changes.
'
' ERROR POLICY
'   Raises what StagingSheetOf, SheetChanged, ValidationFingerprint and SetStatus raise.
'
' DEPENDENCIES
'   StagingSheetOf, SheetChanged, ValidationFingerprint, SetStatus; TableCell
'   (CORE_Sheet).
'
' NOTES
'   A validation judges the rows as they are, edited or not, so a VALID status does not
'   look at their last load.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.RefreshStagingStatus"

    Dim TargetSheet             As Object       'Staging sheet of the kind
    Dim Status                  As String       'Status after the check
    Dim CurrentPrint            As String       'Fingerprint of what a validation judges now

'------------------------------------------------------------------------------
' CHECK THE ROWS
'------------------------------------------------------------------------------
    'Read the status; a validation is out of date once anything it judged changed
        Set TargetSheet = StagingSheetOf(kind)
        Status = CStr(TableCell(TargetSheet, STAGING_STATUS_ROW, 2).Value)
        If StrComp(Status, STAGING_VALID, BINARY_COMPARE) = 0 Or StrComp(Status, STAGING_INVALID, BINARY_COMPARE) = 0 Then
            If IsMissing(validationPrint) Then
                CurrentPrint = ValidationFingerprint()
            Else
                CurrentPrint = CStr(validationPrint)
            End If
            If StrComp(CStr(TableCell(TargetSheet, STAGING_MARK_ROW, STAGING_CHECK_COLUMN).Value), CurrentPrint, _
                BINARY_COMPARE) <> 0 Then Status = STAGING_OUT_OF_DATE
        ElseIf StrComp(Status, STAGING_OUT_OF_DATE, BINARY_COMPARE) = 0 Then
    'Otherwise follow the rows
        ElseIf SheetChanged(TargetSheet, kind) Then
            Status = STAGING_EDITED
        ElseIf StrComp(Status, STAGING_EDITED, BINARY_COMPARE) = 0 Then
            If Len(CStr(TableCell(TargetSheet, STAGING_FILE_ROW, 2).Value)) > 0 Then
                Status = STAGING_LOADED
            Else
                Status = STAGING_EMPTY
            End If
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Write the status when it changed, and return it
        SetStatus TargetSheet, Status
        RefreshStagingStatus = Status

End Function

Public Function StagingHasEdits(ByVal kind As String) As Boolean

'
'------------------------------------------------------------------------------
'               TELL WHETHER STAGED ROWS CHANGED SINCE THEIR LOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the rows of a staging sheet are not those of their last load.
'
' WHY THIS EXISTS
'   A load must not replace rows a person corrected or typed without asking.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   True when the fingerprint of the rows differs from the one kept at their last load, or
'   when a cell of them is a formula. Rows typed on a sheet that was never loaded count
'   as a change.
'
' BEHAVIOR
'   Reads the rows; writes nothing.
'
' ERROR POLICY
'   Raises what StagingSheetOf raises.
'
' DEPENDENCIES
'   StagingSheetOf, SheetChanged.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Compare the rows with their last load
        StagingHasEdits = SheetChanged(StagingSheetOf(kind), kind)

End Function

Public Function StagingFingerprint(ByVal kind As String) As String

'
'------------------------------------------------------------------------------
'                 RETURN THE FINGERPRINT OF THE STAGED ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the fingerprint of the rows a staging sheet holds now.
'
' WHY THIS EXISTS
'   The later steps of the import and the tests compare the rows of two moments without
'   keeping the rows.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   Sixteen hexadecimal digits, or an empty text for a sheet with no row.
'
' BEHAVIOR
'   Reads the rows down to the last one with a value and returns RowsFingerprint of
'   them.
'
' ERROR POLICY
'   Raises what StagingSheetOf raises.
'
' DEPENDENCIES
'   StagingSheetOf, ColumnsOf, ReadStagedRows, RowsFingerprint.
'
' NOTES
'   The fingerprint kept at the last load is in the block above the table.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagingFingerprint"

    Dim RowValues               As Variant      'Rows of the sheet
    Dim RowCount                As Long         'Their number
    Dim ColumnCount             As Long         'Columns of the table

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the rows and return their fingerprint
        ColumnCount = ColumnsOf(kind)
        RowCount = ReadStagedRows(StagingSheetOf(kind), ColumnCount, RowValues)
        StagingFingerprint = RowsFingerprint(RowValues, RowCount, ColumnCount)

End Function

Public Function StagedRowCount(ByVal kind As String) As Long

'
'------------------------------------------------------------------------------
'                         COUNT THE STAGED ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of rows a staging sheet holds now.
'
' WHY THIS EXISTS
'   The count above the table is the count of the last load; rows can be added and
'   emptied after it.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   The rows from the first staged row to the last row with a value, 0 for none.
'
' BEHAVIOR
'   Reads the rows; writes nothing.
'
' ERROR POLICY
'   Raises what StagingSheetOf raises.
'
' DEPENDENCIES
'   StagingSheetOf, ColumnsOf, ReadStagedRows.
'
' NOTES
'   An empty row between two rows with a value is counted.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagedRowCount"

    Dim RowValues               As Variant      'Rows of the sheet

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the rows down to the last one with a value
        StagedRowCount = ReadStagedRows(StagingSheetOf(kind), ColumnsOf(kind), RowValues)

End Function

Private Sub SetStatus(ByVal ws As Object, ByVal status As String)

'
'------------------------------------------------------------------------------
'                    WRITE THE STATUS OF A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a status on a staging sheet when it is not the one written there.
'
' WHY THIS EXISTS
'   The status cell is locked: the write needs a write window, and a status that did
'   not change needs none.
'
' INPUTS
'   ws
'     Staging sheet
'
'   status
'     Status to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Leaves when the cell holds the status. Otherwise opens a write window, writes the
'   cell, closes the window and raises again the error of the write, if any.
'
' ERROR POLICY
'   The error is captured, the write window is closed, then the same number, source and
'   description are raised again.
'
' DEPENDENCIES
'   BeginWrite, EndWrite, TableCell (CORE_Sheet); STAGING_STATUS_ROW (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.SetStatus"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Leave a status that is already written
        If StrComp(CStr(TableCell(ws, STAGING_STATUS_ROW, 2).Value), status, BINARY_COMPARE) = 0 Then Exit Sub
    'Open the write window
        BeginWrite
    'Write the status and keep the error raised, if any
        On Error Resume Next
        TableCell(ws, STAGING_STATUS_ROW, 2).Value = status
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0
    'Close the write window
        EndWrite
    'Raise the error of the write again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription

End Sub

Private Function SheetChanged(ByVal ws As Object, ByVal kind As String) As Boolean

'
'------------------------------------------------------------------------------
'              COMPARE THE ROWS OF A SHEET WITH THEIR LAST LOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the rows of a staging sheet are not those of their last load.
'
' WHY THIS EXISTS
'   The import, the status and StagingHasEdits share one comparison.
'
' INPUTS
'   ws
'     Staging sheet
'
'   kind
'     Kind of file of the sheet
'
' RETURNS
'   True when the fingerprint of the rows differs from the one in the block above the
'   table, or when a cell of the table down to the last used row is a formula.
'
' BEHAVIOR
'   Reads the rows down to the last one with a value, takes their fingerprint and compares
'   it, with case, with the one kept. Only when they are equal it asks the sheet whether a
'   cell of the table is a formula, down to the last used row: a formula can show the
'   text that was loaded, or show nothing below the last value.
'
' ERROR POLICY
'   None of its own.
'
' DEPENDENCIES
'   ColumnsOf, LastUsedRow, ReadStagedRows, RowsFingerprint, RowsHaveFormula; TableCell
'   (CORE_Sheet); STAGING_FIRST_DATA_ROW (CORE_Config).
'
' NOTES
'   A sheet that was never loaded keeps no fingerprint, which is the fingerprint of no
'   row; a formula on it is still an edit.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.SheetChanged"

    Dim RowValues               As Variant      'Rows of the sheet
    Dim RowCount                As Long         'Their number
    Dim ColumnCount             As Long         'Columns of the table
    Dim Kept                    As String       'Fingerprint kept at the last load
    Dim UsedRows                As Long         'Rows of the table down to the last used row

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Compare the fingerprint of the rows with the one kept
        ColumnCount = ColumnsOf(kind)
        RowCount = ReadStagedRows(ws, ColumnCount, RowValues)
        Kept = CStr(TableCell(ws, STAGING_MARK_ROW, 2).Value)
        SheetChanged = (StrComp(RowsFingerprint(RowValues, RowCount, ColumnCount), Kept, BINARY_COMPARE) <> 0)
    'Rows that read the same can still hold a formula, also below the last value
        If Not SheetChanged Then
            UsedRows = LastUsedRow(ws) - STAGING_FIRST_DATA_ROW + 1
            If UsedRows > 0 Then SheetChanged = RowsHaveFormula(ws, ColumnCount, UsedRows)
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                        THE VALIDATION OF THE STAGED ROWS
'
'------------------------------------------------------------------------------
'

Public Function StagingRefusal() As String

'
'------------------------------------------------------------------------------
'                   TELL WHY THE STAGED ROWS CANNOT BE VALIDATED
'------------------------------------------------------------------------------
' PURPOSE
'   Returns why a validation of the staged rows would check nothing, or an empty text.
'
' WHY THIS EXISTS
'   A validation refuses before it writes anything: when no staging sheet holds a row,
'   and when a staged cell holds a formula, which would be judged by its result and
'   not by what was entered (#527).
'
' INPUTS
'   None
'
' RETURNS
'   "nothing is staged", "<sheet> holds a formula", or an empty text when the rows can
'   be validated.
'
' BEHAVIOR
'   Asks every staging sheet, in the order of CSV_KINDS, whether a cell of its table
'   down to the last used row is a formula, then counts the rows of all of them.
'
' ERROR POLICY
'   Raises what StagingSheetOf raises.
'
' DEPENDENCIES
'   StagingSheetOf, ColumnsOf, LastUsedRow, RowsHaveFormula, ReadStagedRows; CSV_KINDS,
'   CSV_LIST_SEPARATOR (CORE_CsvSchema); STAGING_FIRST_DATA_ROW (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagingRefusal"

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being asked
    Dim TargetSheet             As Object       'Its staging sheet
    Dim UsedRows                As Long         'Rows of its table down to the last used row
    Dim RowValues               As Variant      'Rows of its table
    Dim RowTotal                As Long         'Rows of all the tables

'------------------------------------------------------------------------------
' ASK THE SHEETS
'------------------------------------------------------------------------------
    'A formula refuses the validation; no row anywhere refuses it too
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            Set TargetSheet = StagingSheetOf(CStr(Kinds(KindIndex)))
            UsedRows = LastUsedRow(TargetSheet) - STAGING_FIRST_DATA_ROW + 1
            If UsedRows > 0 Then
                If RowsHaveFormula(TargetSheet, ColumnsOf(CStr(Kinds(KindIndex))), UsedRows) Then
                    StagingRefusal = TargetSheet.Name & " holds a formula"
                    Exit Function
                End If
            End If
            RowTotal = RowTotal + ReadStagedRows(TargetSheet, ColumnsOf(CStr(Kinds(KindIndex))), RowValues)
        Next KindIndex
        If RowTotal = 0 Then StagingRefusal = "nothing is staged"

End Function

Public Function ValidateStagedRows() As String

'
'------------------------------------------------------------------------------
'                         VALIDATE THE STAGED ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the rows of every staging sheet against the format of the file and against
'   the rules of the run, logs the findings, marks their cells and sets the status of
'   each staging sheet that holds rows.
'
' WHY THIS EXISTS
'   The second step of the import (#527): a staged row that a run would skip is found
'   before the commit (#528) puts it on an input sheet.
'
' INPUTS
'   None
'
' RETURNS
'   One line:
'     - RESULT=VALID; errors=0; warnings=W; rows=N when no staged row has an error
'     - RESULT=INVALID; errors=K; warnings=W; rows=N; first=CODE|Sheet!Cell otherwise,
'       with the first error: its staged cell, its staging sheet alone for a finding
'       about several rows, or "-" for a finding of the parameters
'   W and K count the warnings and the errors of the staged rows; N counts the staged
'   rows of all the sheets.
'
' BEHAVIOR
'   In order:
'     - reads the rows of each staging sheet as text, with the line of each row
'     - checks every value with the checks of a field of a file
'       (CORE_CsvReader.CheckStagedFields): each finding is an ERROR line
'     - reads and loads the parameters as a run does; a parameter that stops a run is
'       one ERROR line, IMPORT-PARAMETERS, on every sheet with rows, and no rule of the
'       run is applied
'     - otherwise gives the rows without a finding of their fields to the rules of the
'       run, as Validate inputs does: ValidateSBM, RunDRC and RunDrcSec with
'       validateOnly, RunRRAO; a sheet without rows gives none. Each ERROR and WARN
'       line they log about an input sheet is moved to its staging sheet
'       (RewriteLogLine)
'     - takes the marks of the last validation off every staging sheet and marks the
'       cell of each finding, with the fail fill for an error and the warning fill for
'       a warning
'     - sets VALID or INVALID on each sheet with rows, and keeps on it the fingerprint
'       of the validation; on a sheet without rows that fingerprint is emptied
'   A finding on a staged cell names the staging sheet and its row, has a link to its
'   cell, ends with the line of the row in its file, or says that the row has none,
'   and has the origin IMPORT.
'
' ERROR POLICY
'   Raises what the reads, the rules and the writes raise; the log may then hold part
'   of the findings and no status is changed.
'
' DEPENDENCIES
'   StagingSheetOf, ColumnsOf, ReadStagedText, NoFlags, ParameterProblem, EngineRows,
'   RelocateFinding, CellLink, LineNote, TableColumnOf, AddMark, UnmarkRows, MarkCells,
'   ValidationFingerprint, SetStatus; CheckStagedFields and the accessors of the
'   findings (CORE_CsvReader); CsvSheetName (CORE_CsvSchema); KeepLogLine, LogMessage,
'   LogLineCount, LogLineField (CORE_Util); ValidateSBM (CORE_SBM); RunDRC, RunDrcSec
'   (CORE_DRC); RunRRAO (CORE_RRAO).
'
' NOTES
'   The caller opens the write window and empties the log, and writes the log to the
'   Log sheet afterwards (M_Main.ExecuteStagingValidation).
'
'   A row with a finding of its fields is not given to the rules of the run: one of
'   its values is not what the format allows, and the rule would judge it again.
'
'   The rules of the run read the staged texts as they read an input cell: a number
'   written with a point and the flags TRUE and FALSE are accepted as text. Nothing is
'   converted.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ValidateStagedRows"

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindCount               As Long         'Their number
    Dim KindIndex               As Long         'Kind being validated, from 1
    Dim KindName                As String       'Its name
    Dim StageSheets()           As Object       'Staging sheet of each kind
    Dim RowCounts()             As Long         'Staged rows of each kind
    Dim TextRows()              As Variant      'Staged values of each kind, as text
    Dim LineRows()              As Variant      'Line of each staged row of each kind
    Dim FlawedRows()            As Variant      'True for each staged row with a finding of its fields
    Dim KeptRows()              As Variant      'Staged row of each row given to the rules, by kind
    Dim ErrorCounts()           As Long         'Errors of each kind
    Dim WarningCounts()         As Long         'Warnings of each kind
    Dim RowText                 As Variant      'Staged values of one kind, as text
    Dim RowLines                As Variant      'Their lines
    Dim RowFlawed               As Variant      'Their rows with a finding of their fields
    Dim FindingIndex            As Long         'Finding of the fields being logged
    Dim RecordIndex             As Long         'Its row among the staged rows
    Dim SheetRow                As Long         'Its row on the staging sheet
    Dim TableColumn             As Long         'Its column in the table
    Dim LinkText                As String       'Its cell, as 'Sheet'!A1
    Dim Problem                 As String       'Why the parameters stop a run, or empty
    Dim DeltaRows               As Variant      'Rows given to the rules of In_Delta
    Dim DeltaCount              As Long         'Their number
    Dim VegaRows                As Variant      'Rows given to the rules of In_Vega
    Dim VegaCount               As Long         'Their number
    Dim CurvatureRows           As Variant      'Rows given to the rules of In_Curvature
    Dim CurvatureCount          As Long         'Their number
    Dim InputRows               As Variant      'Rows given to the rules of In_DRC, In_DRC_SEC or In_RRAO
    Dim InputCount              As Long         'Their number
    Dim FirstLine               As Long         'First line the rules logged
    Dim LineIndex               As Long         'Line being moved
    Dim MarkSheets()            As Long         'Kind of each marked cell
    Dim MarkRows()              As Long         'Row of each marked cell
    Dim MarkColumns()           As Long         'Column of each marked cell
    Dim MarkErrors()            As Boolean      'True for an error, False for a warning
    Dim MarkCount               As Long         'Marked cells
    Dim FirstFinding            As String       'First error, as CODE|Sheet!Cell
    Dim Fingerprint             As String       'Fingerprint of the validation
    Dim RowTotal                As Long         'Staged rows of all the kinds
    Dim ErrorTotal              As Long         'Errors of all the kinds
    Dim WarningTotal            As Long         'Warnings of all the kinds

'------------------------------------------------------------------------------
' READ THE STAGED ROWS
'------------------------------------------------------------------------------
    'Read the rows of each staging sheet as text, with their lines
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        KindCount = UBound(Kinds) - LBound(Kinds) + 1
        ReDim StageSheets(1 To KindCount)
        ReDim RowCounts(1 To KindCount)
        ReDim TextRows(1 To KindCount)
        ReDim LineRows(1 To KindCount)
        ReDim FlawedRows(1 To KindCount)
        ReDim KeptRows(1 To KindCount)
        ReDim ErrorCounts(1 To KindCount)
        ReDim WarningCounts(1 To KindCount)
        For KindIndex = 1 To KindCount
            KindName = CStr(Kinds(LBound(Kinds) + KindIndex - 1))
            Set StageSheets(KindIndex) = StagingSheetOf(KindName)
            RowCounts(KindIndex) = ReadStagedText(StageSheets(KindIndex), ColumnsOf(KindName), RowText, RowLines)
            TextRows(KindIndex) = RowText
            LineRows(KindIndex) = RowLines
            RowTotal = RowTotal + RowCounts(KindIndex)
        Next KindIndex

'------------------------------------------------------------------------------
' CHECK THE FIELDS
'------------------------------------------------------------------------------
    'Check every value as a field of a file; each finding is an error on its cell
        For KindIndex = 1 To KindCount
            If RowCounts(KindIndex) > 0 Then
                KindName = CStr(Kinds(LBound(Kinds) + KindIndex - 1))
                RowText = TextRows(KindIndex)
                RowLines = LineRows(KindIndex)
                RowFlawed = NoFlags(RowCounts(KindIndex))
                CheckStagedFields KindName, RowText, RowLines, RowCounts(KindIndex)
                For FindingIndex = 1 To CsvFindingCount()
                    RecordIndex = CsvFindingRecord(FindingIndex)
                    RowFlawed(RecordIndex) = True
                    SheetRow = STAGING_FIRST_DATA_ROW + RecordIndex - 1
                    TableColumn = TableColumnOf(KindName, CsvFindingColumn(FindingIndex))
                    LinkText = CellLink(StageSheets(KindIndex), SheetRow, TableColumn)
                    KeepLogLine "ERROR", StageSheets(KindIndex).Name & " row " & SheetRow, _
                        CsvFindingMessage(FindingIndex) & LineNote(CLng(RowLines(RecordIndex))), SheetRow, CStr(RowText(RecordIndex, 1)), _
                        CsvFindingCode(FindingIndex), CsvFindingColumn(FindingIndex), "IMPORT", LinkText
                    ErrorCounts(KindIndex) = ErrorCounts(KindIndex) + 1
                    AddMark MarkSheets, MarkRows, MarkColumns, MarkErrors, MarkCount, KindIndex, SheetRow, TableColumn, True
                    If Len(FirstFinding) = 0 Then FirstFinding = CsvFindingCode(FindingIndex) & "|" & Replace(LinkText, "'", vbNullString)
                Next FindingIndex
                ClearCsvResult
                FlawedRows(KindIndex) = RowFlawed
            End If
        Next KindIndex

'------------------------------------------------------------------------------
' APPLY THE RULES OF THE RUN
'------------------------------------------------------------------------------
    'A parameter that stops a run stops the rules: one error on every sheet with rows
        Problem = ParameterProblem()
        If Len(Problem) > 0 Then
            LogMessage "ERROR", "Parameters", Problem & "; the staged rows were not checked against the rules of the run", _
                findingCode:="IMPORT-PARAMETERS"
            For KindIndex = 1 To KindCount
                If RowCounts(KindIndex) > 0 Then ErrorCounts(KindIndex) = ErrorCounts(KindIndex) + 1
            Next KindIndex
            If Len(FirstFinding) = 0 Then FirstFinding = "IMPORT-PARAMETERS|-"
        Else
    'Give the rows without a finding of their fields to the rules, as Validate inputs does
            DeltaRows = EngineRows(1, SBM_DELTA_COLUMNS, RowCounts, TextRows, FlawedRows, KeptRows, DeltaCount)
            VegaRows = EngineRows(2, SBM_VEGA_COLUMNS, RowCounts, TextRows, FlawedRows, KeptRows, VegaCount)
            CurvatureRows = EngineRows(3, SBM_CURV_COLUMNS, RowCounts, TextRows, FlawedRows, KeptRows, CurvatureCount)
            FirstLine = LogLineCount() + 1
            ValidateSBM DeltaRows, DeltaCount, VegaRows, VegaCount, CurvatureRows, CurvatureCount
            InputRows = EngineRows(4, DRC_INPUT_COLUMNS, RowCounts, TextRows, FlawedRows, KeptRows, InputCount)
            RunDRC InputRows, InputCount, True
            InputRows = EngineRows(5, DRC_SEC_INPUT_COLUMNS, RowCounts, TextRows, FlawedRows, KeptRows, InputCount)
            RunDrcSec InputRows, InputCount, True
            InputRows = EngineRows(6, RRAO_INPUT_COLUMNS, RowCounts, TextRows, FlawedRows, KeptRows, InputCount)
            RunRRAO InputRows, InputCount
    'Move each line the rules logged about an input sheet to the staged row
            For LineIndex = FirstLine To LogLineCount()
                RelocateFinding LineIndex, Kinds, StageSheets, TextRows, LineRows, KeptRows, ErrorCounts, WarningCounts, _
                    MarkSheets, MarkRows, MarkColumns, MarkErrors, MarkCount, FirstFinding
            Next LineIndex
        End If

'------------------------------------------------------------------------------
' MARK THE CELLS
'------------------------------------------------------------------------------
    'Take the marks of the last validation off every sheet, then mark the cell of each finding
        For KindIndex = 1 To KindCount
            UnmarkRows StageSheets(KindIndex), ColumnsOf(CStr(Kinds(LBound(Kinds) + KindIndex - 1))), RowCounts(KindIndex)
        Next KindIndex
        MarkCells StageSheets, MarkSheets, MarkRows, MarkColumns, MarkErrors, MarkCount

'------------------------------------------------------------------------------
' SET THE STATUS
'------------------------------------------------------------------------------
    'Set VALID or INVALID on each sheet with rows and keep the fingerprint of the validation there
        Fingerprint = ValidationFingerprint()
        For KindIndex = 1 To KindCount
            If RowCounts(KindIndex) > 0 Then
                TableCell(StageSheets(KindIndex), STAGING_MARK_ROW, STAGING_CHECK_COLUMN).Value = Fingerprint
                If ErrorCounts(KindIndex) = 0 Then
                    SetStatus StageSheets(KindIndex), STAGING_VALID
                Else
                    SetStatus StageSheets(KindIndex), STAGING_INVALID
                End If
            Else
                TableCell(StageSheets(KindIndex), STAGING_MARK_ROW, STAGING_CHECK_COLUMN).ClearContents
            End If
            ErrorTotal = ErrorTotal + ErrorCounts(KindIndex)
            WarningTotal = WarningTotal + WarningCounts(KindIndex)
        Next KindIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the outcome, with the first error when there is one
        If ErrorTotal = 0 Then
            ValidateStagedRows = "RESULT=VALID; errors=0; warnings=" & WarningTotal & "; rows=" & RowTotal
        Else
            ValidateStagedRows = "RESULT=INVALID; errors=" & ErrorTotal & "; warnings=" & WarningTotal & _
                "; rows=" & RowTotal & "; first=" & FirstFinding
        End If

End Function

Public Function StagingValidationCurrent() As Boolean

'
'------------------------------------------------------------------------------
'               TELL WHETHER THE LAST VALIDATION STILL HOLDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when some staging sheet holds rows and every staging sheet with rows
'   is VALID, after a check of what changed since the validation.
'
' WHY THIS EXISTS
'   The commit (#528) puts only rows of a current validation without an error on the
'   input sheets.
'
' INPUTS
'   None
'
' RETURNS
'   True or False.
'
' BEHAVIOR
'   Counts the rows of each staging sheet; for a sheet with rows, refreshes its status
'   (RefreshStagingStatus) and requires VALID. The fingerprint of what a validation
'   judges is computed once.
'
' ERROR POLICY
'   Raises what StagedRowCount and RefreshStagingStatus raise.
'
' DEPENDENCIES
'   StagedRowCount, RefreshStagingStatus, ValidationFingerprint; CSV_KINDS, CSV_LIST_SEPARATOR
'   (CORE_CsvSchema); STAGING_VALID (CORE_Config).
'
' NOTES
'   The status is read after the refresh: a change made since the validation reads OUT
'   OF DATE.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagingValidationCurrent"

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being asked
    Dim CurrentPrint            As String       'Fingerprint of what a validation judges now

'------------------------------------------------------------------------------
' ASK THE SHEETS
'------------------------------------------------------------------------------
    'Every sheet with rows must still be VALID, and one at least must hold rows
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            If StagedRowCount(CStr(Kinds(KindIndex))) > 0 Then
                If Len(CurrentPrint) = 0 Then CurrentPrint = ValidationFingerprint()
                If StrComp(RefreshStagingStatus(CStr(Kinds(KindIndex)), CurrentPrint), STAGING_VALID, BINARY_COMPARE) <> 0 Then
                    StagingValidationCurrent = False
                    Exit Function
                End If
                StagingValidationCurrent = True
            End If
        Next KindIndex

End Function

Private Function ReadStagedText( _
    ByVal ws As Object, _
    ByVal columnCount As Long, _
    ByRef rowText As Variant, _
    ByRef rowLines As Variant) As Long

'
'------------------------------------------------------------------------------
'                    READ THE STAGED ROWS AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the rows of a staging sheet as texts, in the column order of the file, with
'   the line of each row.
'
' WHY THIS EXISTS
'   The validation judges what the cells hold as the text of a field of a file
'   (#527).
'
' INPUTS
'   ws
'     Staging sheet
'
'   columnCount
'     Columns of its table, the line included
'
'   rowText
'     Receives an array of the values (1 To rows, 1 To columnCount - 1) as texts
'
'   rowLines
'     Receives an array of the line of each row (1 To rows): a whole number from 1, or
'     0 for any other value, a row added by hand
'
' RETURNS
'   The number of rows down to the last one with a value; 0 for none, and then the two
'   arrays are not set.
'
' BEHAVIOR
'   Reads the rows with ReadStagedRows and turns each value into text with StagedText.
'   A line is a number or a text of digits, without sign or point.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ReadStagedRows, StagedText.
'
' NOTES
'   The line is read on its characters: no conversion that follows the settings of the
'   computer.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ReadStagedText"
    Const MAX_LINE_DIGITS       As Long = 9         'Digits of a line that a Long always holds

    Dim RowValues               As Variant      'Rows as the sheet holds them
    Dim RowCount                As Long         'Their number
    Dim RowIndex                As Long         'Row being read
    Dim ColumnIndex             As Long         'Column being read
    Dim LineText                As String       'The line as text
    Dim Texts                   As Variant      'The values as text
    Dim Lines                   As Variant      'The lines

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read the rows; no row sizes nothing
        RowCount = ReadStagedRows(ws, columnCount, RowValues)
        ReadStagedText = RowCount
        If RowCount = 0 Then Exit Function
    'Take each value as text and each line as a whole number
        ReDim Texts(1 To RowCount, 1 To columnCount - 1)
        ReDim Lines(1 To RowCount)
        For RowIndex = 1 To RowCount
            LineText = StagedText(RowValues(RowIndex, 1))
            Lines(RowIndex) = 0&
            If Len(LineText) > 0 And Len(LineText) <= MAX_LINE_DIGITS And Not (LineText Like "*[!0-9]*") Then
                Lines(RowIndex) = CLng(LineText)
            End If
            For ColumnIndex = 2 To columnCount
                Texts(RowIndex, ColumnIndex - 1) = StagedText(RowValues(RowIndex, ColumnIndex))
            Next ColumnIndex
        Next RowIndex
        rowText = Texts
        rowLines = Lines

End Function

Private Function StagedText(ByVal value As Variant) As String

'
'------------------------------------------------------------------------------
'                         RETURN A STAGED VALUE AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a staged cell as the text the checks of a field read.
'
' WHY THIS EXISTS
'   A load writes texts, but a cell typed as a number or pasted with its format holds
'   another type.
'
' INPUTS
'   value
'     Value of the cell, as Value2 gives it
'
' RETURNS
'   An empty text for an empty cell, the text of a text, TRUE or FALSE for a flag, the
'   text CStr makes of a number, and the error as the sheet shows it, such as #N/A.
'
' BEHAVIOR
'   Picks by the type of the value.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   CStr follows the settings of the computer for a number that is not whole: a comma
'   it writes is not a number of the format, so the value is a finding, never a
'   different number.
'   An error is compared through the text CStr makes of it, such as "Error 2042":
'   Excel stops with a type mismatch when Select Case compares two error values.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagedText"
    Dim ErrorText               As String       'Text CStr makes of an error value

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pick by the type of the value
        If IsEmpty(value) Then
            StagedText = vbNullString
        ElseIf IsError(value) Then
            'Compare the text of the error: Excel refuses to compare two errors
                ErrorText = CStr(value)
            Select Case ErrorText
                Case CStr(CVErr(2042))
                    StagedText = "#N/A"
                Case CStr(CVErr(2007))
                    StagedText = "#DIV/0!"
                Case CStr(CVErr(2029))
                    StagedText = "#NAME?"
                Case CStr(CVErr(2000))
                    StagedText = "#NULL!"
                Case CStr(CVErr(2036))
                    StagedText = "#NUM!"
                Case CStr(CVErr(2023))
                    StagedText = "#REF!"
                Case Else
                    StagedText = "#VALUE!"
            End Select
        ElseIf VarType(value) = vbBoolean Then
            If CBool(value) Then
                StagedText = "TRUE"
            Else
                StagedText = "FALSE"
            End If
        Else
            StagedText = CStr(value)
        End If

End Function

Private Function ParameterProblem() As String

'
'------------------------------------------------------------------------------
'                    LOAD THE PARAMETERS AS A RUN DOES
'------------------------------------------------------------------------------
' PURPOSE
'   Reads and loads the parameters as a run does and returns the error that would stop
'   a run, or an empty text.
'
' WHY THIS EXISTS
'   The rules of the run need the parameters; a parameter that stops a run stops them
'   too, and is a finding of the validation, not an error of it (#527).
'
' INPUTS
'   None
'
' RETURNS
'   "Error N: description", as a run logs it, or an empty text.
'
' BEHAVIOR
'   Calls ReadParameterTables on ParameterTableNames and LoadAllParameters, and keeps
'   their error.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   ReadParameterTables (CORE_Input); ParameterTableNames, LoadAllParameters
'   (CORE_Params).
'
' NOTES
'   A loader may log a warning, such as PARAM-DUPLICATE-KEY, as in a run.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ParameterProblem"

'------------------------------------------------------------------------------
' LOAD
'------------------------------------------------------------------------------
    'Load the parameters and keep the error, as a run logs it
        On Error GoTo Failed
        LoadAllParameters ReadParameterTables(ParameterTableNames())
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return the error
        ParameterProblem = "Error " & Err.Number & ": " & Err.Description

End Function

Private Function NoFlags(ByVal flagCount As Long) As Variant

'
'------------------------------------------------------------------------------
'                        RETURN A NEW ARRAY OF FLAGS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a new array of flags, all False.
'
' WHY THIS EXISTS
'   Each staging sheet needs its own flags of the rows with a finding of their fields
'   (#527). A host of the automated tests shares an array between two variables after
'   an assignment, so a ReDim of the one changes the other: a new array is made here.
'
' INPUTS
'   flagCount
'     Number of flags, from 1
'
' RETURNS
'   An array (1 To flagCount) of False.
'
' BEHAVIOR
'   Sizes a local array and sets every flag.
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
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.NoFlags"

    Dim Flags                   As Variant      'The flags
    Dim FlagIndex               As Long         'Flag being set

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Make the flags
        ReDim Flags(1 To flagCount)
        For FlagIndex = 1 To flagCount
            Flags(FlagIndex) = False
        Next FlagIndex
        NoFlags = Flags

End Function

Private Function EngineRows( _
    ByVal kindIndex As Long, _
    ByVal engineColumns As Long, _
    ByRef rowCounts() As Long, _
    ByRef textRows() As Variant, _
    ByRef flawedRows() As Variant, _
    ByRef keptRows() As Variant, _
    ByRef rowCount As Long) As Variant

'
'------------------------------------------------------------------------------
'                 BUILD THE ROWS THE RULES OF THE RUN READ
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the staged rows of one kind without a finding of their fields, as the rows
'   of an input sheet that a calculation module reads.
'
' WHY THIS EXISTS
'   The rules of the run take the rows of an input sheet as an array (#475); the
'   validation gives them the staged rows the same way (#527).
'
' INPUTS
'   kindIndex
'     Kind, from 1 in the order of CSV_KINDS
'
'   engineColumns
'     Columns the calculation module reads, from the first
'
'   rowCounts, textRows, flawedRows
'     Staged rows of each kind: their number, their texts and the rows with a finding
'     of their fields
'
'   keptRows
'     Receives, for this kind, the staged row of each row returned
'
'   rowCount
'     Receives the number of rows returned
'
' RETURNS
'   An array (1 To rowCount, 1 To engineColumns) of the texts, an empty text as Empty;
'   Empty when no row is returned.
'
' BEHAVIOR
'   Takes the rows in their order and skips each row with a finding of its fields.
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
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.EngineRows"

    Dim RowText                 As Variant      'Staged texts of the kind
    Dim RowFlawed               As Variant      'Rows with a finding of their fields
    Dim Kept                    As Variant      'Staged row of each row returned
    Dim Rows                    As Variant      'Rows returned
    Dim StagedIndex             As Long         'Staged row being taken
    Dim ColumnIndex             As Long         'Column being taken

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'No staged row gives no row
        rowCount = 0
        keptRows(kindIndex) = Empty
        If rowCounts(kindIndex) = 0 Then Exit Function
    'Take each row without a finding of its fields
        RowText = textRows(kindIndex)
        RowFlawed = flawedRows(kindIndex)
        ReDim Kept(1 To rowCounts(kindIndex))
        ReDim Rows(1 To rowCounts(kindIndex), 1 To engineColumns)
        For StagedIndex = 1 To rowCounts(kindIndex)
            If Not RowFlawed(StagedIndex) Then
                rowCount = rowCount + 1
                Kept(rowCount) = StagedIndex
                For ColumnIndex = 1 To engineColumns
                    If Len(RowText(StagedIndex, ColumnIndex)) > 0 Then
                        Rows(rowCount, ColumnIndex) = RowText(StagedIndex, ColumnIndex)
                    End If
                Next ColumnIndex
            End If
        Next StagedIndex
        keptRows(kindIndex) = Kept

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows; the rows past the count stay empty and are not read
        If rowCount > 0 Then EngineRows = Rows

End Function

Private Sub RelocateFinding( _
    ByVal lineIndex As Long, _
    ByRef kinds As Variant, _
    ByRef stageSheets() As Object, _
    ByRef textRows() As Variant, _
    ByRef lineRows() As Variant, _
    ByRef keptRows() As Variant, _
    ByRef errorCounts() As Long, _
    ByRef warningCounts() As Long, _
    ByRef markSheets() As Long, _
    ByRef markRows() As Long, _
    ByRef markColumns() As Long, _
    ByRef markErrors() As Boolean, _
    ByRef markCount As Long, _
    ByRef firstFinding As String)

'
'------------------------------------------------------------------------------
'               MOVE A FINDING OF THE RULES TO ITS STAGED ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Moves a line that a rule of the run logged about an input sheet to the staging
'   sheet of its kind, and counts it.
'
' WHY THIS EXISTS
'   The rules log as if the rows were on the input sheet: row N of In_Delta is the
'   N - LAYOUT_FIRST_DATA_ROW + 1st row given to them, which is a staged row (#527).
'
' INPUTS
'   lineIndex
'     Line of the log
'
'   kinds, stageSheets, textRows, lineRows, keptRows
'     Kinds, their staging sheets, the texts and the lines of their staged rows, and the
'     staged row of each row given to the rules
'
'   errorCounts, warningCounts
'     Counts of each kind, updated
'
'   markSheets, markRows, markColumns, markErrors, markCount
'     Cells to mark, extended
'
'   firstFinding
'     First error as CODE|Sheet!Cell, set when still empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Leaves a line that is not an error or a warning, or whose source is not an input
'   sheet, such as a warning of the parameters. A line about a row goes to the staged
'   row, with the cell of its field (the line of the row when it names none), a link
'   to it, the ID of the staged row when the line has no reference, and the line of the
'   row in its file; its cell is marked. A line about several
'   rows, such as an obligor in several buckets, goes to the staging sheet without a
'   row and keeps its reference. Both get the origin IMPORT.
'
' ERROR POLICY
'   None of its own.
'
' DEPENDENCIES
'   CellLink, LineNote, TableColumnOf, AddMark; LogLineField, RewriteLogLine
'   (CORE_Util); CsvSheetName (CORE_CsvSchema); LAYOUT_FIRST_DATA_ROW,
'   STAGING_FIRST_DATA_ROW (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.RelocateFinding"

    Dim Level                   As String       'Level of the line
    Dim Source                  As String       'Its source
    Dim KindIndex               As Long         'Kind whose input sheet the source names, from 1
    Dim Candidate               As Long         'Kind being compared
    Dim InputSheet              As String       'Input sheet of that kind
    Dim InputRow                As Long         'Row of the input sheet the line names
    Dim Kept                    As Variant      'Staged row of each row given to the rules
    Dim Lines                   As Variant      'Line of each staged row
    Dim RowText                 As Variant      'Staged texts of the kind
    Dim ReferenceText           As String       'Reference of the line, or the ID of the staged row
    Dim StagedIndex             As Long         'Staged row of the line
    Dim SheetRow                As Long         'Its row on the staging sheet
    Dim TableColumn             As Long         'Column of the field of the line
    Dim LinkText                As String       'Its cell, as 'Sheet'!A1
    Dim KindName                As String       'Name of the kind

'------------------------------------------------------------------------------
' FIND THE KIND
'------------------------------------------------------------------------------
    'Keep only errors and warnings about an input sheet
        Level = CStr(LogLineField(lineIndex, 1))
        If Level <> "ERROR" And Level <> "WARN" Then Exit Sub
        Source = CStr(LogLineField(lineIndex, 2))
        For Candidate = 1 To UBound(stageSheets)
            InputSheet = CsvSheetName(CStr(kinds(LBound(kinds) + Candidate - 1)))
            If Source = InputSheet Or Left$(Source, Len(InputSheet) + 5) = InputSheet & " row " Then
                KindIndex = Candidate
                Exit For
            End If
        Next Candidate
        If KindIndex = 0 Then Exit Sub
        KindName = CStr(kinds(LBound(kinds) + KindIndex - 1))

'------------------------------------------------------------------------------
' MOVE THE LINE
'------------------------------------------------------------------------------
    'A line about a row goes to its staged cell; a line about several rows to the sheet
        InputRow = CLng(LogLineField(lineIndex, 4))
        If InputRow > 0 And IsArray(keptRows(KindIndex)) Then
            Kept = keptRows(KindIndex)
            If InputRow - LAYOUT_FIRST_DATA_ROW + 1 >= 1 And InputRow - LAYOUT_FIRST_DATA_ROW + 1 <= UBound(Kept) Then
                StagedIndex = CLng(Kept(InputRow - LAYOUT_FIRST_DATA_ROW + 1))
            End If
        End If
        If StagedIndex > 0 Then
            Lines = lineRows(KindIndex)
            SheetRow = STAGING_FIRST_DATA_ROW + StagedIndex - 1
            TableColumn = TableColumnOf(KindName, CStr(LogLineField(lineIndex, 10)))
            LinkText = CellLink(stageSheets(KindIndex), SheetRow, TableColumn)
            ReferenceText = CStr(LogLineField(lineIndex, 5))
            If Len(ReferenceText) = 0 Then
                RowText = textRows(KindIndex)
                ReferenceText = CStr(RowText(StagedIndex, 1))
            End If
            RewriteLogLine lineIndex, stageSheets(KindIndex).Name & " row " & SheetRow, _
                CStr(LogLineField(lineIndex, 3)) & LineNote(CLng(Lines(StagedIndex))), SheetRow, ReferenceText, _
                "IMPORT", LinkText
            AddMark markSheets, markRows, markColumns, markErrors, markCount, KindIndex, SheetRow, TableColumn, _
                (Level = "ERROR")
            LinkText = Replace(LinkText, "'", vbNullString)
        Else
            RewriteLogLine lineIndex, stageSheets(KindIndex).Name, CStr(LogLineField(lineIndex, 3)), 0, _
                CStr(LogLineField(lineIndex, 5)), "IMPORT", vbNullString
            LinkText = stageSheets(KindIndex).Name
        End If

'------------------------------------------------------------------------------
' COUNT THE LINE
'------------------------------------------------------------------------------
    'Count an error or a warning of the kind, and keep the first error
        If Level = "ERROR" Then
            errorCounts(KindIndex) = errorCounts(KindIndex) + 1
            If Len(firstFinding) = 0 Then firstFinding = CStr(LogLineField(lineIndex, 6)) & "|" & LinkText
        Else
            warningCounts(KindIndex) = warningCounts(KindIndex) + 1
        End If

End Sub

Private Function TableColumnOf(ByVal kind As String, ByVal fieldName As String) As Long

'
'------------------------------------------------------------------------------
'                   FIND THE COLUMN OF A FIELD IN A STAGING TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the column of the table of a staging sheet that holds a field of the file.
'
' WHY THIS EXISTS
'   A finding names its field; the validation marks and links the cell of it (#527).
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
'   fieldName
'     Field of the file, such as Sensitivity; blank for none
'
' RETURNS
'   The column, from 2; 1, the line of the file, for a blank or unknown field.
'
' BEHAVIOR
'   Looks the name up, with case, among CsvColumnNames.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsvColumnNames, CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.TableColumnOf"

    Dim FieldNames              As Variant      'Columns of the file
    Dim FieldIndex              As Long         'Column being compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Find the field; a blank or unknown one is the column of the line
        TableColumnOf = 1
        If Len(fieldName) = 0 Then Exit Function
        FieldNames = Split(CsvColumnNames(kind), CSV_LIST_SEPARATOR)
        For FieldIndex = LBound(FieldNames) To UBound(FieldNames)
            If StrComp(CStr(FieldNames(FieldIndex)), fieldName, BINARY_COMPARE) = 0 Then
                TableColumnOf = FieldIndex - LBound(FieldNames) + 2
                Exit Function
            End If
        Next FieldIndex

End Function

Private Function CellLink(ByVal ws As Object, ByVal sheetRow As Long, ByVal tableColumn As Long) As String

'
'------------------------------------------------------------------------------
'                         NAME A CELL FOR A LINK
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a cell of a staging sheet as a link names it: 'Sheet'!A1.
'
' WHY THIS EXISTS
'   A finding of the validation links to its staged cell (#527).
'
' INPUTS
'   ws
'     Staging sheet
'
'   sheetRow
'     Row of the sheet
'
'   tableColumn
'     Column of the table
'
' RETURNS
'   The name of the sheet in quotes, an exclamation mark and the address of the cell
'   without dollar signs.
'
' BEHAVIOR
'   Asks the cell for its address.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TableCell (CORE_Sheet).
'
' NOTES
'   The name of a staging sheet holds no quote.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.CellLink"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the sheet and the cell
        CellLink = "'" & ws.Name & "'!" & TableCell(ws, sheetRow, tableColumn).Address(False, False)

End Function

Private Function LineNote(ByVal lineNumber As Long) As String

'
'------------------------------------------------------------------------------
'                      SAY WHERE A STAGED ROW CAME FROM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the end of the message of a finding on a staged row: the line of the row
'   in its file, or that it has none.
'
' WHY THIS EXISTS
'   A finding names the line of the file to correct, and a row added by hand has none
'   (#527).
'
' INPUTS
'   lineNumber
'     Line of the row in its file, 0 for none
'
' RETURNS
'   " (CSV line N)" or " (no CSV line)".
'
' BEHAVIOR
'   Picks by the line.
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
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.LineNote"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the line, or say there is none
        If lineNumber > 0 Then
            LineNote = " (CSV line " & lineNumber & ")"
        Else
            LineNote = " (no CSV line)"
        End If

End Function

Private Sub AddMark( _
    ByRef markSheets() As Long, _
    ByRef markRows() As Long, _
    ByRef markColumns() As Long, _
    ByRef markErrors() As Boolean, _
    ByRef markCount As Long, _
    ByVal kindIndex As Long, _
    ByVal sheetRow As Long, _
    ByVal tableColumn As Long, _
    ByVal isError As Boolean)

'
'------------------------------------------------------------------------------
'                          KEEP A CELL TO MARK
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a cell to the cells the validation marks.
'
' WHY THIS EXISTS
'   The cells are marked after the marks of the last validation are taken off (#527).
'
' INPUTS
'   markSheets, markRows, markColumns, markErrors, markCount
'     Cells kept so far, extended
'
'   kindIndex, sheetRow, tableColumn
'     Kind of the staging sheet, row and column of the cell
'
'   isError
'     True for an error, False for a warning
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sizes the arrays for a first block, then doubles them when they are full.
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
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.AddMark"
    Const FIRST_MARKS           As Long = 64        'Cells the first block holds

    Dim Capacity                As Long         'Cells the arrays have room for

'------------------------------------------------------------------------------
' KEEP
'------------------------------------------------------------------------------
    'Make room: the first block, then twice as many
        If markCount = 0 Then
            ReDim markSheets(1 To FIRST_MARKS)
            ReDim markRows(1 To FIRST_MARKS)
            ReDim markColumns(1 To FIRST_MARKS)
            ReDim markErrors(1 To FIRST_MARKS)
        ElseIf markCount = UBound(markSheets) Then
            Capacity = 2 * markCount
            ReDim Preserve markSheets(1 To Capacity)
            ReDim Preserve markRows(1 To Capacity)
            ReDim Preserve markColumns(1 To Capacity)
            ReDim Preserve markErrors(1 To Capacity)
        End If
    'Keep the cell
        markCount = markCount + 1
        markSheets(markCount) = kindIndex
        markRows(markCount) = sheetRow
        markColumns(markCount) = tableColumn
        markErrors(markCount) = isError

End Sub

Private Sub UnmarkRows(ByVal ws As Object, ByVal columnCount As Long, ByVal rowCount As Long)

'
'------------------------------------------------------------------------------
'                TAKE THE MARKS OF THE LAST VALIDATION OFF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Gives the staged rows of a sheet the fill of a staged row again, and the rows below
'   them no fill.
'
' WHY THIS EXISTS
'   A validation marks the cells of its findings; the next one starts from no mark
'   (#527).
'
' INPUTS
'   ws
'     Staging sheet
'
'   columnCount
'     Columns of its table
'
'   rowCount
'     Rows down to the last one with a value
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills the rows down to the last one with a value with COLOR_INPUT_CELL, as a load
'   does, and clears the used rows below them as an empty staging sheet has them
'   (ClearStagedRows): they hold no value.
'
' ERROR POLICY
'   The fill of the staged rows is best effort: a host error is ignored. The clear of
'   the rows below raises what ClearStagedRows raises.
'
' DEPENDENCIES
'   LastUsedRow, ClearStagedRows; TableCell (CORE_Sheet); COLOR_INPUT_CELL,
'   STAGING_FIRST_DATA_ROW (CORE_Config).
'
' NOTES
'   A row added by hand gets the fill of a staged row.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.UnmarkRows"

    Dim LastRow                 As Long         'Last used row of the sheet

'------------------------------------------------------------------------------
' UNMARK
'------------------------------------------------------------------------------
    'Fill the staged rows, then clear the used rows below them
        LastRow = LastUsedRow(ws)
        On Error Resume Next
        If rowCount > 0 Then
            ws.Range(TableCell(ws, STAGING_FIRST_DATA_ROW, 1), _
                TableCell(ws, STAGING_FIRST_DATA_ROW + rowCount - 1, columnCount)).Interior.Color = COLOR_INPUT_CELL
        End If
        On Error GoTo 0
        ClearStagedRows ws, columnCount, LastRow, STAGING_FIRST_DATA_ROW + rowCount

End Sub

Private Sub MarkCells( _
    ByRef stageSheets() As Object, _
    ByRef markSheets() As Long, _
    ByRef markRows() As Long, _
    ByRef markColumns() As Long, _
    ByRef markErrors() As Boolean, _
    ByVal markCount As Long)

'
'------------------------------------------------------------------------------
'                       MARK THE CELLS OF THE FINDINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Gives the cell of each finding the fail fill for an error and the warning fill for
'   a warning.
'
' WHY THIS EXISTS
'   A person finds on the staging sheet the cells to correct (#527).
'
' INPUTS
'   stageSheets
'     Staging sheet of each kind
'
'   markSheets, markRows, markColumns, markErrors, markCount
'     Cells to mark
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Marks the warnings first, then the errors, so that a cell with both shows the
'   error.
'
' ERROR POLICY
'   Formatting is best effort: a host error is ignored.
'
' DEPENDENCIES
'   TableCell (CORE_Sheet); COLOR_FAIL_FILL, COLOR_WARN_FILL (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.MarkCells"

    Dim Pass                    As Long         '1 for the warnings, 2 for the errors
    Dim MarkIndex               As Long         'Cell being marked

'------------------------------------------------------------------------------
' MARK
'------------------------------------------------------------------------------
    'Mark the warnings, then the errors
        On Error Resume Next
        For Pass = 1 To 2
            For MarkIndex = 1 To markCount
                If markErrors(MarkIndex) = (Pass = 2) Then
                    If Pass = 2 Then
                        TableCell(stageSheets(markSheets(MarkIndex)), markRows(MarkIndex), markColumns(MarkIndex)) _
                            .Interior.Color = COLOR_FAIL_FILL
                    Else
                        TableCell(stageSheets(markSheets(MarkIndex)), markRows(MarkIndex), markColumns(MarkIndex)) _
                            .Interior.Color = COLOR_WARN_FILL
                    End If
                End If
            Next MarkIndex
        Next Pass
        On Error GoTo 0

End Sub

Private Function ValidationFingerprint() As String

'
'------------------------------------------------------------------------------
'               RETURN THE FINGERPRINT OF WHAT A VALIDATION JUDGES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a fingerprint of everything a validation of the staged rows judges: the
'   rows of every staging sheet, the rows of every input sheet, and the parameter and
'   setting tables a run reads.
'
' WHY THIS EXISTS
'   Any change after a validation makes it out of date (#527), and the commit (#528)
'   relies only on a validation of what is there now.
'
' INPUTS
'   None
'
' RETURNS
'   Sixteen hexadecimal digits.
'
' BEHAVIOR
'   Joins, in the order of CSV_KINDS, the fingerprint of the staged rows of each kind,
'   whether a staged cell holds a formula, and the fingerprint of the rows of its
'   input sheet as a run reads them; then for each table of ParameterTableNames its
'   sheet, tag, error and the fingerprint of its rows. Returns the fingerprint of that
'   text.
'
' ERROR POLICY
'   Raises what the reads raise.
'
' DEPENDENCIES
'   StagingFingerprint, StagingSheetOf, ColumnsOf, LastUsedRow, RowsHaveFormula,
'   RowsFingerprint; ReadInputRows, ReadParameterTables (CORE_Input);
'   ParameterTableNames (CORE_Params); CsvSheetName (CORE_CsvSchema); the
'   TABLE_FIELD_* fields (CORE_Util).
'
' NOTES
'   The input sheets are all included, also those a staged sheet replaces: an edit
'   there makes a validation out of date rather than risk missing one.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ValidationFingerprint"

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being fed
    Dim KindName                As String       'Its name
    Dim TargetSheet             As Object       'Its staging sheet
    Dim UsedRows                As Long         'Rows of its table down to the last used row
    Dim InputRows               As Variant      'Rows of its input sheet
    Dim InputCount              As Long         'Their number
    Dim Tables                  As Variant      'Parameter and setting tables
    Dim TableIndex              As Long         'Table being fed
    Dim Joined                  As String       'Everything, as one text
    Dim Whole(1 To 1, 1 To 1)   As Variant      'That text as one cell

'------------------------------------------------------------------------------
' JOIN
'------------------------------------------------------------------------------
    'The staged rows, a formula among them, and the rows of the input sheet of each kind
        Joined = "V1"
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            KindName = CStr(Kinds(KindIndex))
            Set TargetSheet = StagingSheetOf(KindName)
            Joined = Joined & "|" & StagingFingerprint(KindName)
            UsedRows = LastUsedRow(TargetSheet) - STAGING_FIRST_DATA_ROW + 1
            If UsedRows > 0 Then
                If RowsHaveFormula(TargetSheet, ColumnsOf(KindName), UsedRows) Then Joined = Joined & "F"
            End If
            InputRows = ReadInputRows(CsvSheetName(KindName), ColumnsOf(KindName) - 1, InputCount)
            Joined = Joined & "|" & RowsFingerprint(InputRows, InputCount, ColumnsOf(KindName) - 1)
        Next KindIndex
    'The parameter and setting tables
        Tables = ReadParameterTables(ParameterTableNames())
        For TableIndex = LBound(Tables, 1) To UBound(Tables, 1)
            Joined = Joined & "|" & CStr(Tables(TableIndex, TABLE_FIELD_SHEET)) & "!" & _
                CStr(Tables(TableIndex, TABLE_FIELD_TAG)) & "!" & CStr(Tables(TableIndex, TABLE_FIELD_ERROR)) & "!" & _
                CStr(Tables(TableIndex, TABLE_FIELD_ERROR_TEXT)) & "!" & _
                RowsFingerprint(Tables(TableIndex, TABLE_FIELD_DATA), CLng(Tables(TableIndex, TABLE_FIELD_ROWS)), _
                    CLng(Tables(TableIndex, TABLE_FIELD_COLUMNS)))
        Next TableIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the fingerprint of the text
        Whole(1, 1) = Joined
        ValidationFingerprint = RowsFingerprint(Whole, 1, 1)

End Function

'
'------------------------------------------------------------------------------
'
'                            READING A STAGING SHEET
'
'------------------------------------------------------------------------------
'

Private Function StagingSheetOf(ByVal kind As String) As Object

'
'------------------------------------------------------------------------------
'                    RETURN THE STAGING SHEET OF A KIND
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the staging sheet of a kind of file.
'
' WHY THIS EXISTS
'   Every public procedure starts from the sheet of its kind, and an unknown kind must
'   stop with the message of the reader.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   The worksheet.
'
' BEHAVIOR
'   Looks the name up and returns the sheet.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP for a kind the format does not have, with the
'   message of the reader. GetSheet raises when the workbook has no such sheet: a
'   workbook built before the staging sheets needs M_Setup.BuildWorkbook.
'
' DEPENDENCIES
'   StagingSheetName; GetSheet (CORE_Sheet); CSV_KINDS, CSV_LIST_SEPARATOR
'   (CORE_CsvSchema).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagingSheetOf"

    Dim SheetName               As String       'Name of the staging sheet

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Reject a kind the format does not have
        SheetName = StagingSheetName(kind)
        If Len(SheetName) = 0 Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Unknown kind of CSV file '" & kind & "': the kinds are " & Replace(CSV_KINDS, CSV_LIST_SEPARATOR, ", ")
        End If
    'Return the sheet
        Set StagingSheetOf = GetSheet(SheetName)

End Function

Private Function ColumnsOf(ByVal kind As String) As Long

'
'------------------------------------------------------------------------------
'                 COUNT THE COLUMNS OF A STAGING TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of columns of the table of a staging sheet: the line of the file,
'   then the columns of the file.
'
' WHY THIS EXISTS
'   The rows are read and written as one block of that width.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   The columns of the file plus one.
'
' BEHAVIOR
'   Counts the names of CsvColumnNames.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsvColumnNames, CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ColumnsOf"

    Dim FieldNames              As Variant      'Columns of the file

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the columns of the file and add the column of the line
        FieldNames = Split(CsvColumnNames(kind), CSV_LIST_SEPARATOR)
        ColumnsOf = UBound(FieldNames) - LBound(FieldNames) + 2

End Function

Private Function StagedColumnName(ByVal kind As String, ByVal tableColumn As Long) As String

'
'------------------------------------------------------------------------------
'                   NAME A COLUMN OF A STAGING TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of a column of the table of a staging sheet.
'
' WHY THIS EXISTS
'   An error about a cell names its column as the file does.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
'   tableColumn
'     Column of the table, from 2: column 1 holds the line of the file
'
' RETURNS
'   The field name of the column.
'
' BEHAVIOR
'   Takes the name from CsvColumnNames.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsvColumnNames, CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.StagedColumnName"

    Dim FieldNames              As Variant      'Columns of the file

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the name of the column of the file
        FieldNames = Split(CsvColumnNames(kind), CSV_LIST_SEPARATOR)
        StagedColumnName = CStr(FieldNames(LBound(FieldNames) + tableColumn - 2))

End Function

Private Function LastUsedRow(ByVal ws As Object) As Long

'
'------------------------------------------------------------------------------
'                    RETURN THE LAST USED ROW OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the last row of the used range of a sheet.
'
' WHY THIS EXISTS
'   The rows are read, and cleared, down to it.
'
' INPUTS
'   ws
'     Sheet to read
'
' RETURNS
'   The last row the host counts as used, which can be a row with a format and no value.
'
' BEHAVIOR
'   Reads the used range.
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
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the last row of the used range
        LastUsedRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1

End Function

Private Function RowsRange(ByVal ws As Object, ByVal columnCount As Long, ByVal rowCount As Long) As Object

'
'------------------------------------------------------------------------------
'                    RETURN THE CELLS OF THE STAGED ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the cells of the first rows of the table of a staging sheet.
'
' WHY THIS EXISTS
'   The rows are read and written as one range.
'
' INPUTS
'   ws
'     Staging sheet
'
'   columnCount
'     Columns of the table
'
'   rowCount
'     Rows wanted, at least 1
'
' RETURNS
'   The range from the first staged row, as an Object.
'
' BEHAVIOR
'   Builds the range from its two corners.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TableCell (CORE_Sheet); STAGING_FIRST_DATA_ROW (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the range of the rows
        Set RowsRange = ws.Range(TableCell(ws, STAGING_FIRST_DATA_ROW, 1), _
            TableCell(ws, STAGING_FIRST_DATA_ROW + rowCount - 1, columnCount))

End Function

Private Function ReadStagedRows(ByVal ws As Object, ByVal columnCount As Long, ByRef rowValues As Variant) As Long

'
'------------------------------------------------------------------------------
'                    READ THE ROWS OF A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the rows of a staging sheet and counts them down to the last one with a value.
'
' WHY THIS EXISTS
'   The fingerprint, the count and the rollback take the rows from one read.
'
' INPUTS
'   ws
'     Staging sheet
'
'   columnCount
'     Columns of the table
'
'   rowValues
'     Receives the values of the cells from the first staged row to the last used row, as
'     the sheet holds them (Value2), or Empty when the sheet has no used row there
'
' RETURNS
'   The number of rows down to the last one with a value; 0 for none.
'
' BEHAVIOR
'   Reads the cells in one call and looks for the last row with a cell that is not empty
'   and not an empty text.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LastUsedRow, RowsRange.
'
' NOTES
'   The array can hold more rows than the count: the rows below the last value are
'   empty.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ReadStagedRows"

    Dim LastRow                 As Long         'Last used row of the sheet
    Dim RowIndex                As Long         'Row being tested
    Dim ColumnIndex             As Long         'Column being tested
    Dim HasValue                As Boolean      'True when the cell holds a value

'------------------------------------------------------------------------------
' READ THE ROWS
'------------------------------------------------------------------------------
    'A sheet with no used row below the header has no row
        rowValues = Empty
        LastRow = LastUsedRow(ws)
        If LastRow < STAGING_FIRST_DATA_ROW Then Exit Function
    'Read the cells in one call
        rowValues = RowsRange(ws, columnCount, LastRow - STAGING_FIRST_DATA_ROW + 1).Value2

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Find the last row with a value
        For RowIndex = LastRow - STAGING_FIRST_DATA_ROW + 1 To 1 Step -1
            For ColumnIndex = 1 To columnCount
                HasValue = False
                If VarType(rowValues(RowIndex, ColumnIndex)) = vbString Then
                    HasValue = (Len(rowValues(RowIndex, ColumnIndex)) > 0)
                ElseIf Not IsEmpty(rowValues(RowIndex, ColumnIndex)) Then
                    HasValue = True
                End If
                If HasValue Then
                    ReadStagedRows = RowIndex
                    Exit Function
                End If
            Next ColumnIndex
        Next RowIndex

End Function

Private Function RowsHaveFormula(ByVal ws As Object, ByVal columnCount As Long, ByVal rowCount As Long) As Boolean

'
'------------------------------------------------------------------------------
'               TELL WHETHER A STAGED CELL IS A FORMULA
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a cell of the staged rows is a formula.
'
' WHY THIS EXISTS
'   A load writes texts only: a formula was put there after it, and it can show the
'   text that was loaded.
'
' INPUTS
'   ws
'     Staging sheet
'
'   columnCount
'     Columns of the table
'
'   rowCount
'     Rows to ask about, at least 1
'
' RETURNS
'   False when the host says no cell of the rows is a formula; True otherwise.
'
' BEHAVIOR
'   Asks HasFormula of the whole range: a host answers False for none, True for all and
'   no Boolean when only some cells are formulas.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   RowsRange.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.RowsHaveFormula"

    Dim Answer                  As Variant      'What the host says: False, True, or no Boolean when mixed

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Only a plain False means that no cell is a formula
        Answer = RowsRange(ws, columnCount, rowCount).HasFormula
        RowsHaveFormula = True
        If VarType(Answer) = vbBoolean Then RowsHaveFormula = CBool(Answer)

End Function

Private Sub ReadBlock(ByVal ws As Object, ByRef block() As Variant)

'
'------------------------------------------------------------------------------
'                     READ THE BLOCK ABOVE THE TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the five values above the table of a staging sheet: file, time, count, status
'   and fingerprint.
'
' WHY THIS EXISTS
'   The rollback writes them back.
'
' INPUTS
'   ws
'     Staging sheet
'
'   block
'     Array of five items, from index 0, that receives the values in the order of their
'     rows
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the five cells.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TableCell (CORE_Sheet); STAGING_FILE_ROW (CORE_Config).
'
' NOTES
'   The five rows follow one another from STAGING_FILE_ROW.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ReadBlock"

    Dim ItemIndex               As Long         'Value being read

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read the five values
        For ItemIndex = 0 To 4
            block(ItemIndex) = TableCell(ws, STAGING_FILE_ROW + ItemIndex, 2).Value
        Next ItemIndex

End Sub

Private Function RowsFingerprint(ByRef rowValues As Variant, ByVal rowCount As Long, ByVal columnCount As Long) As String

'
'------------------------------------------------------------------------------
'                    RETURN THE FINGERPRINT OF SOME ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a fingerprint of the values of some rows: the same rows give the same text, and
'   a change of a value, of its type or of its place gives another one.
'
' WHY THIS EXISTS
'   The rows of a load are compared later without being kept.
'
' INPUTS
'   rowValues
'     Values of the cells, rows from 1 and columns from 1
'
'   rowCount
'     Rows to take
'
'   columnCount
'     Columns to take
'
' RETURNS
'   Sixteen hexadecimal digits, or an empty text for no row.
'
' BEHAVIOR
'   Feeds two sums, row by row and cell by cell, with the type of the value and then the
'   value: nothing more for an empty cell or an empty text, the length and the UTF-16
'   code units of a text, the text of a number, 1 or 0 for TRUE or
'   FALSE, and the text of anything else. Marks the end of each row. Returns the two sums
'   as eight digits each.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   FeedItem, FeedText.
'
' NOTES
'   It is a check against a change made by mistake, not a protection against a person who
'   wants two blocks to match: each sum has 31 bits.
'
'   The text of a number follows the settings of the computer for a number that is not
'   whole. A load writes whole line numbers and texts only, so the fingerprint kept at a
'   load does not depend on them.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.RowsFingerprint"

    Dim SumA                    As Double       'First sum
    Dim SumB                    As Double       'Second sum
    Dim RowIndex                As Long         'Row being fed
    Dim ColumnIndex             As Long         'Column being fed

'------------------------------------------------------------------------------
' FEED THE ROWS
'------------------------------------------------------------------------------
    'No row has no fingerprint
        If rowCount <= 0 Then Exit Function
    'Feed every cell with its type and its value, and mark the end of every row
        For RowIndex = 1 To rowCount
            For ColumnIndex = 1 To columnCount
                If IsEmpty(rowValues(RowIndex, ColumnIndex)) Then
                    FeedItem SumA, SumB, FEED_BLANK
                ElseIf VarType(rowValues(RowIndex, ColumnIndex)) = vbString Then
                    If Len(rowValues(RowIndex, ColumnIndex)) = 0 Then
                        FeedItem SumA, SumB, FEED_BLANK
                    Else
                        FeedItem SumA, SumB, FEED_TEXT
                        FeedText SumA, SumB, CStr(rowValues(RowIndex, ColumnIndex))
                    End If
                ElseIf VarType(rowValues(RowIndex, ColumnIndex)) = vbBoolean Then
                    FeedItem SumA, SumB, FEED_BOOLEAN
                    FeedItem SumA, SumB, IIf(CBool(rowValues(RowIndex, ColumnIndex)), 1, 0)
                ElseIf IsError(rowValues(RowIndex, ColumnIndex)) Then
                    FeedItem SumA, SumB, FEED_OTHER
                    FeedText SumA, SumB, CStr(rowValues(RowIndex, ColumnIndex))
                ElseIf IsNumeric(rowValues(RowIndex, ColumnIndex)) Then
                    FeedItem SumA, SumB, FEED_NUMBER
                    FeedText SumA, SumB, CStr(CDbl(rowValues(RowIndex, ColumnIndex)))
                Else
                    FeedItem SumA, SumB, FEED_OTHER
                    FeedText SumA, SumB, TypeName(rowValues(RowIndex, ColumnIndex))
                End If
            Next ColumnIndex
            FeedItem SumA, SumB, FEED_ROW_END
        Next RowIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the two sums as eight hexadecimal digits each
        RowsFingerprint = Right$("0000000" & Hex$(CLng(SumA)), 8) & Right$("0000000" & Hex$(CLng(SumB)), 8)

End Function

Private Sub FeedItem(ByRef sumA As Double, ByRef sumB As Double, ByVal item As Long)

'
'------------------------------------------------------------------------------
'                       FEED A NUMBER TO THE TWO SUMS
'------------------------------------------------------------------------------
' PURPOSE
'   Adds one number to the two sums of a fingerprint.
'
' WHY THIS EXISTS
'   The type of a value, the length of a text and the end of a row are numbers.
'
' INPUTS
'   sumA, sumB
'     The two sums, updated
'
'   item
'     Number to feed, from 0 to 32767
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Multiplies each sum by its base, adds the number and takes the remainder by its
'   prime.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The sums are Double: a product stays below 2^53 and is exact.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FEED
'------------------------------------------------------------------------------
    'Feed the number to both sums
        sumA = sumA * HASH_BASE_A + item
        sumA = sumA - Int(sumA / HASH_PRIME_A) * HASH_PRIME_A
        sumB = sumB * HASH_BASE_B + item
        sumB = sumB - Int(sumB / HASH_PRIME_B) * HASH_PRIME_B

End Sub

Private Sub FeedText(ByRef sumA As Double, ByRef sumB As Double, ByVal value As String)

'
'------------------------------------------------------------------------------
'                        FEED A TEXT TO THE TWO SUMS
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a text to the two sums of a fingerprint: its length, then the bytes of its
'   UTF-16 code units, low byte first.
'
' WHY THIS EXISTS
'   The length goes first so that two texts in two cells never read as one.
'
' INPUTS
'   sumA, sumB
'     The two sums, updated
'
'   value
'     Text to feed, at most 32767 characters
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Feeds the length, then every byte of the text as VBA holds it.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   FeedItem.
'
' NOTES
'   The bytes are fed in a loop of its own, with the sums in local variables: it runs
'   once per byte of every staged cell.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.FeedText"

    Dim Units()                 As Byte         'Bytes of the text: two per UTF-16 code unit
    Dim ByteIndex               As Long         'Byte being fed
    Dim LocalA                  As Double       'First sum while the bytes are fed
    Dim LocalB                  As Double       'Second sum while the bytes are fed

'------------------------------------------------------------------------------
' FEED
'------------------------------------------------------------------------------
    'Feed the length; an empty text has no byte
        FeedItem sumA, sumB, Len(value)
        If Len(value) = 0 Then Exit Sub
    'Feed the bytes
        Units = value
        LocalA = sumA
        LocalB = sumB
        For ByteIndex = LBound(Units) To UBound(Units)
            LocalA = LocalA * HASH_BASE_A + Units(ByteIndex)
            LocalA = LocalA - Int(LocalA / HASH_PRIME_A) * HASH_PRIME_A
            LocalB = LocalB * HASH_BASE_B + Units(ByteIndex)
            LocalB = LocalB - Int(LocalB / HASH_PRIME_B) * HASH_PRIME_B
        Next ByteIndex
        sumA = LocalA
        sumB = LocalB

End Sub

'
'------------------------------------------------------------------------------
'
'                            WRITING A STAGING SHEET
'
'------------------------------------------------------------------------------
'

Private Function BuildNewRows(ByRef rowValues() As Variant, ByVal columnCount As Long) As Long

'
'------------------------------------------------------------------------------
'                      BUILD THE NEW ROWS IN MEMORY
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the rows to stage from the records the reader holds: the line of each record
'   in the file, then its values as the cells take them.
'
' WHY THIS EXISTS
'   Whatever can stop the load because of a value stops it here, before the sheet is
'   touched.
'
' INPUTS
'   rowValues
'     Receives the rows, from 1, with columnCount columns from 1; left as it is when no
'     record is kept
'
'   columnCount
'     Columns of the table: the line, then the columns of the file
'
' RETURNS
'   The number of rows built: the records with at least one value.
'
' BEHAVIOR
'   Counts the records that are not blank, sizes the array to them and fills it. A value
'   that starts with an apostrophe gets a second one (CellText).
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP for a value longer than a cell holds.
'
' DEPENDENCIES
'   RecordIsBlank, CellText, StagedColumnName; CsvKind, CsvRecordCount, CsvRecordLine, CsvValue
'   (CORE_CsvReader).
'
' NOTES
'   A blank record is a value finding of the file (CSV-BLANK-RECORD): it has nothing to
'   stage.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.BuildNewRows"

    Dim RecordCount             As Long         'Records the reader holds
    Dim RecordIndex             As Long         'Record being taken
    Dim ColumnIndex             As Long         'Column of the file being taken
    Dim Kept                    As Long         'Records with a value
    Dim Written                 As Long         'Rows filled so far
    Dim CellValue               As String       'Value as the cell takes it

'------------------------------------------------------------------------------
' COUNT THE RECORDS TO STAGE
'------------------------------------------------------------------------------
    'Count the records with a value
        RecordCount = CsvRecordCount()
        For RecordIndex = 1 To RecordCount
            If Not RecordIsBlank(RecordIndex, columnCount - 1) Then Kept = Kept + 1
        Next RecordIndex
        If Kept = 0 Then Exit Function

'------------------------------------------------------------------------------
' FILL THE ROWS
'------------------------------------------------------------------------------
    'Fill one row per record: the line of the file, then the values
        ReDim rowValues(1 To Kept, 1 To columnCount)
        For RecordIndex = 1 To RecordCount
            If Not RecordIsBlank(RecordIndex, columnCount - 1) Then
                Written = Written + 1
                rowValues(Written, 1) = CsvRecordLine(RecordIndex)
                For ColumnIndex = 1 To columnCount - 1
                    CellValue = CellText(CsvValue(RecordIndex, ColumnIndex))
                    If Len(CellValue) > CELL_MAX_LENGTH Then
                        Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                            "The value of CSV line " & CStr(CsvRecordLine(RecordIndex)) & ", column " & _
                            StagedColumnName(CsvKind(), ColumnIndex + 1) & ", has " & CStr(Len(CellValue)) & _
                            " characters: a cell holds at most " & CStr(CELL_MAX_LENGTH)
                    End If
                    rowValues(Written, ColumnIndex + 1) = CellValue
                Next ColumnIndex
            End If
        Next RecordIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the number of rows
        BuildNewRows = Kept

End Function

Private Function RecordIsBlank(ByVal recordIndex As Long, ByVal fileColumns As Long) As Boolean

'
'------------------------------------------------------------------------------
'                   TELL WHETHER A RECORD HAS NO VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when every field of a record the reader holds is empty.
'
' WHY THIS EXISTS
'   A blank record is not staged.
'
' INPUTS
'   recordIndex
'     Record of the reader, from 1
'
'   fileColumns
'     Columns of the file
'
' RETURNS
'   True when no field of the record has a character.
'
' BEHAVIOR
'   Stops at the first field with a character.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsvValue (CORE_CsvReader).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.RecordIsBlank"

    Dim ColumnIndex             As Long         'Column of the file being tested

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'A record is blank until a field has a character
        RecordIsBlank = True
        For ColumnIndex = 1 To fileColumns
            If Len(CsvValue(recordIndex, ColumnIndex)) > 0 Then
                RecordIsBlank = False
                Exit Function
            End If
        Next ColumnIndex

End Function

Private Function CellText(ByVal value As String) As String

'
'------------------------------------------------------------------------------
'                 RETURN A TEXT AS A CELL MUST BE GIVEN IT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the text to write to a cell so that the cell holds the given text.
'
' WHY THIS EXISTS
'   A sheet takes an apostrophe at the start of what is written as the mark of a text and
'   drops it: a value that starts with one would lose it.
'
' INPUTS
'   value
'     Text the cell must hold
'
' RETURNS
'   The text, with one more apostrophe in front when it starts with one.
'
' BEHAVIOR
'   Tests the first character.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The cell is in the text format, so nothing else of the value is read by the sheet.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Double an apostrophe at the start
        If Left$(value, 1) = TEXT_MARK Then
            CellText = TEXT_MARK & value
        Else
            CellText = value
        End If

End Function

Private Function FileNameOf(ByVal path As String) As String

'
'------------------------------------------------------------------------------
'                     RETURN THE NAME OF A FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of a file without its folder.
'
' WHY THIS EXISTS
'   The staging sheet shows which file is staged; the folder of a person does not belong
'   in a workbook that is passed on.
'
' INPUTS
'   path
'     Path of the file
'
' RETURNS
'   What follows the last \ or / of the path; the path itself when it has neither.
'
' BEHAVIOR
'   Looks for the last separator of either kind.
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
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.FileNameOf"

    Dim CutAt                   As Long         'Position of the last separator

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Cut at the last separator of either kind
        CutAt = InStrRev(path, "\")
        If InStrRev(path, "/") > CutAt Then CutAt = InStrRev(path, "/")
        FileNameOf = Mid$(path, CutAt + 1)

End Function

Private Sub ReplaceStagedRows( _
    ByVal ws As Object, _
    ByVal kind As String, _
    ByVal columnCount As Long, _
    ByRef rowValues() As Variant, _
    ByVal rowCount As Long, _
    ByVal fileName As String, _
    ByVal clearTo As Long)

'
'------------------------------------------------------------------------------
'               REPLACE THE ROWS AND THE BLOCK OF A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the rows of a staging sheet, writes the new ones as text, checks them and
'   writes the block above the table.
'
' WHY THIS EXISTS
'   It is the part of a load that can fail half way: its caller runs it with errors
'   captured and puts the sheet back.
'
' INPUTS
'   ws
'     Staging sheet, inside a write window
'
'   kind
'     Kind of file of the sheet
'
'   columnCount
'     Columns of the table
'
'   rowValues, rowCount
'     New rows as the cells take them, and their number, which can be 0
'
'   fileName
'     Name of the file, for the block
'
'   clearTo
'     Last row to clear
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the rows a filter hides, clears the rows, writes the new ones, reads them back
'   and compares every cell with what was written (CheckStagedRows). Then writes the file
'   name, the time, the count, the status LOADED and the fingerprint of the rows as read
'   back. A file without a record leaves no row and no fingerprint.
'
' ERROR POLICY
'   Raises what the host raises and what CheckStagedRows raises. Raises
'   vbObjectError + ERR_APP, after the rows are written, when a test asked for it
'   (FailNextStagingWrite).
'
' DEPENDENCIES
'   ClearStagedRows, WriteStagedRows, CheckStagedRows, RowsFingerprint, WriteBlock.
'
' NOTES
'   The time is the time of the computer, as yyyy-mm-dd hh:mm:ss.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ReplaceStagedRows"

    Dim ReadBack                As Variant      'The new rows as the sheet holds them
    Dim Mark                    As String       'Their fingerprint

'------------------------------------------------------------------------------
' REPLACE THE ROWS
'------------------------------------------------------------------------------
    'Show every row: a filter must not hide rows from the write; a host without filters is ignored
        On Error Resume Next
        If ws.FilterMode Then ws.ShowAllData
        On Error GoTo 0
    'Clear the rows the sheet has, then write the new ones
        ClearStagedRows ws, columnCount, clearTo
        If rowCount > 0 Then WriteStagedRows ws, columnCount, rowValues, rowCount
    'Fail here when a test asked for it
        If mFailNextWrite Then
            mFailNextWrite = False
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, "A test asked this write of a staging sheet to fail"
        End If

'------------------------------------------------------------------------------
' CHECK AND WRITE THE BLOCK
'------------------------------------------------------------------------------
    'Read the rows back, compare every cell and take the fingerprint of what the sheet holds
        If rowCount > 0 Then
            CheckStagedRows ws, kind, columnCount, rowValues, rowCount, ReadBack
            Mark = RowsFingerprint(ReadBack, rowCount, columnCount)
        End If
    'Write the block above the table
        WriteBlock ws, fileName, Format$(Now, "yyyy-mm-dd hh:mm:ss"), rowCount, STAGING_LOADED, Mark

End Sub

Private Sub EmptyStagedRows(ByVal ws As Object, ByVal columnCount As Long, ByVal clearTo As Long)

'
'------------------------------------------------------------------------------
'               REMOVE THE ROWS AND THE LOAD OF A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the rows of a staging sheet and writes the block of a sheet that was never
'   loaded.
'
' WHY THIS EXISTS
'   It is the part of ClearStaging that writes: its caller runs it with errors captured
'   and closes the write window.
'
' INPUTS
'   ws
'     Staging sheet, inside a write window
'
'   columnCount
'     Columns of the table
'
'   clearTo
'     Last row to clear
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the rows a filter hides, clears the rows, empties the file name, the time, the
'   count, the fingerprint and the fingerprint of the last validation, and writes the
'   status EMPTY.
'
' ERROR POLICY
'   Raises what the host raises.
'
' DEPENDENCIES
'   ClearStagedRows, WriteBlock; STAGING_EMPTY (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' EMPTY
'------------------------------------------------------------------------------
    'Show every row: a filter must not hide rows from the clear; a host without filters is ignored
        On Error Resume Next
        If ws.FilterMode Then ws.ShowAllData
        On Error GoTo 0
    'Clear the rows and write the block of a sheet that was never loaded
        ClearStagedRows ws, columnCount, clearTo
        WriteBlock ws, Empty, Empty, Empty, STAGING_EMPTY, Empty
    'Forget the last validation of the sheet (#527)
        TableCell(ws, STAGING_MARK_ROW, STAGING_CHECK_COLUMN).ClearContents

End Sub

Private Sub ClearStagedRows(ByVal ws As Object, ByVal columnCount As Long, ByVal clearTo As Long, _
    Optional ByVal fromRow As Variant)

'
'------------------------------------------------------------------------------
'                    CLEAR THE ROWS OF A STAGING SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the values and the formats of the rows of a staging sheet and gives its cells
'   their own format again.
'
' WHY THIS EXISTS
'   A load starts from empty rows, whatever was typed or pasted on them.
'
' INPUTS
'   ws
'     Staging sheet, inside a write window
'
'   columnCount
'     Columns of the table
'
'   clearTo
'     Last row to clear
'
'   fromRow
'     Optional. First row to clear; the first staged row when omitted
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing when the last row is above the first row to clear. Otherwise clears the
'   cells, sets the columns of the values to text and unlocks every column of the table,
'   as the builder of the sheet does, and restores the font and the vertical centering.
'
' ERROR POLICY
'   The clear, the text format and the unlocking raise; the font and the centering are best
'   effort (On Error Resume Next).
'
' DEPENDENCIES
'   TableCell (CORE_Sheet); FONT_NAME, STAGING_FIRST_DATA_ROW (CORE_Config).
'
' NOTES
'   The column of the line numbers stays locked.
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.ClearStagedRows"

    Dim FirstRow                As Long         'First row to clear

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Leave a sheet with no row below the header
        FirstRow = STAGING_FIRST_DATA_ROW
        If Not IsMissing(fromRow) Then FirstRow = CLng(fromRow)
        If clearTo < FirstRow Then Exit Sub
    'Clear the values and the formats
        ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, clearTo, columnCount)).Clear
    'Keep the columns of the values as text, and every column of the table unlocked (#541)
        ws.Range(TableCell(ws, FirstRow, 2), TableCell(ws, clearTo, columnCount)).NumberFormat = TEXT_FORMAT
        ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, clearTo, columnCount)).Locked = False
    'Restore the font and the vertical centering, ignoring host errors
        On Error Resume Next
        With ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, clearTo, columnCount))
            .Font.Name = FONT_NAME
            .Font.Size = 10
            .VerticalAlignment = -4108  'xlCenter
        End With
        On Error GoTo 0

End Sub

Private Sub WriteStagedRows( _
    ByVal ws As Object, _
    ByVal columnCount As Long, _
    ByRef rowValues() As Variant, _
    ByVal rowCount As Long)

'
'------------------------------------------------------------------------------
'                    WRITE ROWS ON A STAGING SHEET AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Writes rows from the first staged row of a staging sheet, the values as text, and
'   formats them.
'
' WHY THIS EXISTS
'   A load and a rollback write their rows the same way.
'
' INPUTS
'   ws
'     Staging sheet, inside a write window, with the rows cleared
'
'   columnCount
'     Columns of the table
'
'   rowValues, rowCount
'     Rows to write, exactly rowCount by columnCount, and their number, at least 1
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the cells of the values to the text format before any value is written, so that
'   the sheet converts nothing: a number stays the text of the file and a text that looks
'   like a formula is not one. Writes the rows in one call. Then draws the borders, gives
'   the cells of the records, line included, the fill of the unlocked cells and aligns the line
'   numbers to the left.
'
' ERROR POLICY
'   The format and the write raise; the look is best effort (On Error Resume Next).
'
' DEPENDENCIES
'   RowsRange; TableCell, FormatDataRows (CORE_Sheet); COLOR_INPUT_CELL (CORE_Config).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.WriteStagedRows"

    Dim LastRow                 As Long         'Last row written

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Text format first, then the values in one write
        LastRow = STAGING_FIRST_DATA_ROW + rowCount - 1
        ws.Range(TableCell(ws, STAGING_FIRST_DATA_ROW, 2), TableCell(ws, LastRow, columnCount)).NumberFormat = TEXT_FORMAT
        RowsRange(ws, columnCount, rowCount).Value = rowValues

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Draw the borders and set the row height
        FormatDataRows ws, STAGING_FIRST_DATA_ROW, LastRow, columnCount, 0, vbNullString, False
    'Fill the cells of the records, line included, as unlocked cells and align the line numbers,
    'ignoring host errors
        On Error Resume Next
        ws.Range(TableCell(ws, STAGING_FIRST_DATA_ROW, 1), TableCell(ws, LastRow, columnCount)).Interior.Color = COLOR_INPUT_CELL
        ws.Range(TableCell(ws, STAGING_FIRST_DATA_ROW, 1), TableCell(ws, LastRow, 1)).HorizontalAlignment = -4131  'xlLeft
        On Error GoTo 0

End Sub

Private Sub CheckStagedRows( _
    ByVal ws As Object, _
    ByVal kind As String, _
    ByVal columnCount As Long, _
    ByRef rowValues() As Variant, _
    ByVal rowCount As Long, _
    ByRef readBack As Variant)

'
'------------------------------------------------------------------------------
'               CHECK THAT THE SHEET HOLDS WHAT WAS WRITTEN
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the rows just written and checks that every cell holds the line number or the
'   text it was given.
'
' WHY THIS EXISTS
'   The promise of the staging step is that a cell reads back exactly as in the file
'   (#526). The check is made in the workbook, on every load, and not only in a test.
'
' INPUTS
'   ws
'     Staging sheet
'
'   kind
'     Kind of file of the sheet
'
'   columnCount
'     Columns of the table
'
'   rowValues, rowCount
'     Rows as they were written, and their number, at least 1
'
'   readBack
'     Receives the rows as the sheet holds them (Value2)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   The first cell of a row must be the line number, as a number. A cell written with an
'   empty text must be empty. Any other cell must be a text equal, character by character,
'   to the text written, without the apostrophe CellText added. A formula fails the
'   check: its value is not the text of the file.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first cell that differs, naming the sheet, the
'   line of the file and the column.
'
' DEPENDENCIES
'   RowsRange, StagedColumnName.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.CheckStagedRows"

    Dim RowIndex                As Long         'Row being compared
    Dim ColumnIndex             As Long         'Column being compared
    Dim Expected                As String       'Text the cell must hold
    Dim Same                    As Boolean      'True when the cell holds it
    Dim FailedColumn            As String       'Name of the column of the cell that differs

'------------------------------------------------------------------------------
' READ AND COMPARE
'------------------------------------------------------------------------------
    'Read the rows in one call
        readBack = RowsRange(ws, columnCount, rowCount).Value2
    'Compare every cell
        For RowIndex = 1 To rowCount
            For ColumnIndex = 1 To columnCount
                Same = False
                If ColumnIndex = 1 Then
                    'The line of the file, as a number
                    If VarType(readBack(RowIndex, 1)) <> vbString And VarType(readBack(RowIndex, 1)) <> vbBoolean Then
                        If IsNumeric(readBack(RowIndex, 1)) Then Same = (readBack(RowIndex, 1) = rowValues(RowIndex, 1))
                    End If
                Else
                    'The text of the file, without the apostrophe added for the sheet
                    Expected = CStr(rowValues(RowIndex, ColumnIndex))
                    If Left$(Expected, 1) = TEXT_MARK Then Expected = Mid$(Expected, 2)
                    If VarType(readBack(RowIndex, ColumnIndex)) = vbString Then
                        Same = (StrComp(readBack(RowIndex, ColumnIndex), Expected, BINARY_COMPARE) = 0)
                    ElseIf IsEmpty(readBack(RowIndex, ColumnIndex)) Then
                        Same = (Len(Expected) = 0)
                    End If
                End If
                If Not Same Then
                    FailedColumn = "CSV line"
                    If ColumnIndex > 1 Then FailedColumn = StagedColumnName(kind, ColumnIndex)
                    Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                        ws.Name & " did not keep the value of CSV line " & CStr(rowValues(RowIndex, 1)) & ", column " & _
                        FailedColumn & ", as the text of the file"
                End If
            Next ColumnIndex
        Next RowIndex

End Sub

Private Sub WriteBlock( _
    ByVal ws As Object, _
    ByVal fileName As Variant, _
    ByVal loadedAt As Variant, _
    ByVal records As Variant, _
    ByVal status As Variant, _
    ByVal mark As Variant)

'
'------------------------------------------------------------------------------
'                     WRITE THE BLOCK ABOVE THE TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the five values above the table of a staging sheet: file, time, count, status
'   and fingerprint.
'
' WHY THIS EXISTS
'   A load writes them and a rollback writes back those of before.
'
' INPUTS
'   ws
'     Staging sheet, inside a write window
'
'   fileName, loadedAt, records, status, mark
'     The five values, each a text, a number or Empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes each value to its cell; a text that starts with an apostrophe keeps it
'   (CellText), and Empty clears the contents of the cell, not its format.
'
' ERROR POLICY
'   Raises what the host raises.
'
' DEPENDENCIES
'   CellText; TableCell (CORE_Sheet); the STAGING_*_ROW constants (CORE_Config).
'
' NOTES
'   The cells are in the text format except the count, so a file name is never read as a
'   formula or a number.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.WriteBlock"

    Dim Items                   As Variant      'The five values in the order of their rows
    Dim ItemIndex               As Long         'Value being written

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write each value to its cell
        Items = Array(fileName, loadedAt, records, status, mark)
        For ItemIndex = 0 To 4
            If IsEmpty(Items(ItemIndex)) Then
                TableCell(ws, STAGING_FILE_ROW + ItemIndex, 2).ClearContents
            ElseIf VarType(Items(ItemIndex)) = vbString Then
                TableCell(ws, STAGING_FILE_ROW + ItemIndex, 2).Value = CellText(CStr(Items(ItemIndex)))
            Else
                TableCell(ws, STAGING_FILE_ROW + ItemIndex, 2).Value = Items(ItemIndex)
            End If
        Next ItemIndex

End Sub

Private Function RestoreStagedRows( _
    ByVal ws As Object, _
    ByVal columnCount As Long, _
    ByRef oldValues As Variant, _
    ByVal oldCount As Long, _
    ByVal keptCount As Long, _
    ByRef oldFormulas As Variant, _
    ByVal oldHasFormula As Boolean, _
    ByRef oldBlock() As Variant, _
    ByVal clearTo As Long) As String

'
'------------------------------------------------------------------------------
'               PUT A STAGING SHEET BACK AS IT WAS BEFORE A WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes back the rows and the block a staging sheet had before a write that failed,
'   and tells whether the rows are those of before.
'
' WHY THIS EXISTS
'   An error during a load must leave the staging sheet as it was (#526).
'
' INPUTS
'   ws
'     Staging sheet, inside a write window
'
'   columnCount
'     Columns of the table
'
'   oldValues, oldCount
'     Rows of before, as read, and their number down to the last row with a value
'
'   keptCount
'     Rows to put back: oldCount, or more when a formula that shows nothing was below
'
'   oldFormulas, oldHasFormula
'     Formulas of those rows, read only when a cell of them was a formula
'
'   oldBlock
'     The five values of the block of before
'
'   clearTo
'     Last row to clear: the rows of before and those the failed write reached
'
' RETURNS
'   An empty text when the rows are those of before. Otherwise a sentence, starting with a
'   space, to add to the error of the write.
'
' BEHAVIOR
'   Takes the fingerprint of the rows of before, puts the rows back (PutBackRows) and
'   writes the block of before, capturing the errors. Then reads the rows and compares
'   their fingerprint, and asks whether a cell is a formula again when one was. When they
'   differ, or a step raised, it writes the status EDITED and returns the sentence.
'
' ERROR POLICY
'   Does not raise: its errors are captured and told in the returned text.
'
' DEPENDENCIES
'   RowsFingerprint, PutBackRows, WriteBlock, ReadStagedRows, RowsHaveFormula; TableCell
'   (CORE_Sheet).
'
' NOTES
'   Rows a load wrote are texts and come back exactly. A cell that was not a text, which a
'   person pasted there, comes back with the general number format.
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.RestoreStagedRows"

    Dim MarkBefore              As String       'Fingerprint of the rows of before
    Dim Problem                 As String       'First error of the steps, or an empty text
    Dim NowValues               As Variant      'Rows of the sheet after the steps
    Dim NowCount                As Long         'Their number
    Dim IsBack                  As Boolean      'True when the rows are those of before

'------------------------------------------------------------------------------
' PUT BACK
'------------------------------------------------------------------------------
    'Take the fingerprint of the rows of before: putting them back changes the array
        MarkBefore = RowsFingerprint(oldValues, oldCount, columnCount)
    'Put the rows and the block back, keeping the first error
        On Error Resume Next
        PutBackRows ws, columnCount, oldValues, keptCount, oldFormulas, oldHasFormula, clearTo
        If Err.Number <> 0 Then Problem = Err.Description
        Err.Clear
        WriteBlock ws, oldBlock(0), oldBlock(1), oldBlock(2), oldBlock(3), oldBlock(4)
        If Err.Number <> 0 And Len(Problem) = 0 Then Problem = Err.Description
        Err.Clear

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Read the rows and compare them with those of before
        NowCount = ReadStagedRows(ws, columnCount, NowValues)
        IsBack = (Err.Number = 0 And NowCount = oldCount)
        If IsBack Then IsBack = (StrComp(RowsFingerprint(NowValues, NowCount, columnCount), MarkBefore, BINARY_COMPARE) = 0)
        If IsBack And oldHasFormula Then IsBack = RowsHaveFormula(ws, columnCount, keptCount)
        Err.Clear
    'Rows that are not those of before are rows that changed
        If Len(Problem) > 0 Or Not IsBack Then
            TableCell(ws, STAGING_STATUS_ROW, 2).Value = STAGING_EDITED
            RestoreStagedRows = " The rows " & ws.Name & " had before could not be put back exactly"
            If Len(Problem) > 0 Then RestoreStagedRows = RestoreStagedRows & ": " & Problem
        End If
        On Error GoTo 0

End Function

Private Sub PutBackRows( _
    ByVal ws As Object, _
    ByVal columnCount As Long, _
    ByRef oldValues As Variant, _
    ByVal oldCount As Long, _
    ByRef oldFormulas As Variant, _
    ByVal oldHasFormula As Boolean, _
    ByVal clearTo As Long)

'
'------------------------------------------------------------------------------
'                   WRITE BACK THE ROWS OF BEFORE A WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the rows of a staging sheet and writes back those it had.
'
' WHY THIS EXISTS
'   The rows of before are mostly texts, written back in one call; a cell that was a
'   number, a logical value, an error value or a formula is written back by itself.
'
' INPUTS
'   ws
'     Staging sheet, inside a write window
'
'   columnCount
'     Columns of the table
'
'   oldValues, oldCount
'     Rows of before, as read, and the number to write back, which can be 0
'
'   oldFormulas, oldHasFormula
'     Formulas of those rows, read only when a cell of them was a formula
'
'   clearTo
'     Last row to clear
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the rows. Builds the rows to write as text: the line numbers and the texts,
'   each text as a cell takes it (CellText). Writes them (WriteStagedRows). Then gives each
'   cell that was not a text the general number format and its formula or its value; in
'   the line column only a formula, since a line number that is a value is written with
'   the texts.
'
' ERROR POLICY
'   Raises what the host raises; the caller captures it.
'
' DEPENDENCIES
'   ClearStagedRows, WriteStagedRows, CellText, WasFormula; TableCell (CORE_Sheet).
'
' NOTES
'   None
'
' UPDATED
'   2026-12-16
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.PutBackRows"

    Dim Texts()                 As Variant      'Rows to write as text
    Dim RowIndex                As Long         'Row being taken
    Dim ColumnIndex             As Long         'Column being taken
    Dim OtherCount              As Long         'Cells that were not a text
    Dim IsOther                 As Boolean      'True for such a cell

'------------------------------------------------------------------------------
' WRITE THE TEXTS
'------------------------------------------------------------------------------
    'Clear the rows; a sheet that had none is done
        ClearStagedRows ws, columnCount, clearTo
        If oldCount = 0 Then Exit Sub
    'Take the line numbers and the texts; count the other cells
        ReDim Texts(1 To oldCount, 1 To columnCount)
        For RowIndex = 1 To oldCount
            For ColumnIndex = 1 To columnCount
                IsOther = False
                If oldHasFormula Then IsOther = WasFormula(oldFormulas(RowIndex, ColumnIndex), oldValues(RowIndex, ColumnIndex))
                If IsOther Then
                    OtherCount = OtherCount + 1
                ElseIf VarType(oldValues(RowIndex, ColumnIndex)) = vbString Then
                    Texts(RowIndex, ColumnIndex) = CellText(CStr(oldValues(RowIndex, ColumnIndex)))
                ElseIf ColumnIndex = 1 Then
                    Texts(RowIndex, ColumnIndex) = oldValues(RowIndex, ColumnIndex)
                ElseIf Not IsEmpty(oldValues(RowIndex, ColumnIndex)) Then
                    OtherCount = OtherCount + 1
                End If
            Next ColumnIndex
        Next RowIndex
        WriteStagedRows ws, columnCount, Texts, oldCount

'------------------------------------------------------------------------------
' WRITE THE OTHER CELLS
'------------------------------------------------------------------------------
    'Give each cell that was not a text its formula or its value, in the general format
        If OtherCount = 0 Then Exit Sub
        For RowIndex = 1 To oldCount
            For ColumnIndex = 1 To columnCount
                IsOther = False
                If oldHasFormula Then IsOther = WasFormula(oldFormulas(RowIndex, ColumnIndex), oldValues(RowIndex, ColumnIndex))
                If IsOther Then
                    With TableCell(ws, STAGING_FIRST_DATA_ROW + RowIndex - 1, ColumnIndex)
                        .NumberFormat = "General"
                        .Formula = oldFormulas(RowIndex, ColumnIndex)
                    End With
                ElseIf ColumnIndex = 1 Then
                    'A line number that is a value was written with the texts
                ElseIf VarType(oldValues(RowIndex, ColumnIndex)) <> vbString And Not IsEmpty(oldValues(RowIndex, ColumnIndex)) Then
                    With TableCell(ws, STAGING_FIRST_DATA_ROW + RowIndex - 1, ColumnIndex)
                        .NumberFormat = "General"
                        .Value = oldValues(RowIndex, ColumnIndex)
                    End With
                End If
            Next ColumnIndex
        Next RowIndex

End Sub

Private Function LastFormulaRow( _
    ByRef formulas As Variant, _
    ByRef cellValues As Variant, _
    ByVal usedRows As Long, _
    ByVal columnCount As Long, _
    ByVal valueCount As Long) As Long

'
'------------------------------------------------------------------------------
'                FIND THE LAST ROW TO PUT BACK BEFORE A WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the last row of the table that holds a value or a formula.
'
' WHY THIS EXISTS
'   A formula that shows nothing (="") below the last value is cleared by a write, and a
'   write that fails must put it back.
'
' INPUTS
'   formulas, cellValues
'     Formulas and values of the rows down to the last used row, as read
'
'   usedRows
'     Their number
'
'   columnCount
'     Columns of the table
'
'   valueCount
'     The last row with a value
'
' RETURNS
'   valueCount, or the last row below it with a formula.
'
' BEHAVIOR
'   Looks from the last used row up to the row after valueCount for a cell that was a
'   formula (WasFormula).
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   WasFormula.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Staging.LastFormulaRow"

    Dim RowIndex                As Long         'Row being tested
    Dim ColumnIndex             As Long         'Column being tested

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Look up from the last used row for a formula below the last value
        LastFormulaRow = valueCount
        For RowIndex = usedRows To valueCount + 1 Step -1
            For ColumnIndex = 1 To columnCount
                If WasFormula(formulas(RowIndex, ColumnIndex), cellValues(RowIndex, ColumnIndex)) Then
                    LastFormulaRow = RowIndex
                    Exit Function
                End If
            Next ColumnIndex
        Next RowIndex

End Function

Private Function WasFormula(ByVal formulaText As Variant, ByVal cellValue As Variant) As Boolean

'
'------------------------------------------------------------------------------
'                  TELL WHETHER A KEPT CELL WAS A FORMULA
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when what was read from a cell is a formula and its result.
'
' WHY THIS EXISTS
'   A text cell that holds "=1+1" answers the same text as its formula and as its value;
'   a formula answers its result as its value.
'
' INPUTS
'   formulaText
'     What the cell answered as its formula
'
'   cellValue
'     What it answered as its value
'
' RETURNS
'   True when the formula starts with = and the value is not that same text.
'
' BEHAVIOR
'   Compares the two, with case.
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
' UPDATED
'   2026-12-14
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'A formula starts with = and its value is something else
        If VarType(formulaText) <> vbString Then Exit Function
        If Left$(formulaText, 1) <> "=" Then Exit Function
        WasFormula = True
        If VarType(cellValue) = vbString Then WasFormula = (StrComp(cellValue, formulaText, BINARY_COMPARE) <> 0)

End Function
