Attribute VB_Name = "TEST_Staging"

Option Explicit

'
'===============================================================================
' MODULE: TEST_Staging
'-------------------------------------------------------------------------------
' PURPOSE
'   Stages small CSV files on the staging sheets and checks the rows, the block above
'   the table, the status and the rollback of a write that fails.
'
' WHY THIS EXISTS
'   A staged cell must read back exactly as in the file, an edit must never be lost
'   without a confirmation, and a failed write must leave the sheet as it was (#526).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Test_Staging_Silent writes each file to the folder of temporary files, stages it
'   through ImportCsv_Silent or ImportCsvFile and compares the sheet with what the file
'   holds. It then validates staged rows (CheckValidation, #527) and checks the outcome,
'   the statuses, the lines of Log and the marks. It returns the number of checks and
'   raises on the first difference.
'   Test_Staging_Report runs it and returns the outcome as one text.
'
' ERROR POLICY
'   A failed check raises vbObjectError + ERR_APP; no dialogs are shown.
'
' DEPENDENCIES
'   CORE_Staging, CORE_CsvReader, M_Main (ImportCsv_Silent), CORE_Sheet (TableCell,
'   GetSheet, BeginWrite, EndWrite), TEST_Csv (TextBytes, TestFilePath, WriteBytes,
'   DeleteFile), CORE_Util (ERR_APP).
'
' NOTES
'   Development build only: tools/Build-Workbook.ps1 -Production leaves this
'   module out.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
'   The test leaves Import_RRAO, Import_Delta and Import_DRC_SEC empty and deletes its
'   file.
'
' PUBLIC SURFACE
'   Test_Staging_Silent, Test_Staging_Report; Test_CommitSample_Report, the example files
'   imported, validated and committed; Test_CsvTemplates_Report, the blank templates.
'
' STATE OWNERSHIP
'   Owns the count of the checks of a run (mChecks).
'
' UPDATED
'   2026-12-16
'===============================================================================

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const BINARY_COMPARE    As Long = 0                                     'vbBinaryCompare
    Private Const TEXT_COMPARE      As Long = 1                                     'vbTextCompare
    Private Const KIND_RRAO         As String = "RRAO"                              'Kind of most files of the test
    Private Const HEADER_RRAO       As String = "ID;Category;GrossNotional;Comment" 'Header of an RRAO file
    Private Const FIRST_ROW         As Long = 12                                    'First staged row, STAGING_FIRST_DATA_ROW
    Private Const TEXT_FORMAT       As String = "@"                                 'Number format of a cell that keeps what is written as text

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mChecks                 As Long         'Checks passed in the current run


'
'-------------------------------------------------------------------------------
'
'                                 PUBLIC MACROS
'
'-------------------------------------------------------------------------------
'

Public Function Test_Staging_Silent() As Long

'
'-------------------------------------------------------------------------------
'                        CHECK THE STAGING OF CSV FILES
'-------------------------------------------------------------------------------
' PURPOSE
'   Stages small CSV files and checks the staging sheets after each step.
'
' WHY THIS EXISTS
'   The staging step is the first write of the import; its promises are checked here.
'
' INPUTS
'   None
'
' RETURNS
'   The number of checks passed.
'
' BEHAVIOR
'   Starts from empty staging sheets, then: stages a file with values a sheet would
'   convert; edits a cell and sees the import refused; undoes the edit; replaces the
'   edit when asked; makes two writes fail over a formula, a number and rows of another
'   length and sees the sheet put back; stages a file with its columns in another
'   order, a file with a header only, a Delta file and a DRC_SEC file; and checks the
'   outcomes of a structural finding, a value too long for a cell, a missing file and an
'   unknown kind. Empties the sheets and deletes the file at the end.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference; the sheets and the file
'   are then left as they are.
'
' DEPENDENCIES
'   The private steps of this module.
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.Test_Staging_Silent"

'-------------------------------------------------------------------------------
' RUN THE STEPS
'-------------------------------------------------------------------------------
    'Start from empty sheets and no result of the reader
        mChecks = 0
        ClearCsvResult
        ClearStaging KIND_RRAO
        ClearStaging "Delta"
        ClearStaging "DRC_SEC"
        CheckEmptySheet "start"
    'Stage, edit, refuse, replace and roll back
        CheckFirstLoad
        CheckEdits
        CheckRollback
        CheckOtherFiles
        CheckFailures
        CheckFindingsText
        CheckValidation
        CheckCommit
    'Leave empty sheets and no file
        ClearStaging KIND_RRAO
        ClearStaging "Delta"
        ClearStaging "DRC_SEC"
        CheckEmptySheet "end"
        DeleteFile TestFilePath()

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of checks
        Test_Staging_Silent = mChecks

End Function

Public Function Test_Staging_Report() As String

'
'-------------------------------------------------------------------------------
'                        REPORT THE CHECK OF THE STAGING
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs Test_Staging_Silent and returns the outcome as one text.
'
' WHY THIS EXISTS
'   The automated tests and a person at the Immediate window read one line.
'
' INPUTS
'   None
'
' RETURNS
'   "PASS: N checks", or "FAIL: " and the first difference.
'
' BEHAVIOR
'   Calls Test_Staging_Silent under an error handler.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   Test_Staging_Silent.
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.Test_Staging_Report"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' RUN THE CHECK
'-------------------------------------------------------------------------------
    'Run the check and report the checks passed
        Test_Staging_Report = "PASS: " & CStr(Test_Staging_Silent()) & " checks"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the first difference
        Test_Staging_Report = "FAIL: " & Err.Description

End Function

Public Function Test_CommitSample_Report() As String

'
'-------------------------------------------------------------------------------
'                    IMPORT, VALIDATE AND COMMIT THE SAMPLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Stages the six example CSV files, validates them and commits them, checks at each
'   step whether the ribbon enables Validate staging and Commit import, and returns
'   the outcome as one text.
'
' WHY THIS EXISTS
'   The sample exported to CSV, imported, validated and committed must give the result
'   of the rows typed by hand (#528); tests/test_staging.py copies the examples of
'   docs/csv/examples, runs this macro and compares the run with the run of the sample.
'   The commands of the ribbon are enabled as the flow can go on (#529).
'
' INPUTS
'   None. The files are K-FRTB-ASA_<kind>_example.csv in the folder of TestFilePath.
'
' RETURNS
'   "PASS: " and the outcome of the commit, or "FAIL: " and the first difference.
'
' BEHAVIOR
'   Stages each kind with ImportCsv_Silent, validates with ValidateStaging_Silent and
'   commits with CommitStaging_Silent. Each step must succeed. Before the import neither
'   command can run; after it only Validate staging; after the validation both, also
'   while an RRAO file with a header only is staged (#579); after the commit only
'   Validate staging again.
'
' ERROR POLICY
'   Returns the error of a step as the outcome; raises nothing.
'
' DEPENDENCIES
'   ImportCsv_Silent, ValidateStaging_Silent, CommitStaging_Silent (M_Main);
'   StagingCanValidate, StagingCanCommit (CORE_Staging); TestFilePath (TEST_Csv);
'   CSV_KINDS, CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   The staging sheets keep the committed rows.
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
    Const PROC_NAME             As String = "TEST_Staging.Test_CommitSample_Report"
    Const FILE_PREFIX           As String = "K-FRTB-ASA_"
    Const FILE_SUFFIX           As String = "_example.csv"

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being staged
    Dim Folder                  As String       'Folder of the files, with its separator
    Dim Outcome                 As String       'Outcome of a step

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' IMPORT, VALIDATE AND COMMIT
'-------------------------------------------------------------------------------
    'The folder of the files
        Folder = TestFilePath()
        Folder = Left$(Folder, InStrRev(Folder, "/"))
        If InStr(1, TestFilePath(), "\", BINARY_COMPARE) > 0 Then Folder = Left$(TestFilePath(), _
            InStrRev(TestFilePath(), "\"))
    'Stage each kind; before, neither command can run
        Outcome = CommandStates("before the import", False, False)
        If Len(Outcome) > 0 Then
            Test_CommitSample_Report = "FAIL: " & Outcome
            Exit Function
        End If
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            Outcome = ImportCsv_Silent(CStr(Kinds(KindIndex)), Folder & FILE_PREFIX & Kinds(KindIndex) & FILE_SUFFIX)
            If Left$(Outcome, Len("RESULT=LOADED;")) <> "RESULT=LOADED;" Then
                Test_CommitSample_Report = "FAIL: import of " & Kinds(KindIndex) & ": " & Outcome
                Exit Function
            End If
        Next KindIndex
    'Validate; before, only the validation can run
        Outcome = CommandStates("after the import", True, False)
        If Len(Outcome) > 0 Then
            Test_CommitSample_Report = "FAIL: " & Outcome
            Exit Function
        End If
        Outcome = ValidateStaging_Silent()
        If Left$(Outcome, Len("RESULT=VALID;")) <> "RESULT=VALID;" Then
            Test_CommitSample_Report = "FAIL: validation: " & Outcome
            Exit Function
        End If
    'A file with a header only leaves its sheet LOADED without rows and does not block the commit of the others (#579)
        WriteFile HEADER_RRAO & vbLf, vbNullString
        Outcome = ImportCsv_Silent(KIND_RRAO, TestFilePath())
        If Outcome <> "RESULT=LOADED; records=0; findings=0" Then
            Test_CommitSample_Report = "FAIL: header-only import: " & Outcome
            Exit Function
        End If
        Outcome = CommandStates("with an RRAO file of a header only", True, True)
        If Len(Outcome) > 0 Then
            Test_CommitSample_Report = "FAIL: " & Outcome
            Exit Function
        End If
    'Stage the RRAO example again and validate
        Outcome = ImportCsv_Silent(KIND_RRAO, Folder & FILE_PREFIX & KIND_RRAO & FILE_SUFFIX)
        If Left$(Outcome, Len("RESULT=LOADED;")) <> "RESULT=LOADED;" Then
            Test_CommitSample_Report = "FAIL: import of " & KIND_RRAO & ": " & Outcome
            Exit Function
        End If
        Outcome = ValidateStaging_Silent()
        If Left$(Outcome, Len("RESULT=VALID;")) <> "RESULT=VALID;" Then
            Test_CommitSample_Report = "FAIL: validation: " & Outcome
            Exit Function
        End If
    'Commit; before, both can run, and after it only the validation
        Outcome = CommandStates("after the validation", True, True)
        If Len(Outcome) > 0 Then
            Test_CommitSample_Report = "FAIL: " & Outcome
            Exit Function
        End If
        Outcome = CommitStaging_Silent()
        If Left$(Outcome, Len("RESULT=COMMITTED;")) <> "RESULT=COMMITTED;" Then
            Test_CommitSample_Report = "FAIL: commit: " & Outcome
            Exit Function
        End If
        If Len(CommandStates("after the commit", True, False)) > 0 Then
            Test_CommitSample_Report = "FAIL: " & CommandStates("after the commit", True, False)
            Exit Function
        End If
        Test_CommitSample_Report = "PASS: " & Outcome

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the error
        Test_CommitSample_Report = "FAIL: " & Err.Description

End Function

Private Function CommandStates( _
    ByVal stage As String, _
    ByVal canValidate As Boolean, _
    ByVal canCommit As Boolean) As String
'
'-------------------------------------------------------------------------------
'                     CHECK WHICH STAGING COMMANDS CAN RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Compares the states of Validate staging and Commit import with the expected ones.
'
' INPUTS
'   stage
'     Step of the flow, for the message
'
'   canValidate, canCommit
'     Whether each command is expected to be enabled
'
' RETURNS
'   Empty when both states are as expected; otherwise what differs.
'
' ERROR POLICY
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CommandStates"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Name each state that differs
        If StagingCanValidate() <> canValidate Then
            CommandStates = "Validate staging is " & IIf(canValidate, "disabled", "enabled") & " " & stage & "; "
        End If
        If StagingCanCommit() <> canCommit Then
            CommandStates = CommandStates & "Commit import is " & IIf(canCommit, "disabled", "enabled") & " " & stage & "; "
        End If

End Function

Public Function Test_CsvTemplates_Report() As String

'
'-------------------------------------------------------------------------------
'                         WRITE THE BLANK CSV TEMPLATES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the blank template of each kind to the folder of TestFilePath and returns
'   the outcome as one text.
'
' WHY THIS EXISTS
'   The CSV templates command of the ribbon writes the header a file of the kind starts
'   with (#529); tests/test_staging.py compares the files with docs/csv/templates.
'
' INPUTS
'   None
'
' RETURNS
'   "PASS: " and the number of columns of each kind, or "FAIL: " and the first
'   difference.
'
' BEHAVIOR
'   Writes K-FRTB-ASA_<kind>_template.csv for each kind with WriteCsvTemplate_Silent, then
'   asks for a kind the format does not have, which must fail with the message of the
'   reader.
'
' ERROR POLICY
'   Returns an error as the outcome; raises nothing.
'
' DEPENDENCIES
'   WriteCsvTemplate_Silent (M_Main); TestFilePath (TEST_Csv); CSV_KINDS,
'   CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.Test_CsvTemplates_Report"
    Const RESULT_WRITTEN        As String = "RESULT=WRITTEN; columns="     'Start of the outcome of a written file
    Const UNKNOWN_OUTCOME       As String = "RESULT=FAILED; error=Unknown kind of CSV file 'Gamma': the kinds are "

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being written
    Dim Folder                  As String       'Folder of the files, with its separator
    Dim Outcome                 As String       'Outcome of a write
    Dim Columns                 As String       'Columns of each kind, separated by commas

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' WRITE THE TEMPLATES
'-------------------------------------------------------------------------------
    'The folder of the files
        Folder = TestFilePath()
        Folder = Left$(Folder, InStrRev(Folder, "/"))
        If InStr(1, TestFilePath(), "\", BINARY_COMPARE) > 0 Then Folder = Left$(TestFilePath(), _
            InStrRev(TestFilePath(), "\"))
    'Write each kind
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            Outcome = WriteCsvTemplate_Silent(CStr(Kinds(KindIndex)), Folder & "K-FRTB-ASA_" & Kinds(KindIndex) & "_template.csv")
            If Left$(Outcome, Len(RESULT_WRITTEN)) <> RESULT_WRITTEN Then
                Test_CsvTemplates_Report = "FAIL: template of " & Kinds(KindIndex) & ": " & Outcome
                Exit Function
            End If
            Columns = Columns & IIf(KindIndex > LBound(Kinds), ",", "") & Mid$(Outcome, Len(RESULT_WRITTEN) + 1)
        Next KindIndex
    'A kind the format does not have
        Outcome = WriteCsvTemplate_Silent("Gamma", Folder & "K-FRTB-ASA_Gamma_template.csv")
        If Left$(Outcome, Len(UNKNOWN_OUTCOME)) <> UNKNOWN_OUTCOME Then
            Test_CsvTemplates_Report = "FAIL: unknown kind: " & Outcome
            Exit Function
        End If
        Test_CsvTemplates_Report = "PASS: columns=" & Columns

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the error
        Test_CsvTemplates_Report = "FAIL: " & Err.Description

End Function

'
'-------------------------------------------------------------------------------
'
'                                   THE STEPS
'
'-------------------------------------------------------------------------------
'

Private Sub CheckFirstLoad()

'
'-------------------------------------------------------------------------------
'                   STAGE A FILE WITH VALUES TO KEEP AS TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Stages a file whose values a sheet would convert and checks every cell and the
'   block above the table.
'
' WHY THIS EXISTS
'   A leading zero, an exponent, a formula, a fraction, a logical value, a leading
'   apostrophe, a quoted delimiter and a character outside ASCII must read back as in
'   the file.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   The file has five records, one of them blank, and three value findings. The blank
'   record is not staged.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   WriteMainFile, CheckMainRows, CheckSame, CheckTrue; ImportCsv_Silent (M_Main).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckFirstLoad"

    Dim StagingSheet            As Object       'Import_RRAO

'-------------------------------------------------------------------------------
' STAGE AND CHECK
'-------------------------------------------------------------------------------
    'Stage the file
        WriteMainFile
        CheckSame "first load", "RESULT=LOADED; records=4; findings=3", ImportCsv_Silent(KIND_RRAO, TestFilePath())
        Set StagingSheet = GetSheet(SH_IMP_RRAO)
    'The rows, the block and the status
        CheckMainRows StagingSheet, "first load"
        CheckSame "first load: file name", "frtb-asa-csv-test.csv", CStr(TableCell(StagingSheet, STAGING_FILE_ROW, 2).Value)
        CheckSame "first load: records", "4", CStr(TableCell(StagingSheet, STAGING_RECORDS_ROW, 2).Value)
        CheckTrue "first load: loaded at", Len(CStr(TableCell(StagingSheet, STAGING_LOADED_ROW, 2).Value)) = 19
        CheckSame "first load: status", STAGING_LOADED, StagingStatus(KIND_RRAO)
        CheckSame "first load: fingerprint", StagingFingerprint(KIND_RRAO), CStr(TableCell(StagingSheet, STAGING_MARK_ROW, 2).Value)
        CheckTrue "first load: fingerprint length", Len(StagingFingerprint(KIND_RRAO)) = 16
        CheckSame "first load: row count", "4", CStr(StagedRowCount(KIND_RRAO))
        CheckTrue "first load: no edit", Not StagingHasEdits(KIND_RRAO)
        CheckSame "first load: refreshed status", STAGING_LOADED, RefreshStagingStatus(KIND_RRAO)
        CheckSame "first load: text format", "@", CStr(TableCell(StagingSheet, FIRST_ROW, 2).NumberFormat)
        CheckTrue "first load: below the rows", IsEmpty(TableCell(StagingSheet, FIRST_ROW + 4, 2).Value)
    'Release the object reference
        Set StagingSheet = Nothing

End Sub

Private Sub CheckEdits()

'
'-------------------------------------------------------------------------------
'                     EDIT STAGED ROWS, REFUSE AND REPLACE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that an edit is found without events, that the silent import refuses to
'   replace it, that undoing it clears the status and that a load asked to replace
'   it does.
'
' WHY THIS EXISTS
'   Rows a person corrected are never lost without a confirmation.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes a cell meant to be edited, imports again, writes the value back, puts a
'   formula that shows nothing below the rows and on a sheet never loaded, checks that
'   every cell of a record is unlocked and that a changed line number or two records in
'   another order are edits, edits again and stages with replaceEdits.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckMainRows, CheckSame, CheckTrue; ImportCsv_Silent (M_Main); ImportCsvFile
'   (CORE_Staging).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckEdits"
    Const RECORD_COLUMNS        As Long = 5             'The line, then the four columns of In_RRAO

    Dim StagingSheet            As Object       'Import_RRAO
    Dim KeptLine                As Variant      'Line number of the first record
    Dim FirstRecord             As Variant      'Cells of the first record
    Dim LastRecord              As Variant      'Cells of the fourth record

'-------------------------------------------------------------------------------
' EDIT AND REFUSE
'-------------------------------------------------------------------------------
    'Edit a cell meant to be edited: no event runs, the rows tell
        Set StagingSheet = GetSheet(SH_IMP_RRAO)
        TableCell(StagingSheet, FIRST_ROW + 1, 2).Value = "changed"
        CheckTrue "edit: found", StagingHasEdits(KIND_RRAO)
        CheckSame "edit: status not yet refreshed", STAGING_LOADED, StagingStatus(KIND_RRAO)
    'The silent import refuses and marks the sheet
        CheckSame "edit: refused", "RESULT=REFUSED; reason=" & SH_IMP_RRAO & " has changes since its last load", _
            ImportCsv_Silent(KIND_RRAO, TestFilePath())
        CheckSame "edit: status", STAGING_EDITED, StagingStatus(KIND_RRAO)
        CheckSame "edit: kept", "changed", CStr(TableCell(StagingSheet, FIRST_ROW + 1, 2).Value)

'-------------------------------------------------------------------------------
' UNDO
'-------------------------------------------------------------------------------
    'The value of the file again: the rows are those of the load
        TableCell(StagingSheet, FIRST_ROW + 1, 2).Value = "R2"
        CheckTrue "undo: no edit", Not StagingHasEdits(KIND_RRAO)
        CheckSame "undo: status", STAGING_LOADED, RefreshStagingStatus(KIND_RRAO)

'-------------------------------------------------------------------------------
' FORMULA THAT SHOWS NOTHING
'-------------------------------------------------------------------------------
    'A formula below the last row shows no value and is still an edit
        TableCell(StagingSheet, FIRST_ROW + 4, 3).Formula = "="""""
        CheckTrue "empty formula below: found", StagingHasEdits(KIND_RRAO)
        TableCell(StagingSheet, FIRST_ROW + 4, 3).ClearContents
        CheckTrue "empty formula below: cleared", Not StagingHasEdits(KIND_RRAO)
    'So is one on a sheet never loaded
        TableCell(GetSheet(SH_IMP_CURV), FIRST_ROW, 2).Formula = "="""""
        CheckTrue "empty formula, sheet never loaded: found", StagingHasEdits("Curvature")
        TableCell(GetSheet(SH_IMP_CURV), FIRST_ROW, 2).ClearContents
        CheckTrue "empty formula, sheet never loaded: cleared", Not StagingHasEdits("Curvature")

'-------------------------------------------------------------------------------
' WHOLE RECORDS
'-------------------------------------------------------------------------------
    'Every cell of a record is unlocked, the line too, so that a sort moves whole records (#541)
        CheckTrue "record: line unlocked", Not TableCell(StagingSheet, FIRST_ROW, 1).Locked
        CheckTrue "record: value unlocked", Not TableCell(StagingSheet, FIRST_ROW, 2).Locked
        CheckTrue "record: header locked", TableCell(StagingSheet, FIRST_ROW - 1, 1).Locked
    'A changed line number is an edit
        KeptLine = TableCell(StagingSheet, FIRST_ROW, 1).Value
        TableCell(StagingSheet, FIRST_ROW, 1).Value = 99
        CheckTrue "record: changed line found", StagingHasEdits(KIND_RRAO)
        TableCell(StagingSheet, FIRST_ROW, 1).Value = KeptLine
        CheckTrue "record: line back", Not StagingHasEdits(KIND_RRAO)
    'Two records in another order, as a sort leaves them, are an edit
        FirstRecord = StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW, 1), _
            TableCell(StagingSheet, FIRST_ROW, RECORD_COLUMNS)).Value2
        LastRecord = StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW + 3, 1), _
            TableCell(StagingSheet, FIRST_ROW + 3, RECORD_COLUMNS)).Value2
        StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW, 1), _
            TableCell(StagingSheet, FIRST_ROW, RECORD_COLUMNS)).Value = LastRecord
        StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW + 3, 1), _
            TableCell(StagingSheet, FIRST_ROW + 3, RECORD_COLUMNS)).Value = FirstRecord
        CheckSame "record: moved with its line", "6", CStr(TableCell(StagingSheet, FIRST_ROW, 1).Value)
        CheckTrue "record: other order found", StagingHasEdits(KIND_RRAO)
        StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW, 1), _
            TableCell(StagingSheet, FIRST_ROW, RECORD_COLUMNS)).Value = FirstRecord
        StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW + 3, 1), _
            TableCell(StagingSheet, FIRST_ROW + 3, RECORD_COLUMNS)).Value = LastRecord
        CheckTrue "record: order back", Not StagingHasEdits(KIND_RRAO)

'-------------------------------------------------------------------------------
' REPLACE
'-------------------------------------------------------------------------------
    'Edit again and replace when asked
        TableCell(StagingSheet, FIRST_ROW + 3, 5).Value = "typed"
        CheckSame "replace: refreshed status", STAGING_EDITED, RefreshStagingStatus(KIND_RRAO)
        CheckSame "replace: loaded", "RESULT=LOADED; records=4; findings=3", ImportCsvFile(KIND_RRAO, TestFilePath(), True)
        ClearCsvResult
        CheckMainRows StagingSheet, "replace"
        CheckSame "replace: status", STAGING_LOADED, StagingStatus(KIND_RRAO)
        CheckTrue "replace: no edit", Not StagingHasEdits(KIND_RRAO)
    'Release the object reference
        Set StagingSheet = Nothing

End Sub

Private Sub CheckRollback()

'
'-------------------------------------------------------------------------------
'                   PUT A STAGING SHEET BACK AFTER A FAILURE
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes two writes fail and checks that the rows, their formulas and numbers, the
'   block and the fingerprint are those of before.
'
' WHY THIS EXISTS
'   An error during a load must leave the staging sheet as it was (#526).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Puts a formula that shows the loaded text, a formula in the line column and a number
'   on the staged rows, which is an edit, and a formula that shows nothing below them,
'   then makes a load of one
'   record fail. Then stages that file, with its
'   columns in another order, and makes a load of four records fail over it.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   FailedLoad, WriteFile, WriteMainFile, CheckSame, CheckTrue; FailNextStagingWrite,
'   ImportCsvFile (CORE_Staging); BeginWrite, EndWrite (CORE_Sheet).
'
' NOTES
'   A formula and a number need the general format, which only a write window can
'   set on the protected sheet.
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
    Const PROC_NAME             As String = "TEST_Staging.CheckRollback"
    Const SHOWN_FORMULA         As String = "=""R""&""2"""                  'A formula that shows the loaded text R2
    Const LINE_FORMULA          As String = "=4+1"                          'A formula in the line column

    Dim StagingSheet            As Object       'Import_RRAO
    Dim MarkBefore              As String       'Fingerprint of the rows before the failed write
    Dim KeptBefore              As String       'Fingerprint kept in the block before it

'-------------------------------------------------------------------------------
' FAIL OVER A FORMULA AND A NUMBER
'-------------------------------------------------------------------------------
    'A formula that shows the loaded text, and a number in place of a text
        Set StagingSheet = GetSheet(SH_IMP_RRAO)
        BeginWrite
        With TableCell(StagingSheet, FIRST_ROW + 1, 2)
            .NumberFormat = "General"
            .Formula = SHOWN_FORMULA
        End With
        With TableCell(StagingSheet, FIRST_ROW + 2, 4)
            .NumberFormat = "General"
            .Value = 42
        End With
        With TableCell(StagingSheet, FIRST_ROW + 5, 3)
            .NumberFormat = "General"
            .Formula = "="""""
        End With
        With TableCell(StagingSheet, FIRST_ROW + 3, 1)
            .NumberFormat = "General"
            .Formula = LINE_FORMULA
        End With
        EndWrite
        CheckSame "formula: shows the text", "R2", CStr(TableCell(StagingSheet, FIRST_ROW + 1, 2).Value)
        CheckTrue "formula: an edit", StagingHasEdits(KIND_RRAO)
        CheckSame "formula: status", STAGING_EDITED, RefreshStagingStatus(KIND_RRAO)
    'Make a load of one record fail
        MarkBefore = StagingFingerprint(KIND_RRAO)
        KeptBefore = CStr(TableCell(StagingSheet, STAGING_MARK_ROW, 2).Value)
        WriteFile "Comment;GrossNotional;Category;ID" & vbLf & "note;250;EXOTIC;R9" & vbLf, vbNullString
        FailedLoad "rollback 1"
    'The rows, the formula, the number and the block are back
        CheckSame "rollback 1: fingerprint", MarkBefore, StagingFingerprint(KIND_RRAO)
        CheckTrue "rollback 1: formula", TableCell(StagingSheet, FIRST_ROW + 1, 2).HasFormula
        CheckSame "rollback 1: formula text", SHOWN_FORMULA, CStr(TableCell(StagingSheet, FIRST_ROW + 1, 2).Formula)
        CheckTrue "rollback 1: number", VarType(TableCell(StagingSheet, FIRST_ROW + 2, 4).Value) <> vbString
        CheckSame "rollback 1: number value", "42", CStr(TableCell(StagingSheet, FIRST_ROW + 2, 4).Value)
        CheckSame "rollback 1: formula below the rows", "=""""", CStr(TableCell(StagingSheet, FIRST_ROW + 5, 3).Formula)
        CheckSame "rollback 1: line formula", LINE_FORMULA, CStr(TableCell(StagingSheet, FIRST_ROW + 3, 1).Formula)
        CheckSame "rollback 1: text", "1E5", CStr(TableCell(StagingSheet, FIRST_ROW, 4).Value)
        CheckSame "rollback 1: apostrophe", "'quoted", CStr(TableCell(StagingSheet, FIRST_ROW + 1, 5).Value)
        CheckSame "rollback 1: kept fingerprint", KeptBefore, CStr(TableCell(StagingSheet, STAGING_MARK_ROW, 2).Value)
        CheckSame "rollback 1: records", "4", CStr(TableCell(StagingSheet, STAGING_RECORDS_ROW, 2).Value)
        CheckSame "rollback 1: status", STAGING_EDITED, StagingStatus(KIND_RRAO)
        CheckSame "rollback 1: row count", "4", CStr(StagedRowCount(KIND_RRAO))

'-------------------------------------------------------------------------------
' FAIL OVER FEWER ROWS
'-------------------------------------------------------------------------------
    'Stage the file of one record, whose columns are in another order
        CheckSame "one record: loaded", "RESULT=LOADED; records=1; findings=0", ImportCsvFile(KIND_RRAO, TestFilePath(), True)
        ClearCsvResult
        CheckSame "one record: line", "2", CStr(TableCell(StagingSheet, FIRST_ROW, 1).Value)
        CheckSame "one record: ID", "R9", CStr(TableCell(StagingSheet, FIRST_ROW, 2).Value)
        CheckSame "one record: Category", "EXOTIC", CStr(TableCell(StagingSheet, FIRST_ROW, 3).Value)
        CheckSame "one record: GrossNotional", "250", CStr(TableCell(StagingSheet, FIRST_ROW, 4).Value)
        CheckSame "one record: Comment", "note", CStr(TableCell(StagingSheet, FIRST_ROW, 5).Value)
        CheckTrue "one record: formula gone", Not TableCell(StagingSheet, FIRST_ROW + 1, 2).HasFormula
        CheckTrue "one record: formula below gone", Not TableCell(StagingSheet, FIRST_ROW + 5, 3).HasFormula
        CheckTrue "one record: line formula gone", Not TableCell(StagingSheet, FIRST_ROW + 3, 1).HasFormula
        CheckTrue "one record: rows below cleared", IsEmpty(TableCell(StagingSheet, FIRST_ROW + 1, 2).Value)
        CheckSame "one record: row count", "1", CStr(StagedRowCount(KIND_RRAO))
    'Make a load of four records fail over it
        MarkBefore = StagingFingerprint(KIND_RRAO)
        WriteMainFile
        FailedLoad "rollback 2"
        CheckSame "rollback 2: fingerprint", MarkBefore, StagingFingerprint(KIND_RRAO)
        CheckSame "rollback 2: row count", "1", CStr(StagedRowCount(KIND_RRAO))
        CheckTrue "rollback 2: rows below cleared", IsEmpty(TableCell(StagingSheet, FIRST_ROW + 3, 5).Value)
        CheckSame "rollback 2: status", STAGING_LOADED, RefreshStagingStatus(KIND_RRAO)
        CheckSame "rollback 2: records", "1", CStr(TableCell(StagingSheet, STAGING_RECORDS_ROW, 2).Value)
    'Release the object reference
        Set StagingSheet = Nothing

End Sub

Private Sub CheckOtherFiles()

'
'-------------------------------------------------------------------------------
'            STAGE A HEADER ONLY, A REJECTED FILE, DELTA AND DRC_SEC
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks a structural finding, a file with a header only and files of two other
'   kinds.
'
' WHY THIS EXISTS
'   A rejected file writes nothing; a file without records leaves no row; every kind
'   has its sheet and its columns.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rejects a file without the column Comment, stages a header only, then stages a
'   Delta file whose first column is Sensitivity and a DRC_SEC file.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   WriteFile, CheckSame, CheckTrue; ImportCsv_Silent (M_Main).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckOtherFiles"

    Dim StagingSheet            As Object       'Import_RRAO, Import_Delta, then Import_DRC_SEC
    Dim MarkBefore              As String       'Fingerprint of the rows before the rejected file

'-------------------------------------------------------------------------------
' REJECTED FILE
'-------------------------------------------------------------------------------
    'A structural finding writes nothing
        Set StagingSheet = GetSheet(SH_IMP_RRAO)
        MarkBefore = StagingFingerprint(KIND_RRAO)
        WriteFile "ID;Category;GrossNotional" & vbLf & "R1;EXOTIC;5" & vbLf, vbNullString
        CheckSame "rejected", "RESULT=REJECTED; findings=1; first=CSV-HEADER-MISSING|1|0|Comment", _
            ImportCsv_Silent(KIND_RRAO, TestFilePath())
        CheckSame "rejected: rows", MarkBefore, StagingFingerprint(KIND_RRAO)
        CheckSame "rejected: status", STAGING_LOADED, StagingStatus(KIND_RRAO)

'-------------------------------------------------------------------------------
' HEADER ONLY
'-------------------------------------------------------------------------------
    'A file without records leaves no row and no fingerprint
        WriteFile HEADER_RRAO & vbLf, vbNullString
        CheckSame "header only", "RESULT=LOADED; records=0; findings=0", ImportCsv_Silent(KIND_RRAO, TestFilePath())
        CheckSame "header only: row count", "0", CStr(StagedRowCount(KIND_RRAO))
        CheckSame "header only: fingerprint", vbNullString, CStr(TableCell(StagingSheet, STAGING_MARK_ROW, 2).Value)
        CheckSame "header only: records", "0", CStr(TableCell(StagingSheet, STAGING_RECORDS_ROW, 2).Value)
        CheckSame "header only: status", STAGING_LOADED, RefreshStagingStatus(KIND_RRAO)

'-------------------------------------------------------------------------------
' DELTA
'-------------------------------------------------------------------------------
    'Columns in another order; a negative number stays the text of the file
        WriteFile "Sensitivity;ID;RiskClass;Bucket;Qualifier;SubType;Tenor;Comment" & vbLf & _
            "-1500.25;D1;GIRR;EUR;OIS;;0.25;" & vbLf, vbNullString
        CheckSame "delta", "RESULT=LOADED; records=1; findings=0", ImportCsv_Silent("Delta", TestFilePath())
        Set StagingSheet = GetSheet(SH_IMP_DELTA)
        CheckSame "delta: line", "2", CStr(TableCell(StagingSheet, FIRST_ROW, 1).Value)
        CheckSame "delta: ID", "D1", CStr(TableCell(StagingSheet, FIRST_ROW, 2).Value)
        CheckSame "delta: Bucket", "EUR", CStr(TableCell(StagingSheet, FIRST_ROW, 4).Value)
        CheckTrue "delta: empty SubType", IsEmpty(TableCell(StagingSheet, FIRST_ROW, 6).Value)
        CheckSame "delta: Tenor", "0.25", CStr(TableCell(StagingSheet, FIRST_ROW, 7).Value)
        CheckTrue "delta: Sensitivity as text", VarType(TableCell(StagingSheet, FIRST_ROW, 8).Value) = vbString
        CheckSame "delta: Sensitivity", "-1500.25", CStr(TableCell(StagingSheet, FIRST_ROW, 8).Value)
        CheckSame "delta: status", STAGING_LOADED, StagingStatus("Delta")
        CheckSame "delta: RRAO untouched", STAGING_LOADED, StagingStatus(KIND_RRAO)

'-------------------------------------------------------------------------------
' DRC_SEC
'-------------------------------------------------------------------------------
    'The securitizations of the DRC reach their own sheet; a | in the pool, a blank product and a
    'negative market value stay the text of the file
        WriteFile "ID;Portfolio;Pool;Tranche;Bucket;Product;RiskWeight;CreditQuality;MarketValue;Maturity;Cash;Comment" & _
            vbLf & "S1;NCTP;Q|A;B;RMBS_EUROPE;;0.2;;-1000;0.5;Y;" & vbLf, vbNullString
        CheckSame "drc_sec", "RESULT=LOADED; records=1; findings=0", ImportCsv_Silent("DRC_SEC", TestFilePath())
        Set StagingSheet = GetSheet(SH_IMP_DRC_SEC)
        CheckSame "drc_sec: line", "2", CStr(TableCell(StagingSheet, FIRST_ROW, 1).Value)
        CheckSame "drc_sec: Pool", "Q|A", CStr(TableCell(StagingSheet, FIRST_ROW, 4).Value)
        CheckSame "drc_sec: Bucket", "RMBS_EUROPE", CStr(TableCell(StagingSheet, FIRST_ROW, 6).Value)
        CheckTrue "drc_sec: empty Product", IsEmpty(TableCell(StagingSheet, FIRST_ROW, 7).Value)
        CheckSame "drc_sec: RiskWeight", "0.2", CStr(TableCell(StagingSheet, FIRST_ROW, 8).Value)
        CheckTrue "drc_sec: MarketValue as text", VarType(TableCell(StagingSheet, FIRST_ROW, 10).Value) = vbString
        CheckSame "drc_sec: MarketValue", "-1000", CStr(TableCell(StagingSheet, FIRST_ROW, 10).Value)
        CheckSame "drc_sec: Cash", "Y", CStr(TableCell(StagingSheet, FIRST_ROW, 12).Value)
        CheckSame "drc_sec: status", STAGING_LOADED, StagingStatus("DRC_SEC")
        CheckSame "drc_sec: Delta untouched", STAGING_LOADED, StagingStatus("Delta")
    'Release the object reference
        Set StagingSheet = Nothing

End Sub

Private Sub CheckFailures()

'
'-------------------------------------------------------------------------------
'                          CHECK THE IMPORTS THAT FAIL
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the outcome of a value too long for a cell, a missing file, an unknown
'   kind and a stage without a file read.
'
' WHY THIS EXISTS
'   Each stops before the sheet is touched, with a message of the format.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stages one record over the sheet first, so that an unchanged sheet can be seen.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   WriteFile, CheckSame; ImportCsv_Silent (M_Main); StageCsvRead (CORE_Staging).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckFailures"

    Dim MarkBefore              As String       'Fingerprint of the rows before the failures
    Dim Outcome                 As String       'Outcome or error of a step

'-------------------------------------------------------------------------------
' FAIL BEFORE THE WRITE
'-------------------------------------------------------------------------------
    'One record on the sheet
        WriteFile HEADER_RRAO & vbLf & "R1;EXOTIC;5;kept" & vbLf, vbNullString
        CheckSame "failures: loaded", "RESULT=LOADED; records=1; findings=0", ImportCsv_Silent(KIND_RRAO, TestFilePath())
        MarkBefore = StagingFingerprint(KIND_RRAO)
    'A value longer than a cell holds
        WriteFile HEADER_RRAO & vbLf & "L1;EXOTIC;5;" & String$(32768, "x") & vbLf, vbNullString
        CheckSame "too long", "RESULT=FAILED; error=The value of CSV line 2, column Comment, has 32768 characters: " & _
            "a cell holds at most 32767", ImportCsv_Silent(KIND_RRAO, TestFilePath())
    'A missing file and an unknown kind
        Outcome = ImportCsv_Silent(KIND_RRAO, TestFilePath() & ".missing")
        CheckSame "missing file", "RESULT=FAILED; error=Cannot read the file '" & TestFilePath() & ".missing': ", _
            Left$(Outcome, Len(TestFilePath()) + 54)
        CheckSame "unknown kind", "RESULT=FAILED; error=Unknown kind of CSV file 'rrao': the kinds are " & _
            "Delta, Vega, Curvature, DRC, DRC_SEC, RRAO", ImportCsv_Silent("rrao", TestFilePath())
    'Staging without a file read
        ClearCsvResult
        On Error Resume Next
        Outcome = StageCsvRead(KIND_RRAO, TestFilePath())
        Outcome = Err.Description
        On Error GoTo 0
        CheckSame "nothing read", "No file of the kind RRAO is read: nothing can be staged", Outcome
    'The sheet did not change
        CheckSame "failures: rows", MarkBefore, StagingFingerprint(KIND_RRAO)
        CheckSame "failures: status", STAGING_LOADED, StagingStatus(KIND_RRAO)

End Sub

Private Sub CheckFindingsText()

'
'-------------------------------------------------------------------------------
'                        CHECK THE LINES OF THE FINDINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the lines that the command with dialogs shows for the findings of a file.
'
' WHY THIS EXISTS
'   A finding of a record names its line, its record and its column; a blank record
'   has no column; the findings left out are counted.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the main file and lists two of its three findings.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   WriteMainFile, CheckSame; ReadCsvFile, ClearCsvResult (CORE_CsvReader);
'   ImportFindingsText (CORE_Staging).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckFindingsText"

'-------------------------------------------------------------------------------
' LIST
'-------------------------------------------------------------------------------
    'Two lines and the count of the others
        WriteMainFile
        ReadCsvFile KIND_RRAO, TestFilePath()
        CheckSame "findings text", "Line 3, record 2, Category: CSV-FORMULA: A text cannot start with =, +, - or @" & _
            vbCrLf & "Line 4, record 3: CSV-BLANK-RECORD: The record is blank" & vbCrLf & "... and 1 more.", _
            ImportFindingsText(2)
        ClearCsvResult
        CheckSame "findings text: none", vbNullString, ImportFindingsText(10)

End Sub

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub CheckValidation()

'
'-------------------------------------------------------------------------------
'                    CHECK THE VALIDATION OF THE STAGED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates staged rows and checks the outcome, the statuses, the lines of Log, the
'   marks of the cells and what makes a validation out of date.
'
' WHY THIS EXISTS
'   The second step of the import (#527): a staged row the run would skip is an error
'   with the code the run logs, and any change after a validation makes it out of
'   date.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - refuses with nothing staged and with a formula among the staged cells
'     - validates two Delta rows, one of them with the warning SBM-COM-SPOT-VERTEX,
'       and one RRAO row: VALID, with the warning on Log, on its staged cell
'     - makes the validation out of date with a staged cell, an input sheet, a
'       parameter and a setting, each put back and validated again
'     - corrects a staged cell into a value the format refuses and adds a row by hand
'       with a tenor the run rejects: INVALID, with both errors on Log and marked
'     - puts the rows back: VALID again and the marks gone
'     - stages two DRC rows of one obligor in two buckets: a finding about several rows
'     - makes a setting invalid: one error of the parameters for every sheet with rows
'     - empties the staging sheets
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckSame, CheckTrue, CheckLogLine, CheckFill, SetLooked, WriteFile, TestFilePath;
'   ValidateStaging_Silent, ImportCsv_Silent (M_Main); StagingStatus,
'   RefreshStagingStatus, StagingValidationCurrent, ClearStaging (CORE_Staging);
'   GetSheet, TableCell, BeginWrite, EndWrite (CORE_Sheet).
'
' NOTES
'   The workbook is the one M_Setup.BuildWorkbook builds; every value changed on it is
'   put back.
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
    Const PROC_NAME             As String = "TEST_Staging.CheckValidation"
    Const HEADER_DELTA          As String = "ID;RiskClass;Bucket;Qualifier;SubType;Tenor;Sensitivity;Comment"
    Const HEADER_DRC            As String = "ID;Obligor;Bucket;CreditQuality;Seniority;Notional;MarketValue;Maturity;LGD;Comment"
    Const VALID_OUTCOME         As String = "RESULT=VALID; errors=0; warnings=1; rows=3"

    Dim StagingSheet            As Object       'Import_Delta
    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being emptied
    Dim Kept                    As Variant      'Value of a cell before the test changes it

'-------------------------------------------------------------------------------
' REFUSALS
'-------------------------------------------------------------------------------
    'Nothing staged, then a formula among the staged cells
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        CheckSame "validate: nothing staged", "RESULT=REFUSED; reason=nothing is staged", ValidateStaging_Silent()
        Set StagingSheet = GetSheet(SH_IMP_DELTA)
        TableCell(StagingSheet, FIRST_ROW, 2).Formula = "=1+1"
        CheckSame "validate: formula", "RESULT=REFUSED; reason=" & SH_IMP_DELTA & " holds a formula", _
            ValidateStaging_Silent()
        TableCell(StagingSheet, FIRST_ROW, 2).ClearContents

'-------------------------------------------------------------------------------
' VALID ROWS
'-------------------------------------------------------------------------------
    'Two Delta rows, the second with a warning, and one RRAO row
        WriteFile HEADER_DELTA & vbLf & "D1;GIRR;EUR;ESTR;YIELD;1;5000000;" & vbLf & _
            "D2;COM;2;BRENT;ROTTERDAM;0;1000;" & vbLf, vbNullString
        CheckSame "validate: delta staged", "RESULT=LOADED; records=2; findings=0", ImportCsv_Silent("Delta", TestFilePath())
        WriteFile HEADER_RRAO & vbLf & "R1;EXOTIC;1000;" & vbLf, vbNullString
        CheckSame "validate: rrao staged", "RESULT=LOADED; records=1; findings=0", ImportCsv_Silent(KIND_RRAO, TestFilePath())
        CheckSame "validate: valid", VALID_OUTCOME, ValidateStaging_Silent()
        CheckSame "validate: delta status", STAGING_VALID, StagingStatus("Delta")
        CheckSame "validate: rrao status", STAGING_VALID, StagingStatus(KIND_RRAO)
        CheckSame "validate: vega status", STAGING_EMPTY, StagingStatus("Vega")
        CheckTrue "validate: current", StagingValidationCurrent()
    'The warning is on the staged cell of the tenor, with its CSV line and a link to it
        CheckLogLine "validate: warning", "SBM-COM-SPOT-VERTEX", "WARN", SH_IMP_DELTA & " row 13", _
            "Commodity tenor 0 is assigned to the 0.25-year vertex (CSV line 3)", "D2", SH_IMP_DELTA & "'!I13"
        CheckFill "validate: warning cell", StagingSheet, FIRST_ROW + 1, 7, COLOR_WARN_FILL
        CheckFill "validate: other cell", StagingSheet, FIRST_ROW + 1, 8, COLOR_INPUT_CELL

'-------------------------------------------------------------------------------
' OUT OF DATE
'-------------------------------------------------------------------------------
    'A staged cell: every sheet with rows is out of date, and stays so when the cell is put back
        TableCell(StagingSheet, FIRST_ROW, 8).Value = "6000000"
        CheckSame "staged cell: delta", STAGING_OUT_OF_DATE, RefreshStagingStatus("Delta")
        CheckSame "staged cell: rrao", STAGING_OUT_OF_DATE, RefreshStagingStatus(KIND_RRAO)
        CheckTrue "staged cell: not current", Not StagingValidationCurrent()
        TableCell(StagingSheet, FIRST_ROW, 8).Value = "5000000"
        CheckSame "staged cell: put back", STAGING_OUT_OF_DATE, RefreshStagingStatus("Delta")
        CheckSame "staged cell: validated again", VALID_OUTCOME, ValidateStaging_Silent()
        CheckTrue "staged cell: current again", StagingValidationCurrent()
    'An input sheet
        Kept = SetLooked(SH_IN_RRAO, "", "X1")
        CheckSame "input sheet: out of date", STAGING_OUT_OF_DATE, RefreshStagingStatus(KIND_RRAO)
        SetLooked SH_IN_RRAO, "", Kept
        CheckSame "input sheet: validated again", VALID_OUTCOME, ValidateStaging_Silent()
    'A parameter
        Kept = SetLooked(SH_P_RRAO, "EXOTIC", 0.02)
        CheckSame "parameter: out of date", STAGING_OUT_OF_DATE, RefreshStagingStatus("Delta")
        SetLooked SH_P_RRAO, "EXOTIC", Kept
        CheckSame "parameter: validated again", VALID_OUTCOME, ValidateStaging_Silent()
    'A setting
        Kept = SetLooked(SH_CONTROL, "GIRR_SPECIFIED_CCY_DISCRETION", False)
        CheckSame "setting: out of date", STAGING_OUT_OF_DATE, RefreshStagingStatus(KIND_RRAO)
        SetLooked SH_CONTROL, "GIRR_SPECIFIED_CCY_DISCRETION", Kept
        CheckSame "setting: validated again", VALID_OUTCOME, ValidateStaging_Silent()

'-------------------------------------------------------------------------------
' ERRORS
'-------------------------------------------------------------------------------
    'A value the format refuses, and a row added by hand with a tenor the run rejects
        TableCell(StagingSheet, FIRST_ROW, 8).Value = "1,5"
        TableCell(StagingSheet, FIRST_ROW + 2, 2).Value = "D3"
        TableCell(StagingSheet, FIRST_ROW + 2, 3).Value = "GIRR"
        TableCell(StagingSheet, FIRST_ROW + 2, 4).Value = "EUR"
        TableCell(StagingSheet, FIRST_ROW + 2, 5).Value = "ESTR"
        TableCell(StagingSheet, FIRST_ROW + 2, 6).Value = "YIELD"
        TableCell(StagingSheet, FIRST_ROW + 2, 7).Value = "7"
        TableCell(StagingSheet, FIRST_ROW + 2, 8).Value = "100"
        CheckSame "errors: outcome", "RESULT=INVALID; errors=2; warnings=1; rows=4; first=CSV-NUMBER|" & _
            SH_IMP_DELTA & "!J12", ValidateStaging_Silent()
        CheckSame "errors: delta status", STAGING_INVALID, StagingStatus("Delta")
        CheckSame "errors: rrao status", STAGING_VALID, StagingStatus(KIND_RRAO)
        CheckTrue "errors: not current", Not StagingValidationCurrent()
    'The finding of the format, the finding of the run and the warning, each on its staged cell
        CheckLogLine "errors: format", "CSV-NUMBER", "ERROR", SH_IMP_DELTA & " row 12", vbNullString, "D1", _
            SH_IMP_DELTA & "'!J12"
        CheckLogLine "errors: run", "SBM-GIRR-TENOR", "ERROR", SH_IMP_DELTA & " row 14", vbNullString, "D3", _
            SH_IMP_DELTA & "'!I14"
        CheckLogLine "errors: warning", "SBM-COM-SPOT-VERTEX", "WARN", SH_IMP_DELTA & " row 13", _
            "Commodity tenor 0 is assigned to the 0.25-year vertex (CSV line 3)", "D2", SH_IMP_DELTA & "'!I13"
        CheckFill "errors: format cell", StagingSheet, FIRST_ROW, 8, COLOR_FAIL_FILL
        CheckFill "errors: run cell", StagingSheet, FIRST_ROW + 2, 7, COLOR_FAIL_FILL
        CheckFill "errors: warning cell", StagingSheet, FIRST_ROW + 1, 7, COLOR_WARN_FILL
    'Put the rows back: valid again, and the marks of the errors gone
        TableCell(StagingSheet, FIRST_ROW, 8).Value = "5000000"
        StagingSheet.Range(TableCell(StagingSheet, FIRST_ROW + 2, 1), _
            TableCell(StagingSheet, FIRST_ROW + 2, 9)).ClearContents
        CheckSame "errors: corrected", VALID_OUTCOME, ValidateStaging_Silent()
        CheckFill "errors: format cell unmarked", StagingSheet, FIRST_ROW, 8, COLOR_INPUT_CELL
        CheckTrue "errors: run cell unmarked", TableCell(StagingSheet, FIRST_ROW + 2, 7).Interior.Color <> COLOR_FAIL_FILL

'-------------------------------------------------------------------------------
' SEVERAL ROWS AND THE PARAMETERS
'-------------------------------------------------------------------------------
    'Two DRC rows of one obligor in two buckets: one finding about the sheet
        ClearStaging "Delta"
        CheckSame "obligor: delta emptied", vbNullString, CStr(TableCell(StagingSheet, STAGING_MARK_ROW, STAGING_CHECK_COLUMN).Value)
        WriteFile HEADER_DRC & vbLf & "J1;OBLIGOR_X;CORP;CQS2;SENIOR;1000;1000;1;;" & vbLf & _
            "J2;OBLIGOR_X;SOV;CQS2;SENIOR;1000;1000;1;;" & vbLf, vbNullString
        CheckSame "obligor: staged", "RESULT=LOADED; records=2; findings=0", ImportCsv_Silent("DRC", TestFilePath())
        CheckSame "obligor: outcome", "RESULT=INVALID; errors=1; warnings=0; rows=3; first=DRC-OBLIGOR-SPLIT|" & _
            SH_IMP_DRC, ValidateStaging_Silent()
        CheckLogLine "obligor: line", "DRC-OBLIGOR-SPLIT", "ERROR", SH_IMP_DRC, vbNullString, "OBLIGOR_X", vbNullString
        CheckSame "obligor: rrao status", STAGING_VALID, StagingStatus(KIND_RRAO)
    'A setting that stops a run stops the rules: one error for each sheet with rows
        Kept = SetLooked(SH_CONTROL, "GIRR_SPECIFIED_CCY_DISCRETION", "maybe")
        CheckSame "parameters: outcome", "RESULT=INVALID; errors=2; warnings=0; rows=3; first=IMPORT-PARAMETERS|-", _
            ValidateStaging_Silent()
        CheckLogLine "parameters: line", "IMPORT-PARAMETERS", "ERROR", "Parameters", vbNullString, vbNullString, vbNullString
        CheckSame "parameters: rrao status", STAGING_INVALID, StagingStatus(KIND_RRAO)
        SetLooked SH_CONTROL, "GIRR_SPECIFIED_CCY_DISCRETION", Kept

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
    'Empty every staging sheet
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        CheckSame "validate: emptied", STAGING_EMPTY, StagingStatus(KIND_RRAO)
    'Release the object reference
        Set StagingSheet = Nothing

End Sub

Private Sub CheckLogLine( _
    ByVal stepName As String, _
    ByVal code As String, _
    ByVal level As String, _
    ByVal source As String, _
    ByVal message As String, _
    ByVal reference As String, _
    ByVal link As String)
'
'-------------------------------------------------------------------------------
'                      CHECK A LINE OF A VALIDATION ON LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the first line of Log with a code: its level, source, message, reference,
'   link and origin.
'
' WHY THIS EXISTS
'   A finding of a validation of the staged rows names its staged row and links to its
'   cell (#527).
'
' INPUTS
'   stepName
'     Name of the step, for the message of a difference
'
'   code
'     Code of the line
'
'   level, source, reference
'     What the line must show
'
'   message
'     The message, or its end when it ends with the CSV line; blank not to check it
'
'   link
'     The end of the target of the link, such as Import_Delta'!I13; blank for a line
'     without a link
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds the line by its code, then compares each column; the origin is IMPORT.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckSame, CheckTrue; GetSheet, TableCell (CORE_Sheet); SH_LOG, LAYOUT_HEADER_ROW
'   (CORE_Config).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckLogLine"
    Const MAX_LINES             As Long = 200       'Lines of Log looked at

    Dim LogSheet                As Object       'Log
    Dim SheetRow                As Long         'Row of the line
    Dim Found                   As Boolean      'True once the line is found
    Dim Formula                 As String       'Formula of the reference

'-------------------------------------------------------------------------------
' FIND THE LINE
'-------------------------------------------------------------------------------
    'Find the first line with the code
        Set LogSheet = GetSheet(SH_LOG)
        For SheetRow = LAYOUT_HEADER_ROW + 1 To LAYOUT_HEADER_ROW + MAX_LINES
            If CStr(TableCell(LogSheet, SheetRow, 6).Value) = code Then
                Found = True
                Exit For
            End If
        Next SheetRow
        CheckTrue stepName & ": line found", Found

'-------------------------------------------------------------------------------
' CHECK THE LINE
'-------------------------------------------------------------------------------
    'Level, source, message, reference and origin
        CheckSame stepName & ": level", level, CStr(TableCell(LogSheet, SheetRow, 1).Value)
        CheckSame stepName & ": source", source, CStr(TableCell(LogSheet, SheetRow, 2).Value)
        If Len(message) > 0 Then CheckSame stepName & ": message", message, CStr(TableCell(LogSheet, SheetRow, 3).Value)
        CheckSame stepName & ": reference", reference, CStr(TableCell(LogSheet, SheetRow, 5).Value)
        CheckSame stepName & ": origin", "IMPORT", CStr(TableCell(LogSheet, SheetRow, 8).Value)
    'The link to the staged cell, or none
        Formula = CStr(TableCell(LogSheet, SheetRow, 5).Formula)
        If Len(link) > 0 Then
            CheckTrue stepName & ": link " & Formula, InStr(1, Formula, "HYPERLINK", TEXT_COMPARE) > 0 And _
                InStr(1, Formula, link, BINARY_COMPARE) > 0
        Else
            CheckTrue stepName & ": no link " & Formula, InStr(1, Formula, "HYPERLINK", TEXT_COMPARE) = 0
        End If
    'A finding about a row ends with its CSV line, or says it has none
        If Len(link) > 0 Then
            CheckTrue stepName & ": CSV line", Right$(CStr(TableCell(LogSheet, SheetRow, 3).Value), 1) = ")"
        End If
    'Release the object reference
        Set LogSheet = Nothing

End Sub

Private Sub CheckFill( _
    ByVal stepName As String, _
    ByVal ws As Object, _
    ByVal sheetRow As Long, _
    ByVal tableColumn As Long, _
    ByVal expected As Long)
'
'-------------------------------------------------------------------------------
'                           CHECK THE FILL OF A CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the fill color of a cell of a staging table.
'
' WHY THIS EXISTS
'   A validation marks the cells of its findings and takes the marks of the last one
'   off (#527).
'
' INPUTS
'   stepName
'     Name of the step, for the message of a difference
'
'   ws, sheetRow, tableColumn
'     Sheet, row and table column of the cell
'
'   expected
'     Fill color expected
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the color as text.
'
' ERROR POLICY
'   Raises at a difference.
'
' DEPENDENCIES
'   CheckSame; TableCell (CORE_Sheet).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckFill"

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Compare the fill
        CheckSame stepName, CStr(expected), CStr(TableCell(ws, sheetRow, tableColumn).Interior.Color)

End Sub

Private Function SetLooked(ByVal sheetName As String, ByVal key As String, ByVal newValue As Variant) As Variant

'
'-------------------------------------------------------------------------------
'                  CHANGE A VALUE OF AN INPUT OR SETTING SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a value next to a key of a sheet, or in the first cell of the first data row
'   of an input sheet, and returns the value it replaced.
'
' WHY THIS EXISTS
'   A change of an input sheet, a parameter or a setting makes a validation out of date
'   (#527); the test changes one and puts it back.
'
' INPUTS
'   sheetName
'     Sheet to change
'
'   key
'     Text of a cell of the sheet whose right neighbour is changed; blank for the first
'     cell of the first data row
'
'   newValue
'     Value to write
'
' RETURNS
'   The value of the cell before the write, Empty for an empty cell.
'
' BEHAVIOR
'   Looks for the key in the first rows and columns of the sheet, opens a write window
'   and writes.
'
' ERROR POLICY
'   Raises when the key is not found.
'
' DEPENDENCIES
'   GetSheet, TableCell, BeginWrite, EndWrite (CORE_Sheet); LAYOUT_FIRST_DATA_ROW
'   (CORE_Config).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.SetLooked"
    Const MAX_ROWS              As Long = 300       'Rows looked at
    Const MAX_COLUMNS           As Long = 8         'Columns looked at

    Dim TargetSheet             As Object       'Sheet to change
    Dim Target                  As Object       'Cell to change
    Dim RowIndex                As Long         'Row being looked at
    Dim ColumnIndex             As Long         'Column being looked at

'-------------------------------------------------------------------------------
' FIND THE CELL
'-------------------------------------------------------------------------------
    'The first cell of the first data row, or the right neighbour of the key
        Set TargetSheet = GetSheet(sheetName)
        If Len(key) = 0 Then
            Set Target = TableCell(TargetSheet, LAYOUT_FIRST_DATA_ROW, 1)
        Else
            For RowIndex = 1 To MAX_ROWS
                For ColumnIndex = 1 To MAX_COLUMNS
                    If CStr(TargetSheet.Cells(RowIndex, ColumnIndex).Value) = key Then
                        Set Target = TargetSheet.Cells(RowIndex, ColumnIndex + 1)
                        Exit For
                    End If
                Next ColumnIndex
                If Not Target Is Nothing Then Exit For
            Next RowIndex
        End If
        If Target Is Nothing Then Err.Raise vbObjectError + 1, PROC_NAME, key & " not found on " & sheetName

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Keep the value and write the new one
        SetLooked = Target.Value
        BeginWrite
        If IsEmpty(newValue) Then
            Target.ClearContents
        Else
            Target.Value = newValue
        End If
        EndWrite
    'Release the object references
        Set TargetSheet = Nothing
        Set Target = Nothing

End Function

Private Sub CheckMainRows(ByVal ws As Object, ByVal stepName As String)

'
'-------------------------------------------------------------------------------
'                        CHECK THE ROWS OF THE MAIN FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks every staged cell of the main file.
'
' WHY THIS EXISTS
'   The first load and the replacement must give the same cells.
'
' INPUTS
'   ws
'     Import_RRAO
'
'   stepName
'     Name of the step, for a failure
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the line, the four values and their type, row by row; the blank record of
'   line 4 is not staged.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckRow, CheckTrue.
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckMainRows"

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Each staged record, then the formula that is only a text
        CheckRow ws, stepName, 0, 2, Array("007", "EXOTIC", "1E5", "plain")
        CheckRow ws, stepName, 1, 3, Array("R2", "=1+1", "1000000", "'quoted")
        CheckRow ws, stepName, 2, 5, Array("R4", "TRUE", "1/2", "semi;colon " & Chr$(34) & "q" & Chr$(34))
        CheckRow ws, stepName, 3, 6, Array("R5", "OTHER", "0.5", "caf" & ChrW(233))
        CheckTrue stepName & ": =1+1 is not a formula", Not TableCell(ws, FIRST_ROW + 1, 3).HasFormula

End Sub

Private Sub CheckRow( _
    ByVal ws As Object, _
    ByVal stepName As String, _
    ByVal rowOffset As Long, _
    ByVal fileLine As Long, _
    ByVal values As Variant)
'
'-------------------------------------------------------------------------------
'                             CHECK ONE STAGED ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the line number and the values of one staged row.
'
' WHY THIS EXISTS
'   Every value must be a text equal to the one of the file.
'
' INPUTS
'   ws
'     Staging sheet
'
'   stepName
'     Name of the step, for a failure
'
'   rowOffset
'     Row after the first staged row, from 0
'
'   fileLine
'     Line of the record in the file
'
'   values
'     Values of the record, in the order of the table
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the first cell with the line, then each cell with its value, as text and
'   with case.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckSame, CheckTrue; TableCell (CORE_Sheet).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckRow"

    Dim ValueIndex              As Long         'Value being compared
    Dim What                    As String       'Name of the check
    Dim CellValue               As Variant      'Value of the cell

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'The line, then each value as a text
        CheckSame stepName & ": line " & CStr(fileLine), CStr(fileLine), CStr(TableCell(ws, FIRST_ROW + rowOffset, 1).Value)
        For ValueIndex = LBound(values) To UBound(values)
            What = stepName & ": line " & CStr(fileLine) & ", column " & CStr(ValueIndex - LBound(values) + 2)
            CellValue = TableCell(ws, FIRST_ROW + rowOffset, ValueIndex - LBound(values) + 2).Value
            CheckTrue What & " is a text", VarType(CellValue) = vbString
            CheckSame What, CStr(values(ValueIndex)), CStr(CellValue)
        Next ValueIndex

End Sub

Private Sub CheckEmptySheet(ByVal stepName As String)

'
'-------------------------------------------------------------------------------
'                         CHECK AN EMPTY STAGING SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that Import_RRAO has no row, no load and the status EMPTY.
'
' WHY THIS EXISTS
'   The test starts from, and leaves, the state of a new workbook.
'
' INPUTS
'   stepName
'     Name of the step, for a failure
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the status, the count of rows, the file name and the fingerprint.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckSame, CheckTrue.
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckEmptySheet"

    Dim StagingSheet            As Object       'Import_RRAO

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'No row, no load, EMPTY
        Set StagingSheet = GetSheet(SH_IMP_RRAO)
        CheckSame stepName & ": status", STAGING_EMPTY, StagingStatus(KIND_RRAO)
        CheckSame stepName & ": rows", "0", CStr(StagedRowCount(KIND_RRAO))
        CheckSame stepName & ": file", vbNullString, CStr(TableCell(StagingSheet, STAGING_FILE_ROW, 2).Value)
        CheckSame stepName & ": fingerprint", vbNullString, CStr(TableCell(StagingSheet, STAGING_MARK_ROW, 2).Value)
        CheckTrue stepName & ": no edit", Not StagingHasEdits(KIND_RRAO)
        CheckSame stepName & ": Delta status", STAGING_EMPTY, StagingStatus("Delta")
        CheckSame stepName & ": DRC_SEC status", STAGING_EMPTY, StagingStatus("DRC_SEC")
    'Release the object reference
        Set StagingSheet = Nothing

End Sub

Private Sub FailedLoad(ByVal stepName As String)

'
'-------------------------------------------------------------------------------
'                         MAKE A LOAD FAIL AND CHECK IT
'-------------------------------------------------------------------------------
' PURPOSE
'   Stages the test file with the next write made to fail, and checks the error.
'
' WHY THIS EXISTS
'   The two rollbacks fail the same way.
'
' INPUTS
'   stepName
'     Name of the step, for a failure
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks the next write to fail, stages with replaceEdits, captures the error and
'   empties the result of the reader.
'
' ERROR POLICY
'   Raises when the load does not fail with the message of the test.
'
' DEPENDENCIES
'   CheckSame; FailNextStagingWrite, ImportCsvFile (CORE_Staging); ClearCsvResult
'   (CORE_CsvReader).
'
' NOTES
'   The message has nothing added: the rows were put back exactly.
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
    Const PROC_NAME             As String = "TEST_Staging.FailedLoad"

    Dim Outcome                 As String       'Outcome, or the error of the load

'-------------------------------------------------------------------------------
' FAIL
'-------------------------------------------------------------------------------
    'Stage with the write made to fail, and keep the error
        FailNextStagingWrite
        On Error Resume Next
        Outcome = ImportCsvFile(KIND_RRAO, TestFilePath(), True)
        If Err.Number <> 0 Then Outcome = Err.Description
        On Error GoTo 0
        ClearCsvResult
        CheckSame stepName & ": error", "A test asked this write of a staging sheet to fail", Outcome

End Sub

Private Sub WriteMainFile()

'
'-------------------------------------------------------------------------------
'                           WRITE THE MAIN TEST FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the RRAO file of the main checks.
'
' WHY THIS EXISTS
'   Three steps use it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Five records: a leading zero and an exponent; a formula and a leading apostrophe;
'   a blank record; a logical value, a fraction and a quoted delimiter; a character
'   outside ASCII, without a last line end. The findings are CSV-FORMULA on line 3,
'   CSV-BLANK-RECORD on line 4 and CSV-NUMBER on line 5.
'
' ERROR POLICY
'   Raises what WriteFile raises.
'
' DEPENDENCIES
'   WriteFile.
'
' NOTES
'   C3 A9 is e with an acute accent in UTF-8.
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
    Const PROC_NAME             As String = "TEST_Staging.WriteMainFile"

    Dim Q                       As String       'A double quote

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'The records, then the bytes of the accented e
        Q = Chr$(34)
        WriteFile HEADER_RRAO & vbLf & "007;EXOTIC;1E5;plain" & vbLf & "R2;=1+1;1000000;'quoted" & vbLf & ";;;" & vbLf & _
            "R4;TRUE;1/2;" & Q & "semi;colon " & Q & Q & "q" & Q & Q & Q & vbLf & "R5;OTHER;0.5;caf", "C3A9"

End Sub

Private Sub WriteFile(ByVal asciiText As String, ByVal moreHex As String)

'
'-------------------------------------------------------------------------------
'                              WRITE THE TEST FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the test file from an ASCII text and bytes given as hexadecimal digits.
'
' WHY THIS EXISTS
'   Every step writes its file the same way.
'
' INPUTS
'   asciiText
'     Text of the file
'
'   moreHex
'     Bytes to add after it, as hexadecimal digits, or an empty text
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds the bytes and writes them to the path of the test file.
'
' ERROR POLICY
'   Raises what WriteBytes raises.
'
' DEPENDENCIES
'   TextBytes, TestFilePath, WriteBytes (TEST_Csv).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.WriteFile"

    Dim FileBytes()             As Byte         'Bytes of the file
    Dim ByteCount               As Long         'Their number

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Build the bytes and write them
        ByteCount = TextBytes(asciiText, moreHex, FileBytes)
        WriteBytes TestFilePath(), FileBytes, ByteCount

End Sub

Private Sub CheckSame(ByVal what As String, ByVal expected As String, ByVal actual As String)

'
'-------------------------------------------------------------------------------
'                          CHECK THAT TWO TEXTS MATCH
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts a check when two texts are equal, with case, and raises otherwise.
'
' WHY THIS EXISTS
'   A failure names the check and both texts.
'
' INPUTS
'   what
'     Name of the check
'
'   expected, actual
'     The two texts
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares with StrComp in binary mode.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when the texts differ.
'
' DEPENDENCIES
'   ERR_APP (CORE_Util).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckSame"

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Raise on a difference, count a match
        If StrComp(expected, actual, BINARY_COMPARE) <> 0 Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, what & ": expected [" & expected & "], got [" & actual & "]"
        End If
        mChecks = mChecks + 1

End Sub

Private Sub CheckTrue(ByVal what As String, ByVal condition As Boolean)

'
'-------------------------------------------------------------------------------
'                         CHECK THAT A CONDITION HOLDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts a check when a condition holds, and raises otherwise.
'
' WHY THIS EXISTS
'   A failure names the check.
'
' INPUTS
'   what
'     Name of the check
'
'   condition
'     The condition
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests the condition.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when it does not hold.
'
' DEPENDENCIES
'   ERR_APP (CORE_Util).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckTrue"

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Raise when the condition does not hold, count it otherwise
        If Not condition Then Err.Raise vbObjectError + ERR_APP, PROC_NAME, what & ": the condition does not hold"
        mChecks = mChecks + 1

End Sub

Private Sub CheckCommit()

'
'-------------------------------------------------------------------------------
'                    CHECK THE COMMIT OF THE VALIDATED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Commits validated staged rows and checks the refusals, the rollback of a commit
'   that fails at each stage, the rows written, the statuses, the outputs and Log.
'
' WHY THIS EXISTS
'   The third step of the import (#528): a commit replaces the rows of every input sheet
'   with staged rows and leaves the others unchanged, and a fault in the write or the
'   read-back leaves every input sheet as it was.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - refuses with nothing staged and with staged rows that no validation holds
'     - stages and validates three Delta rows, one Curvature row and two RRAO rows,
'       with values a sheet would convert, and checks what the confirmation names
'     - makes the commit fail at the write and at the read-back: the input sheets and
'       the statuses are as they were, and the validation still holds
'     - commits: the rows written, the other input sheets unchanged, the statuses, the
'       outputs cleared, Log, and a second commit refused
'     - edits a committed row: the sheet reads EDITED
'     - commits more RRAO rows than the template formats: the rows past them get the
'       format of an input row
'     - makes the write-back fail too: the outcome says the input sheets could not be
'       put back
'     - writes the sample back to the input sheets and empties the staging sheets
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckSame, CheckTrue, CheckCommitLog, InputSnapshot, WriteFile, TestFilePath;
'   CommitStaging_Silent, ValidateStaging_Silent, ImportCsv_Silent, RunFRTB_Silent
'   (M_Main); CommitPlanText, FailNextCommit, StagingStatus, RefreshStagingStatus,
'   StagingValidationCurrent, ClearStaging (CORE_Staging); LoadSampleData (M_Setup);
'   GetSheet, TableCell (CORE_Sheet).
'
' NOTES
'   The workbook is the one M_Setup.BuildWorkbook builds, with the sample on the input
'   sheets; the sample is written back at the end.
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
    Const PROC_NAME             As String = "TEST_Staging.CheckCommit"
    Const HEADER_DELTA          As String = "ID;RiskClass;Bucket;Qualifier;SubType;Tenor;Sensitivity;Comment"
    Const HEADER_CURVATURE      As String = "ID;RiskClass;Bucket;Qualifier;SubType;CVR_Up;CVR_Down;RefReportingCcy;Comment"
    Const NO_VALIDATION         As String = "RESULT=REFUSED; reason=no current VALID validation of the staged rows"
    Const COMMITTED_OUTCOME     As String = "RESULT=COMMITTED; delta=3; vega=0; curvature=1; drc=0; drc_sec=0; rrao=2"
    Const RESULTS_NOTE          As String = "No results yet: the input sheets changed with a commit of the import; " & _
        "press Run FRTB-ASA."
    Const LONG_COUNT            As Long = 202   'RRAO rows of the long file: two past the formatted rows

    Dim Kinds                   As Variant      'Kinds of file
    Dim KindIndex               As Long         'Kind being emptied
    Dim DeltaSheet              As Object       'In_Delta
    Dim RraoSheet               As Object       'In_RRAO
    Dim Before(1 To 6)          As String       'Input sheets before the commit, as text
    Dim SheetNames              As Variant      'The input sheets
    Dim Outcome                 As String       'Outcome of a step
    Dim Plan                    As String       'What the confirmation names
    Dim FileText                As String       'Text of the long file
    Dim RowIndex                As Long         'Row of the long file
    Dim HasFormula              As Variant      'HasFormula of the committed rows: False, True or Null

'-------------------------------------------------------------------------------
' REFUSALS
'-------------------------------------------------------------------------------
    'Nothing staged, then staged rows that no validation holds
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        CheckSame "commit: nothing staged", "RESULT=REFUSED; reason=nothing is staged", CommitStaging_Silent()
        WriteFile HEADER_RRAO & vbLf & "R1;EXOTIC;1000;" & vbLf & "R2;OTHER;2500.5;1/2" & vbLf, vbNullString
        CheckSame "commit: rrao staged", "RESULT=LOADED; records=2; findings=0", ImportCsv_Silent(KIND_RRAO, TestFilePath())
        CheckSame "commit: not validated", NO_VALIDATION, CommitStaging_Silent()

'-------------------------------------------------------------------------------
' STAGE AND VALIDATE
'-------------------------------------------------------------------------------
    'Delta rows with a bucket number, a number in exponent form and texts a sheet would convert
        WriteFile HEADER_DELTA & vbLf & "K1;GIRR;EUR;ESTR;YIELD;1;5000000;007" & vbLf & _
            "K2;CSR_NS;1;ITALY;BOND;0.5;-1250.5;'quoted" & vbLf & "K3;EQ;8;BANK_A;SPOT;;2E3;TRUE" & vbLf, vbNullString
        CheckSame "commit: delta staged", "RESULT=LOADED; records=3; findings=0", ImportCsv_Silent("Delta", TestFilePath())
    'A curvature row with the flag of the reporting currency
        WriteFile HEADER_CURVATURE & vbLf & "Q1;FX;USD;USD;;-40000;-35000;TRUE;flag" & vbLf, vbNullString
        CheckSame "commit: curvature staged", "RESULT=LOADED; records=1; findings=0", _
            ImportCsv_Silent("Curvature", TestFilePath())
        Outcome = ValidateStaging_Silent()
        CheckTrue "commit: validated " & Outcome, Left$(Outcome, Len("RESULT=VALID;")) = "RESULT=VALID;"
    'The confirmation names each input sheet with what happens to it
        Plan = CommitPlanText()
        CheckTrue "commit: plan delta " & Plan, InStr(1, Plan, SH_IN_DELTA & ": its 48 rows replaced by the 3 staged rows of " & _
            SH_IMP_DELTA, BINARY_COMPARE) = 1
        CheckTrue "commit: plan curvature", InStr(1, Plan, SH_IN_CURV & ": its 12 rows replaced by the 1 staged row of " & _
            SH_IMP_CURV, BINARY_COMPARE) > 0
        CheckTrue "commit: plan vega", InStr(1, Plan, SH_IN_VEGA & ": left as it is; " & SH_IMP_VEGA & " holds no rows", _
            BINARY_COMPARE) > 0
    'The input sheets as they are now
        SheetNames = Array(SH_IN_DELTA, SH_IN_VEGA, SH_IN_CURV, SH_IN_DRC, SH_IN_DRC_SEC, SH_IN_RRAO)
        For KindIndex = 1 To 6
            Before(KindIndex) = InputSnapshot(CStr(SheetNames(KindIndex - 1)))
        Next KindIndex

'-------------------------------------------------------------------------------
' A COMMIT THAT FAILS
'-------------------------------------------------------------------------------
    'At the write: the first input sheet written is put back and checked
        FailNextCommit "write"
        CheckSame "write fault: outcome", "RESULT=FAILED; error=A test asked this commit to fail after its first write; " & _
            "rollback=VERIFIED", CommitStaging_Silent()
        For KindIndex = 1 To 6
            CheckSame "write fault: " & SheetNames(KindIndex - 1), Before(KindIndex), InputSnapshot(CStr(SheetNames(KindIndex - 1)))
        Next KindIndex
        CheckSame "write fault: text format", TEXT_FORMAT & "|" & TEXT_FORMAT & "|General", BucketFormats()
        CheckSame "write fault: delta status", STAGING_VALID, StagingStatus("Delta")
        CheckTrue "write fault: still current", StagingValidationCurrent()
        CheckCommitLog "write fault", "IMPORT-COMMIT-FAILED", "ERROR", "The commit failed: RESULT=FAILED; error=A test asked"
    'At the read-back: every input sheet written is put back and checked
        FailNextCommit "verify"
        CheckSame "verify fault: outcome", "RESULT=FAILED; error=A test asked the read-back of " & SH_IN_DELTA & _
            " to find a difference; rollback=VERIFIED", CommitStaging_Silent()
        For KindIndex = 1 To 6
            CheckSame "verify fault: " & SheetNames(KindIndex - 1), Before(KindIndex), InputSnapshot(CStr(SheetNames(KindIndex - 1)))
        Next KindIndex
        CheckSame "verify fault: rrao status", STAGING_VALID, StagingStatus(KIND_RRAO)
        CheckTrue "verify fault: still current", StagingValidationCurrent()

'-------------------------------------------------------------------------------
' A COMMIT
'-------------------------------------------------------------------------------
    'Commit: three input sheets replaced, the other three unchanged
        CheckSame "commit: outcome", COMMITTED_OUTCOME, CommitStaging_Silent()
        CheckSame "commit: vega unchanged", Before(2), InputSnapshot(SH_IN_VEGA)
        CheckSame "commit: drc unchanged", Before(4), InputSnapshot(SH_IN_DRC)
        CheckSame "commit: drc_sec unchanged", Before(5), InputSnapshot(SH_IN_DRC_SEC)
    'Each value as a person types it: numbers, a bucket number, and texts kept as texts
        Set DeltaSheet = GetSheet(SH_IN_DELTA)
        CheckSame "commit: delta row 1", "String:K1|String:GIRR|String:EUR|String:ESTR|String:YIELD|Double:1|" & _
            "Double:5000000|String:007", CellsText(DeltaSheet, LAYOUT_FIRST_DATA_ROW, 8)
        CheckSame "commit: delta row 2", "String:K2|String:CSR_NS|Double:1|String:ITALY|String:BOND|Double:0.5|" & _
            "Double:-1250.5|String:'quoted", Replace(CellsText(DeltaSheet, LAYOUT_FIRST_DATA_ROW + 1, 8), ",", ".")
        CheckSame "commit: delta row 3", "String:K3|String:EQ|Double:8|String:BANK_A|String:SPOT|Empty:|" & _
            "Double:2000|String:TRUE", CellsText(DeltaSheet, LAYOUT_FIRST_DATA_ROW + 2, 8)
        CheckSame "commit: delta row 4 cleared", "Empty:|Empty:|Empty:|Empty:|Empty:|Empty:|Empty:|Empty:", _
            CellsText(DeltaSheet, LAYOUT_FIRST_DATA_ROW + 3, 8)
    'A bucket number over a cell of the text format: that cell takes the General format
        CheckSame "commit: bucket formats", TEXT_FORMAT & "|General|General", BucketFormats()
        HasFormula = DeltaSheet.Range(TableCell(DeltaSheet, LAYOUT_FIRST_DATA_ROW, 1), _
            TableCell(DeltaSheet, LAYOUT_FIRST_DATA_ROW + 50, 8)).HasFormula
        If IsNull(HasFormula) Then HasFormula = "mixed"
        CheckSame "commit: no formula", "Boolean:False", TypeName(HasFormula) & ":" & CStr(HasFormula)
        CheckTrue "commit: number format kept", TableCell(DeltaSheet, LAYOUT_FIRST_DATA_ROW, 7).NumberFormat = _
            TableCell(DeltaSheet, LAYOUT_FIRST_DATA_ROW + 10, 7).NumberFormat
        CheckSame "commit: flag", "TRUE", UCase$(CStr(TableCell(GetSheet(SH_IN_CURV), LAYOUT_FIRST_DATA_ROW, 8).Text))
        CheckSame "commit: rrao row 2", "String:R2|String:OTHER|Double:2500.5|String:1/2", _
            Replace(CellsText(GetSheet(SH_IN_RRAO), LAYOUT_FIRST_DATA_ROW + 1, 4), ",", ".")
    'The statuses, and no second commit without a new validation
        CheckSame "commit: delta status", STAGING_COMMITTED, StagingStatus("Delta")
        CheckSame "commit: curvature status", STAGING_COMMITTED, StagingStatus("Curvature")
        CheckSame "commit: rrao status", STAGING_COMMITTED, StagingStatus(KIND_RRAO)
        CheckSame "commit: vega status", STAGING_EMPTY, StagingStatus("Vega")
        CheckSame "commit: delta refreshed", STAGING_COMMITTED, RefreshStagingStatus("Delta")
        CheckSame "commit: second commit", NO_VALIDATION, CommitStaging_Silent()
    'The outputs are cleared, and Log says what was committed
        CheckTrue "commit: results note", SheetHolds(SH_RESULTS, RESULTS_NOTE)
        CheckCommitLog "commit", "IMPORT-COMMIT-FINISHED", "INFO", COMMITTED_OUTCOME & "; the outputs were cleared"
    'The committed rows run
        RunFRTB_Silent
        CheckSame "commit: run", "OK", LastRunStatus()
    'A committed row edited: the sheet reads EDITED
        Set RraoSheet = GetSheet(SH_IMP_RRAO)
        TableCell(RraoSheet, FIRST_ROW, 4).Value = "1001"
        CheckSame "commit: edited", STAGING_EDITED, RefreshStagingStatus(KIND_RRAO)

'-------------------------------------------------------------------------------
' MORE ROWS THAN THE TEMPLATE FORMATS
'-------------------------------------------------------------------------------
    'Commit RRAO rows past the formatted rows of In_RRAO
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        FileText = HEADER_RRAO & vbLf
        For RowIndex = 1 To LONG_COUNT
            FileText = FileText & "L" & RowIndex & ";EXOTIC;" & RowIndex & ";" & vbLf
        Next RowIndex
        WriteFile FileText, vbNullString
        CheckSame "long: staged", "RESULT=LOADED; records=" & LONG_COUNT & "; findings=0", _
            ImportCsv_Silent(KIND_RRAO, TestFilePath())
        Outcome = ValidateStaging_Silent()
        CheckTrue "long: validated " & Outcome, Left$(Outcome, Len("RESULT=VALID;")) = "RESULT=VALID;"
        CheckSame "long: outcome", "RESULT=COMMITTED; delta=0; vega=0; curvature=0; drc=0; drc_sec=0; rrao=" & LONG_COUNT, _
            CommitStaging_Silent()
        Set RraoSheet = GetSheet(SH_IN_RRAO)
        CheckSame "long: last row", "String:L" & LONG_COUNT & "|String:EXOTIC|Double:" & LONG_COUNT & "|Empty:", _
            CellsText(RraoSheet, LAYOUT_FIRST_DATA_ROW + LONG_COUNT - 1, 4)
        CheckSame "long: fill", CStr(COLOR_INPUT_CELL), _
            CStr(TableCell(RraoSheet, LAYOUT_FIRST_DATA_ROW + LONG_COUNT - 1, 3).Interior.Color)
        CheckSame "long: number format", CStr(TableCell(RraoSheet, LAYOUT_FIRST_DATA_ROW, 3).NumberFormat), _
            CStr(TableCell(RraoSheet, LAYOUT_FIRST_DATA_ROW + LONG_COUNT - 1, 3).NumberFormat)
        CheckTrue "long: unlocked", Not TableCell(RraoSheet, LAYOUT_FIRST_DATA_ROW + LONG_COUNT - 1, 3).Locked

'-------------------------------------------------------------------------------
' A ROLLBACK THAT FAILS
'-------------------------------------------------------------------------------
    'The write-back fails too: the outcome says so, and the outputs are cleared
        Outcome = ValidateStaging_Silent()
        CheckTrue "rollback fault: validated " & Outcome, Left$(Outcome, Len("RESULT=VALID;")) = "RESULT=VALID;"
        FailNextCommit "rollback"
        CheckSame "rollback fault: outcome", "RESULT=FAILED; error=A test asked this commit to fail after its first write; " & _
            "rollback=FAILED: " & SH_IN_RRAO & ": A test asked this write-back to fail", CommitStaging_Silent()
        CheckTrue "rollback fault: results note", SheetHolds(SH_RESULTS, RESULTS_NOTE)
        CheckSame "rollback fault: rrao status", STAGING_VALID, StagingStatus(KIND_RRAO)

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
    'Write the sample back and empty every staging sheet
        LoadSampleData
        For KindIndex = 1 To 6
            CheckSame "clean up: " & SheetNames(KindIndex - 1), Before(KindIndex), InputSnapshot(CStr(SheetNames(KindIndex - 1)))
        Next KindIndex
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        CheckSame "commit: emptied", STAGING_EMPTY, StagingStatus(KIND_RRAO)
    'Release the object references
        Set DeltaSheet = Nothing
        Set RraoSheet = Nothing

End Sub

Private Sub CheckCommitLog( _
    ByVal stepName As String, _
    ByVal code As String, _
    ByVal level As String, _
    ByVal messageStart As String)
'
'-------------------------------------------------------------------------------
'                        CHECK A LINE OF LOG OF A COMMIT
'-------------------------------------------------------------------------------
' PURPOSE
'   Finds the first line of Log with a code and checks its level, its source and the
'   start of its message.
'
' WHY THIS EXISTS
'   A commit writes its outcome to Log (#528).
'
' INPUTS
'   stepName
'     Name of the step, for the message of a difference
'
'   code, level
'     Code and level of the line
'
'   messageStart
'     Start of its message
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Looks at the first lines of Log below the header.
'
' ERROR POLICY
'   Raises at the first difference.
'
' DEPENDENCIES
'   CheckSame, CheckTrue; GetSheet, TableCell (CORE_Sheet).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.CheckCommitLog"
    Const MAX_LINES             As Long = 20        'Lines of Log looked at

    Dim LogSheet                As Object       'Log
    Dim SheetRow                As Long         'Row of the line
    Dim Found                   As Boolean      'True once the line is found

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Find the first line with the code
        Set LogSheet = GetSheet(SH_LOG)
        For SheetRow = LAYOUT_HEADER_ROW + 1 To LAYOUT_HEADER_ROW + MAX_LINES
            If CStr(TableCell(LogSheet, SheetRow, 6).Value) = code Then
                Found = True
                Exit For
            End If
        Next SheetRow
        CheckTrue stepName & ": " & code & " found", Found
    'Level, source and message
        CheckSame stepName & ": level", level, CStr(TableCell(LogSheet, SheetRow, 1).Value)
        CheckSame stepName & ": source", "CommitStaging", CStr(TableCell(LogSheet, SheetRow, 2).Value)
        CheckSame stepName & ": message", messageStart, Left$(CStr(TableCell(LogSheet, SheetRow, 3).Value), Len(messageStart))
    'Release the object reference
        Set LogSheet = Nothing

End Sub

Private Function InputSnapshot(ByVal sheetName As String) As String

'
'-------------------------------------------------------------------------------
'                          AN INPUT SHEET AS ONE TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the cells of the input columns of an input sheet, from the first data row
'   past the formatted rows, as one text: the type and the text of each value, and each
'   formula.
'
' WHY THIS EXISTS
'   A failed commit must leave every input sheet as it was, and a commit the sheets it
'   does not replace (#528).
'
' INPUTS
'   sheetName
'     Input sheet
'
' RETURNS
'   One line per row, the cells separated by "|".
'
' BEHAVIOR
'   Reads the values and the formulas of a fixed block in one call each.
'
' ERROR POLICY
'   An error of the sheet propagates.
'
' DEPENDENCIES
'   GetSheet, TableCell (CORE_Sheet).
'
' NOTES
'   Twelve columns cover the widest input sheet.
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
    Const PROC_NAME             As String = "TEST_Staging.InputSnapshot"
    Const SNAPSHOT_ROWS         As Long = 220       'Rows read: past the formatted rows
    Const SNAPSHOT_COLUMNS      As Long = 12        'Columns read

    Dim InputSheet              As Object       'The sheet
    Dim Values                  As Variant      'Values of the block
    Dim Formulas                As Variant      'Formulas of the block
    Dim RowIndex                As Long         'Row being read
    Dim ColumnIndex             As Long         'Column being read
    Dim Lines                   As String       'The text so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Each cell as its type, its text and its formula
        Set InputSheet = GetSheet(sheetName)
        With InputSheet.Range(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW, 1), _
            TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + SNAPSHOT_ROWS - 1, SNAPSHOT_COLUMNS))
            Values = .Value
            Formulas = .Formula
        End With
        For RowIndex = 1 To SNAPSHOT_ROWS
            For ColumnIndex = 1 To SNAPSHOT_COLUMNS
                Lines = Lines & TypeName(Values(RowIndex, ColumnIndex)) & ":" & CStr(Values(RowIndex, ColumnIndex)) & _
                    "=" & CStr(Formulas(RowIndex, ColumnIndex)) & "|"
            Next ColumnIndex
            Lines = Lines & vbLf
        Next RowIndex
        InputSnapshot = Lines
    'Release the object reference
        Set InputSheet = Nothing

End Function

Private Function CellsText(ByVal ws As Object, ByVal sheetRow As Long, ByVal columnCount As Long) As String

'
'-------------------------------------------------------------------------------
'                      A ROW OF AN INPUT SHEET AS ONE TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the type and the text of each cell of a row, separated by "|".
'
' WHY THIS EXISTS
'   The commit writes each value as a person types it (#528): the type is checked with
'   the value.
'
' INPUTS
'   ws
'     The sheet
'
'   sheetRow
'     Row of the sheet
'
'   columnCount
'     Columns read, from the first column of the table
'
' RETURNS
'   Such as "String:K1|Double:1|Empty:".
'
' BEHAVIOR
'   Reads each cell.
'
' ERROR POLICY
'   An error of the sheet propagates.
'
' DEPENDENCIES
'   TableCell (CORE_Sheet).
'
' NOTES
'   A number is written as CStr writes it; the caller replaces a decimal comma.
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
    Const PROC_NAME             As String = "TEST_Staging.CellsText"

    Dim ColumnIndex             As Long         'Column being read
    Dim Value                   As Variant      'Its value
    Dim Text                    As String       'The text so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Each cell as its type and its text
        For ColumnIndex = 1 To columnCount
            Value = TableCell(ws, sheetRow, ColumnIndex).Value
            If ColumnIndex > 1 Then Text = Text & "|"
            Text = Text & TypeName(Value) & ":" & CStr(Value)
        Next ColumnIndex
        CellsText = Text

End Function

Private Function BucketFormats() As String

'
'-------------------------------------------------------------------------------
'                   THE FORMATS OF THREE BUCKETS OF IN_DELTA
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number formats of the buckets of the first, the second and the
'   eleventh row of In_Delta, separated by "|".
'
' WHY THIS EXISTS
'   The sample writes a currency bucket in a cell of the text format, and Excel keeps a
'   number written there as a text: a commit gives such a cell the General format when
'   it takes a number, and a rollback puts the format back (#528).
'
' INPUTS
'   None
'
' RETURNS
'   Such as "@|@|General".
'
' BEHAVIOR
'   Reads three cells.
'
' ERROR POLICY
'   An error of the sheet propagates.
'
' DEPENDENCIES
'   GetSheet, TableCell (CORE_Sheet).
'
' NOTES
'   The sample writes its first ten buckets, currencies, in the text format and its
'   eleventh, a number, in the General format.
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
    Const PROC_NAME             As String = "TEST_Staging.BucketFormats"
    Const BUCKET_COLUMN         As Long = 3         'Bucket of In_Delta

    Dim InputSheet              As Object       'In_Delta

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'The formats of the buckets of three rows
        Set InputSheet = GetSheet(SH_IN_DELTA)
        BucketFormats = CStr(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW, BUCKET_COLUMN).NumberFormat) & "|" & _
            CStr(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + 1, BUCKET_COLUMN).NumberFormat) & "|" & _
            CStr(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + 10, BUCKET_COLUMN).NumberFormat)
    'Release the object reference
        Set InputSheet = Nothing

End Function

Private Function SheetHolds(ByVal sheetName As String, ByVal text As String) As Boolean

'
'-------------------------------------------------------------------------------
'                       TELL WHETHER A SHEET SHOWS A TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a cell of the first rows of a sheet holds the text.
'
' WHY THIS EXISTS
'   A commit leaves a note on Results (#528).
'
' INPUTS
'   sheetName
'     The sheet
'
'   text
'     The text, compared with case
'
' RETURNS
'   True when a cell holds it.
'
' BEHAVIOR
'   Reads a fixed block of the first rows in one call.
'
' ERROR POLICY
'   An error of the sheet propagates.
'
' DEPENDENCIES
'   GetSheet (CORE_Sheet).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "TEST_Staging.SheetHolds"
    Const LOOKED_ROWS           As Long = 30        'Rows looked at
    Const LOOKED_COLUMNS        As Long = 12        'Columns looked at

    Dim Values                  As Variant      'Values of the block
    Dim RowIndex                As Long         'Row being looked at
    Dim ColumnIndex             As Long         'Column being looked at

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look at each cell
        With GetSheet(sheetName)
            Values = .Range(.Cells(1, 1), .Cells(LOOKED_ROWS, LOOKED_COLUMNS)).Value
        End With
        For RowIndex = 1 To LOOKED_ROWS
            For ColumnIndex = 1 To LOOKED_COLUMNS
                If VarType(Values(RowIndex, ColumnIndex)) = vbString Then
                    If StrComp(Values(RowIndex, ColumnIndex), text, BINARY_COMPARE) = 0 Then
                        SheetHolds = True
                        Exit Function
                    End If
                End If
            Next ColumnIndex
        Next RowIndex

End Function
