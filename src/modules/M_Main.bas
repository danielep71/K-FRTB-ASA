Attribute VB_Name = "M_Main"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_Main
'-------------------------------------------------------------------------------
' PURPOSE
'   Provides the macros behind the sheet buttons, runs the calculation with
'   Excel prepared for
'   speed, puts Excel back as it was and reports the
'   outcome to the user.
'
' WHY THIS EXISTS
'   The sheet buttons and the ribbon need entry points that run the engines in
'   the right
'   order, with the Excel settings and the sheet protection handled in one
'   place.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   RunFRTB calculates SBM, DRC and RRAO and rewrites every output sheet;
'   RunFRTB_Silent does
'   the same without dialogs, for automation and tests; ClearOutputs empties
'   every output sheet
'   and the log, keeping their headers and a note, as in a new workbook;
'   LastRunStatus returns OK
'   or the error of the last run; OutSummaryValue returns a value of
'   Out_Summary by item name. Every button macro first shows the clicked
'   shape pressed for an instant (PressFeedback, #436), and a message box at
'   the end of an operation opens after the macro has returned
'   (ShowMessageLater), so that the button behind it is drawn back in its
'   place.
'
' ERROR POLICY
'   A run error is logged, stored in LastRunStatus, noted on Results and shown
'   in a message
'   box by RunFRTB; RunFRTB_Silent never shows a dialog. Every run first clears
'   the output
'   sheets, and a failed run clears them again, so it leaves neither earlier
'   nor partial
'   capital behind. A parameter that is blank or not a number is a run error.
'   Errors in the
'   input rows are not VBA errors: they are listed on the Log sheet.
'
' DEPENDENCIES
'   CORE_Params, CORE_SBM, CORE_DRC, CORE_RRAO and CORE_Total for the
'   calculation; CORE_Sheet, CORE_Util and
'   CORE_Config for sheets, layout, palette and the log, CORE_Input to read the
'   input rows for a calculation module and CORE_Output to write the log and
'   the output sheets; M_Setup for the
'   navigation toggle of
'   the ribbon (SetNavigationVisible) and for the commands on the input sheets
'   (LoadSampleData, ClearInputData, ClearTestActuals); CORE_CsvReader to read a
'   CSV input file; CORE_Staging to stage it, to validate the staged rows, to
'   commit them and to empty the Import_ sheets.
'
' NOTES
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no
'   references beyond the defaults.
'
' PUBLIC SURFACE
'   RunFRTB, RunFRTB_Silent, ClearOutputs, LastRunStatus, OutSummaryValue.
'   ValidateInputs, ValidateInputs_Silent: read and validate the inputs without
'   calculating. LoadSampleDataAsked, ClearInputsAsked, ClearPortfolioDataAsked,
'   ResetParametersAsked: the four commands that overwrite or delete data, after a
'   confirmation. ClearInputs: empties the input sheets and the outputs without a
'   dialog. ClearPortfolioData: empties every place that holds data of the portfolio
'   (the input and Import_ sheets, the outputs, Log and the comparison on
'   Test_Expected) without a dialog (#599). ExportResults, ExportResultsTo: the outputs in a
'   new workbook. GoToSheet: activate a sheet.
'   ReadCsv_Silent: reads a CSV input file with CORE_CsvReader and returns the
'   outcome as one text, without a dialog.
'   ImportCsv_Silent: reads a CSV input file and stages it on the staging sheet of
'   its kind, without a dialog. ImportDeltaCsv, ImportVegaCsv, ImportCurvatureCsv,
'   ImportDrcCsv, ImportDrcSecCsv, ImportRraoCsv: the same after a file dialog, with a confirmation
'   before rows that changed are replaced; ImportCsvAsked: the same for a kind.
'   WriteCsvTemplate_Silent: writes the blank CSV template of a kind, without a
'   dialog. WriteCsvTemplateAsked: the same after a file dialog.
'   ValidateStaging_Silent: validates the staged rows of every kind against the format
'   of the file and the rules of the run, without a dialog. ValidateStaging: the same,
'   with a message.
'   CommitStaging_Silent: replaces the rows of the input sheets with the validated
'   staged rows, all or nothing, without a dialog. CommitStaging: the same, after a
'   confirmation.
'   ClearAllStaging: empties the six Import_ sheets without a dialog;
'   ClearAllStagingAsked: the same after a confirmation; ClearStagingSheet: empties
'   the Import_ sheet shown, after a confirmation (#671).
'   Ribbon_OnLoad, Ribbon_Run, Ribbon_Validate, Ribbon_Clear, Ribbon_LoadSample, Ribbon_ClearInputs,
'   Ribbon_ClearPortfolio, Ribbon_ResetParams, Ribbon_Export, Ribbon_Test, Ribbon_IsIdle,
'   Ribbon_ToggleNav, Ribbon_GoTo, Ribbon_ImportCsv, Ribbon_ValidateStaging, Ribbon_CommitImport,
'   Ribbon_ClearImport, Ribbon_CanValidateStaging, Ribbon_CanCommit, Ribbon_Template, Ribbon_NavShown,
'   Ribbon_HasRegressionTest: the callbacks of the FRTB-ASA ribbon tab (src/ribbon/customUI14.xml,
'   docs/ribbon.md). Each calls one procedure and holds no logic.
'   RegressionTestAvailable: True when the workbook has the regression test, False in a
'   production workbook, which has no test modules (#597). RegressionTestCommand: runs
'   the regression test, or says that it is in the development workbook only.
'   ToggleNavigationBar: what the two triangles in B1 of every sheet run.
'   PressFeedback: the pressed look of the clicked button, the first statement
'   of every button macro. PressShape, ReleaseShape: press and release one
'   shape, public so that a test can look at a pressed shape. SetSilentMode,
'   SilentMode: the silent mode in which a button macro opens no message box
'   and shows no pressed look, for the tests that run a button as a click
'   runs it. ShowMessageLater, ShowPendingMessage: the message box at the end
'   of an operation, opened once the button macro has returned. Auto_Close,
'   private, cancels that message when the workbook is closed before it opens.
'   OutputsState: whether the outputs still match the inputs, settings and parameters
'   (CURRENT, OUT OF DATE or NONE, #596). RefreshOutputsState: the same, shown on
'   Results and Out_Summary. OutputSheetShown: what Workbook_SheetActivate of the
'   workbook module runs, a check of the state when a sheet that shows it is shown.
'   WorkbookOpened, WorkbookSaving, WorkbookSaved: what Workbook_Open,
'   Workbook_BeforeSave and Workbook_AfterSave of the workbook module run: open on
'   Cover, and show its notice about disabled macros in every saved file only (#611).
'
' STATE OWNERSHIP
'   Each run captures the screen updating and calculation mode, changes them
'   for the run
'   and restores the captured values on success and failure. The module owns
'   the status of
'   the last run (mLastStatus), whether a run is busy (mBusy) and the ribbon
'   object that the
'   busy state invalidates (mRibbon). It also owns the silent mode (mSilent),
'   the one shape pressed at a time with its place and fill (mPressedShape,
'   mPressedLeft, mPressedTop, mPressedFill) and the message waiting to be
'   shown with the time it is scheduled for (mPendingText, mPendingStyle,
'   mMessageAt).
'
' KNOWN DEVIATION
'   The sheet buttons call this module directly; there is no separate UI layer
'   yet.
'
' UPDATED
'   2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const XL_CALCULATION_MANUAL As Long = -4135     'xlCalculationManual
    Private Const MSO_GROUP             As Long = 6         'msoGroup, the Type of a group of shapes
    Private Const PRESS_OFFSET_POINTS   As Double = 1.5     'How far a pressed button moves: 2 px at 96 dpi
    Private Const PRESS_HOLD_SECONDS    As Double = 0.12    'How long a button stays pressed
    Private Const PRESS_REDRAW_SECONDS  As Double = 0.08    'Wait after the release, so the button is drawn back
    Private Const MESSAGE_DELAY_SECONDS As Double = 0.25    'Idle time before the end message: Excel draws the button back
    Private Const SECONDS_PER_DAY       As Double = 86400   'Seconds in a day, for a time of Application.OnTime
    Private Const BINARY_COMPARE        As Long = 0         'vbBinaryCompare: the outcome texts match exactly

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mLastStatus     As String   'OK or the error of the last run
    Private mLastValidation As String   'OK or the error of the last validation of the inputs
    Private mLastExport     As String   'OK or the error of the last export of the results
    Private mBusy           As Boolean  'True while a run is in progress; the ribbon disables its commands
    Private mRibbon         As Object   'IRibbonUI of the FRTB-ASA tab, set by Ribbon_OnLoad
    Private mSilent         As Boolean  'True: the button macros open no message box and press nothing
    Private mPressedShape   As Object   'The shape shown pressed, or Nothing
    Private mPressedLeft    As Double   'Left of the pressed shape before the press
    Private mPressedTop     As Double   'Top of the pressed shape before the press
    Private mPressedFill    As Long     'Fill color of the pressed shape before the press
    Private mPendingText    As String   'Message to show once the button macro has returned
    Private mPendingStyle   As Long     'Buttons and icon of that message
    Private mMessageAt      As Date     'When Application.OnTime runs ShowPendingMessage, or 0
    Private mPressing       As Boolean  'True while a button is shown pressed; a second click then does nothing


'
'-------------------------------------------------------------------------------
'
'                                 BUTTON MACROS
'
'-------------------------------------------------------------------------------
'

Public Sub RunFRTB()

'
'-------------------------------------------------------------------------------
'                              RUN THE CALCULATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the whole calculation from the Run button and reports the outcome in a
'   message box once the macro has returned.
'
' WHY THIS EXISTS
'   The button needs one entry point that runs, then tells the person what
'   happened.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the clicked button pressed (PressFeedback) and does nothing more
'   while another click or a run holds the workbook (ButtonBlocked); then runs
'   ExecuteRun. On success the message names the total capital, the error and warning counts
'   and the Results and Log sheets; when the loaders rejected input rows it opens with the
'   warning of incomplete results and shows the exclamation icon (#640). On failure it shows
'   the error of the run.
'   ShowMessageLater opens it after the macro has returned, and not at all in
'   silent mode.
'
' ERROR POLICY
'   Does not raise: a run error is stored in LastRunStatus and shown in a
'   message box.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ExecuteRun, ShowMessageLater, OutSummaryValue,
'   LogErrorCount, LogWarningCount, RejectedRowCount; INCOMPLETE_LEAD, INCOMPLETE_TAIL
'   (CORE_Config).
'
' NOTES
'   A message box opened in the macro that moved the button leaves the button
'   drawn pressed while the box is open, whatever redraw is asked for before
'   it (#436).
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
    Const PROC_NAME             As String = "M_Main.RunFRTB"

    Dim Succeeded               As Boolean       'True when the run finished without error

'-------------------------------------------------------------------------------
' RUN
'-------------------------------------------------------------------------------
    'Show the clicked button pressed for an instant
        PressFeedback
    'Do nothing while another click or a run holds the workbook
        If ButtonBlocked() Then Exit Sub
    'Run the calculation and report it once the macro has returned
        Succeeded = ExecuteRun()
        If Succeeded And RejectedRowCount() > 0 Then
            ShowMessageLater INCOMPLETE_LEAD & RejectedRowCount() & INCOMPLETE_TAIL & vbCrLf & vbCrLf & _
                "Calculation complete." & vbCrLf & _
                "Total capital: " & Format(OutSummaryValue("TOTAL"), "#,##0") & vbCrLf & _
                "Errors: " & LogErrorCount() & "   Warnings: " & LogWarningCount() & vbCrLf & _
                "See the Results and Log sheets.", vbExclamation
        ElseIf Succeeded Then
            ShowMessageLater "Calculation complete." & vbCrLf & _
                "Total capital: " & Format(OutSummaryValue("TOTAL"), "#,##0") & vbCrLf & _
                "Errors: " & LogErrorCount() & "   Warnings: " & LogWarningCount() & vbCrLf & _
                "See the Results and Log sheets.", vbInformation
        Else
            ShowMessageLater "Calculation failed: " & mLastStatus, vbCritical
        End If

End Sub

Public Sub RunFRTB_Silent()

'
'-------------------------------------------------------------------------------
'                              RUN WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the calculation without any dialog.
'
' WHY THIS EXISTS
'   Automation and the tests run the calculation and read the outcome with
'   LastRunStatus.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing. The outcome is read with LastRunStatus.
'
' BEHAVIOR
'   Runs ExecuteRun and ignores its result.
'
' ERROR POLICY
'   Does not raise and shows no dialog.
'
' DEPENDENCIES
'   ExecuteRun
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
' RUN
'-------------------------------------------------------------------------------
    'Run the calculation and keep the status for LastRunStatus
        ExecuteRun

End Sub

Private Sub SetBusy(ByVal busy As Boolean)

'
'-------------------------------------------------------------------------------
'                           MARK THE RUN BUSY OR IDLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Marks a run as busy or idle and has the ribbon read its enabled states
'   again.
'
' INPUTS
'   busy
'     True while a run is in progress
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   The ribbon refresh ignores errors (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' UPDATE STATE
'-------------------------------------------------------------------------------
    'Store the state and refresh the ribbon, ignoring errors
        mBusy = busy
        On Error Resume Next
        If Not mRibbon Is Nothing Then mRibbon.Invalidate
        On Error GoTo 0

End Sub

Public Function LastRunStatus() As String

'
'-------------------------------------------------------------------------------
'                          RETURN THE LAST RUN STATUS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns OK or the error of the last run.
'
' WHY THIS EXISTS
'   Callers and tests read the outcome of a run without a dialog.
'
' INPUTS
'   None
'
' RETURNS
'   The status text: OK, or Error followed by the number and description.
'
' BEHAVIOR
'   Returns the module's status.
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
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the status of the last run
        LastRunStatus = mLastStatus

End Function

Public Sub ClearOutputs()

'
'-------------------------------------------------------------------------------
'                            CLEAR THE OUTPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties every output sheet and the log, keeping their headers and a note,
'   as in a new workbook.
'
' WHY THIS EXISTS
'   The Clear outputs buttons and the ribbon command run it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the clicked button pressed (PressFeedback) and does nothing more
'   while another click or a run holds the workbook (ButtonBlocked); then
'   empties the outputs through ExecuteClear.
'
' ERROR POLICY
'   Raises the error ExecuteClear held back, if any.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ExecuteClear.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearOutputs"

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Show the clicked button pressed for an instant
        PressFeedback
    'Do nothing while another click or a run holds the workbook
        If ButtonBlocked() Then Exit Sub
    'Empty the output sheets and the Log
        ExecuteClear

End Sub

Private Sub ExecuteClear()

'
'-------------------------------------------------------------------------------
'                            EMPTY THE OUTPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties every output sheet and the log, keeping their headers and a note,
'   as in a new workbook.
'
' WHY THIS EXISTS
'   The Clear outputs command and every run start from empty output sheets, so
'   a failed run leaves no
'   earlier or partial capital behind. The run calls this procedure, not the
'   button macro, so that it does not show its button pressed a second time.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window, clears the Results and Out_* sheets, then the Log,
'   restores the protection and
'   raises the error it met, if any.
'
' ERROR POLICY
'   Errors while clearing are held back until the write window is closed, then
'   raised again with their
'   number, source and description.
'
' DEPENDENCIES
'   BeginWrite, EndWrite, ClearTableArea, GetSheet, SheetExists,
'   WriteOutputPlaceholder (CORE_Sheet).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ExecuteClear"

    Dim ErrorNumber             As Long          'Error number held back
    Dim ErrorSource             As String        'Error source held back
    Dim ErrorDescription        As String        'Error description held back

'-------------------------------------------------------------------------------
' OPEN THE WRITE WINDOW
'-------------------------------------------------------------------------------
    'Allow writes to the protected sheets
        BeginWrite

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Clear the result sheets and the Log, holding any error back
        On Error Resume Next
        ClearResultSheets "No results yet: press Run FRTB-ASA.", False
        If Err.Number = 0 And SheetExists(SH_LOG) Then
            ClearTableArea GetSheet(SH_LOG)
            WriteOutputPlaceholder GetSheet(SH_LOG)
        End If
    'Keep the error that was met
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description

'-------------------------------------------------------------------------------
' CLOSE THE WRITE WINDOW
'-------------------------------------------------------------------------------
    'Close the write window and raise a held-back error
        On Error GoTo 0
        EndWrite
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource

End Sub

Private Sub ClearResultSheets(ByVal resultsNote As String, ByVal isAlert As Boolean)

'
'-------------------------------------------------------------------------------
'                            CLEAR THE RESULT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Results and the Out_* sheets, but not the Log, to their empty
'   state: headers and a note.
'
' WHY THIS EXISTS
'   A failed run drops the rows it wrote, and the Clear outputs command starts
'   from empty sheets.
'
' INPUTS
'   resultsNote
'     Note shown on Results
'
'   isAlert
'     True to show the note as an alert
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each of Out_RiskClass, Out_Buckets, Out_DRC, Out_Summary and Results
'   that exists, clears the table
'   area and writes the placeholder; Results gets resultsNote. Then drops the
'   fingerprint of the last run and shows the outputs as NONE (#596).
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   SheetExists, GetSheet, ClearTableArea, WriteOutputPlaceholder (CORE_Sheet);
'   WriteRunFingerprint, WriteOutputsState (CORE_Output).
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
    Const PROC_NAME             As String = "M_Main.ClearResultSheets"

    Dim SheetNames              As Variant       'Names of the sheets to clear
    Dim SheetIndex              As Long          'Name being read
    Dim TargetSheet             As Object        'Sheet being cleared

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Clear each output sheet that exists and write its placeholder
        SheetNames = Array(SH_OUT_CLASS, SH_OUT_BUCKETS, SH_OUT_DRC, SH_OUT_DRC_SEC, SH_OUT_SUMMARY, SH_RESULTS)
        For SheetIndex = LBound(SheetNames) To UBound(SheetNames)
            If SheetExists(CStr(SheetNames(SheetIndex))) Then
                Set TargetSheet = GetSheet(CStr(SheetNames(SheetIndex)))
                ClearTableArea TargetSheet
                If TargetSheet.Name = SH_RESULTS Then
                    WriteOutputPlaceholder TargetSheet, resultsNote, isAlert
                Else
                    WriteOutputPlaceholder TargetSheet
                End If
            End If
        Next SheetIndex
    'No result: drop the fingerprint of the last run and show NONE (#596)
        If SheetExists(SH_RESULTS) Then WriteRunFingerprint vbNullString
        WriteOutputsState OUTPUTS_NONE
    'Release the object reference
        Set TargetSheet = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                            RIBBON CALLBACKS (#353)
'
'-------------------------------------------------------------------------------
'

Public Sub Ribbon_OnLoad(ByVal ribbon As Object)

'
'-------------------------------------------------------------------------------
'                            KEEP THE RIBBON OBJECT
'-------------------------------------------------------------------------------
' PURPOSE
'   Keeps the ribbon object so that the module can refresh it.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the ribbon object.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        Set mRibbon = ribbon

End Sub

Public Sub Ribbon_Run(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                                  RIBBON: RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Run command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control
'     The ribbon control
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls RunFRTB.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        RunFRTB

End Sub

Public Sub Ribbon_Clear(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                             RIBBON: CLEAR OUTPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Clear outputs command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ClearOutputs.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ClearOutputs

End Sub

Public Sub Ribbon_Test(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                             RIBBON: RUN THE TEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Test command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs RegressionTestCommand.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        RegressionTestCommand

End Sub

Public Sub Ribbon_HasRegressionTest(ByVal control As Object, ByRef returnedVal As Variant)

'
'-------------------------------------------------------------------------------
'                     RIBBON: VISIBILITY OF THE TEST GROUP
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback that shows the Test group only in a workbook with the regression
'   test.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing. The value goes back through returnedVal.
'
' BEHAVIOR
'   Returns RegressionTestAvailable.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Return the state
        returnedVal = RegressionTestAvailable()

End Sub

Public Function RegressionTestAvailable() As Boolean

'
'-------------------------------------------------------------------------------
'                   TELL WHETHER THE REGRESSION TEST IS HERE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the workbook has the regression test of TEST_Regression.
'
' WHY THIS EXISTS
'   A production workbook has no test modules (tools/Build-Workbook.ps1 -Production):
'   its build adds no Run regression test button, its ribbon hides the Test group, and
'   the command says why instead of raising a Visual Basic error (#597).
'
' INPUTS
'   None
'
' RETURNS
'   True when TEST_Regression.Test_RegressionProbe runs, otherwise False.
'
' BEHAVIOR
'   Runs the probe of TEST_Regression, which does nothing, through Application.Run, by
'   its name in this workbook, so that another open workbook cannot answer for it.
'
' ERROR POLICY
'   The error of a missing macro is the answer False and is cleared.
'
' DEPENDENCIES
'   TEST_Regression.Test_RegressionProbe, when the test modules are present.
'
' NOTES
'   Application.Run, and not a direct call, so that the module compiles without the
'   test modules.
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
    Const PROC_NAME             As String = "M_Main.RegressionTestAvailable"

'-------------------------------------------------------------------------------
' PROBE
'-------------------------------------------------------------------------------
    'Run the probe of this workbook; a missing macro raises an error
        On Error Resume Next
        Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Test_RegressionProbe"
        RegressionTestAvailable = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0

End Function

Public Sub RegressionTestCommand()

'
'-------------------------------------------------------------------------------
'                        RUN THE REGRESSION TEST COMMAND
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the regression test, or says that this workbook does not have it.
'
' WHY THIS EXISTS
'   The command of the ribbon reaches it in every workbook, and a production workbook
'   has no Test_RunRegression: calling it there raised a Visual Basic error (#597).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   With the regression test, runs Test_RunRegression of this workbook through
'   Application.Run.
'   Without it, shows a message that the regression test is in the development
'   workbook and that Test_Expected holds the expected values to compare by eye, and
'   writes nothing.
'
' ERROR POLICY
'   None: Test_RunRegression handles its own errors.
'
' DEPENDENCIES
'   RegressionTestAvailable, ShowMessageLater.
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
    Const PROC_NAME             As String = "M_Main.RegressionTestCommand"

'-------------------------------------------------------------------------------
' RUN OR EXPLAIN
'-------------------------------------------------------------------------------
    'Run the test where the workbook has it
        If RegressionTestAvailable() Then
            Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Test_RunRegression"
            Exit Sub
        End If
    'Explain why a production workbook does not run it
        ShowMessageLater "This workbook has no regression test: it is a production workbook, " & _
            "without the test modules. The regression test is in the development workbook." & vbCrLf & vbCrLf & _
            "To check a run here, compare the outputs with the expected values on " & SH_TEST & ".", vbInformation

End Sub

Public Sub Ribbon_IsIdle(ByVal control As Object, ByRef returnedVal As Variant)

'
'-------------------------------------------------------------------------------
'                             RIBBON: ENABLED STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback that enables a command only when no run is in progress.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing. The value goes back through returnedVal.
'
' BEHAVIOR
'   Returns True when no run is busy.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        returnedVal = Not mBusy

End Sub

Public Sub Ribbon_ToggleNav(ByVal control As Object, ByVal pressed As Boolean)

'
'-------------------------------------------------------------------------------
'                       RIBBON: TOGGLE THE NAVIGATION BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the navigation bar toggle.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows or hides the navigation bar.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        SetNavigationVisible pressed

End Sub

Public Sub Ribbon_NavShown(ByVal control As Object, ByRef returnedVal As Variant)

'
'-------------------------------------------------------------------------------
'                         RIBBON: NAVIGATION BAR STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback that reports whether the navigation bar is shown.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing. The value goes back through returnedVal.
'
' BEHAVIOR
'   Returns the navigation bar state.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        returnedVal = NavigationVisible()

End Sub

Public Sub Ribbon_Validate(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                            RIBBON: VALIDATE INPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Validate inputs command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ValidateInputs.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ValidateInputs

End Sub

Public Sub Ribbon_LoadSample(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                           RIBBON: LOAD SAMPLE DATA
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Load sample data command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls LoadSampleDataAsked.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        LoadSampleDataAsked

End Sub

Public Sub Ribbon_ClearInputs(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                             RIBBON: CLEAR INPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Clear inputs command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ClearInputsAsked.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ClearInputsAsked

End Sub

Public Sub Ribbon_ClearPortfolio(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                         RIBBON: CLEAR PORTFOLIO DATA
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Clear portfolio data command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ClearPortfolioDataAsked.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ClearPortfolioDataAsked

End Sub

Public Sub Ribbon_ResetParams(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                           RIBBON: RESET PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Reset parameters command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ResetParametersAsked.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ResetParametersAsked

End Sub

Public Sub Ribbon_Export(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                            RIBBON: EXPORT RESULTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Export results command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ExportResults.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ExportResults

End Sub

Public Sub Ribbon_GoTo(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                             RIBBON: GO TO A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Go to menu, one per sheet, command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls GoToSheet.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        GoToSheet control.Tag

End Sub

Public Sub Ribbon_ImportCsv(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                           RIBBON: IMPORT A CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the entries of the Import CSV menu.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ImportCsvAsked with the kind of the entry, its tag.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ImportCsvAsked control.Tag

End Sub

Public Sub Ribbon_ValidateStaging(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                           RIBBON: VALIDATE STAGING
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Validate staging command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ValidateStaging.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ValidateStaging

End Sub

Public Sub Ribbon_CommitImport(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                             RIBBON: COMMIT IMPORT
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Commit import command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls CommitStaging.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        CommitStaging

End Sub

Public Sub Ribbon_ClearImport(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                           RIBBON: CLEAR CSV IMPORT
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the Clear CSV import command.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ClearAllStagingAsked.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        ClearAllStagingAsked

End Sub

Public Sub Ribbon_CanValidateStaging(ByVal control As Object, ByRef returnedVal As Variant)

'
'-------------------------------------------------------------------------------
'                   RIBBON: CAN THE STAGED ROWS BE VALIDATED
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the enabled state of Validate staging.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Returns True while idle and some staging sheet holds rows (StagingCanValidate).
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        returnedVal = Not mBusy And StagingCanValidate()

End Sub

Public Sub Ribbon_CanCommit(ByVal control As Object, ByRef returnedVal As Variant)

'
'-------------------------------------------------------------------------------
'                   RIBBON: CAN THE STAGED ROWS BE COMMITTED
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the enabled state of Commit import.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Returns True while idle and the statuses say the validation holds (StagingCanCommit).
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        returnedVal = Not mBusy And StagingCanCommit()

End Sub

Public Sub Ribbon_Template(ByVal control As Object)

'
'-------------------------------------------------------------------------------
'                      RIBBON: WRITE A BLANK CSV TEMPLATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Ribbon callback of the entries of the CSV templates menu.
'
' WHY THIS EXISTS
'   The FRTB-ASA ribbon tab (src/ribbon/customUI14.xml, docs/ribbon.md) calls
'   this procedure by name; it holds no logic.
'
' INPUTS
'   control, ribbon, returnedVal and pressed are the arguments the ribbon
'   passes.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls WriteCsvTemplateAsked with the kind of the entry, its tag.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   See the module header.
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
' CALLBACK
'-------------------------------------------------------------------------------
    'Do what the command asks
        WriteCsvTemplateAsked control.Tag

End Sub

Public Sub ValidateInputs()

'
'-------------------------------------------------------------------------------
'                              VALIDATE THE INPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the input and parameter sheets as a run does, lists every rejected row on
'   Log and reports the counts in a message box, without calculating.
'
' WHY THIS EXISTS
'   A person can check a portfolio before a run, as the reference template's Validate
'   inputs command does (#346).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs ExecuteValidation and shows the error and warning counts, or the error that
'   stopped the validation, then shows the state of the outputs (RefreshOutputsState,
'   #596).
'
' ERROR POLICY
'   Does not raise: an error is logged and shown in a message box.
'
' DEPENDENCIES
'   ExecuteValidation, LogErrorCount, LogWarningCount, RefreshOutputsState, APP_NAME.
'
' NOTES
'   Results and the Out sheets are left as they are; only Log and the state of the
'   outputs are rewritten.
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
    Const PROC_NAME             As String = "M_Main.ValidateInputs"

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Validate the inputs and report the counts
        If ExecuteValidation() Then
            MsgBox "Validation complete; nothing was calculated." & vbCrLf & _
                "Errors: " & LogErrorCount() & "   Warnings: " & LogWarningCount() & vbCrLf & _
                "See the Log sheet.", vbInformation, APP_NAME
        Else
            MsgBox "Validation failed: " & mLastValidation, vbCritical, APP_NAME
        End If
    'Show whether the outputs still match the inputs (#596)
        RefreshOutputsState

End Sub

Public Sub ValidateInputs_Silent()

'
'-------------------------------------------------------------------------------
'                           VALIDATE WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the inputs without any dialog.
'
' WHY THIS EXISTS
'   Automation and the tests validate and read the counts from Log.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing. The findings are on Log.
'
' BEHAVIOR
'   Runs ExecuteValidation and ignores its result.
'
' ERROR POLICY
'   Does not raise and shows no dialog.
'
' DEPENDENCIES
'   ExecuteValidation
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Validate the inputs
        ExecuteValidation

End Sub

Private Function ExecuteValidation() As Boolean

'
'-------------------------------------------------------------------------------
'                             EXECUTE A VALIDATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads and validates every input row and the parameters, writing the findings to
'   Log, with Excel prepared as for a run.
'
' WHY THIS EXISTS
'   ValidateInputs and ValidateInputs_Silent share one validation, with one place that
'   restores the Excel settings and the protection.
'
' INPUTS
'   None
'
' RETURNS
'   True when the validation finished without error.
'
' BEHAVIOR
'   In order:
'     - marks the workbook busy and captures the screen updating and calculation
'       settings
'     - opens a write window and empties the log kept in memory
'     - loads the parameters and validates the rows of SBM, DRC and RRAO without
'       calculating (ValidateSBM on the rows of In_Delta, In_Vega and In_Curvature,
'       RunDRC with validateOnly on the rows of In_DRC, RunDrcSec with validateOnly
'       on the rows of In_DRC_SEC and RunRRAO on the rows of In_RRAO, all as
'       ReadInputRows returns them)
'     - logs the counts, or the error that stopped it, and writes the lines of the
'       log to the Log sheet (WriteLog), in both cases
'     - closes the write window, restores the settings and marks the workbook idle
'
' ERROR POLICY
'   Does not raise. The error is stored in mLastValidation and logged.
'
' DEPENDENCIES
'   SetBusy, CaptureSettings, RestoreSettings, BeginWrite, EndWrite, ResetLog,
'   LogMessage, WriteLog, LoadAllParameters, ValidateSBM, RunDRC, RunDrcSec,
'   ReadInputRows, RunRRAO.
'
' NOTES
'   RunRRAO only adds up its total, which the summary of the next run rewrites.
'
'   The findings stay in memory until WriteLog writes them (#475); an error of that
'   write is an error of the validation.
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
    Const PROC_NAME             As String = "M_Main.ExecuteValidation"

    Dim SavedScreen             As Boolean       'ScreenUpdating before the validation
    Dim SavedCalculation        As Long          'Calculation mode before the validation
    Dim Captured                As Boolean       'True once both were read
    Dim Opened                  As Boolean       'True once the write window is open
    Dim ErrorNumber             As Long          'Primary error; 0 for none
    Dim ErrorDescription        As String        'Description of the primary error
    Dim ParameterTables         As Variant       'Tables of Control and the P_* sheets
    Dim InputRows               As Variant       'Rows of In_DRC, In_DRC_SEC and In_RRAO, read for their calculation module
    Dim InputCount              As Long          'Number of those rows
    Dim DeltaRows               As Variant       'Rows of In_Delta
    Dim DeltaCount              As Long          'Number of those rows
    Dim VegaRows                As Variant       'Rows of In_Vega
    Dim VegaCount               As Long          'Number of those rows
    Dim CurvatureRows           As Variant       'Rows of In_Curvature, with the flag of each row resolved
    Dim CurvatureCount          As Long          'Number of those rows

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Mark the workbook busy and capture the Excel settings
        SetBusy True
        CaptureSettings SavedScreen, SavedCalculation, Captured
    'Open the write window; the sheets are protected (#349)
        BeginWrite
        Opened = True
    'Log the start, load the parameters and read the rows of the three engines
        ResetLog
        LogMessage "INFO", "ValidateInputs", APP_NAME & " " & APP_VERSION & " input validation started", _
            findingCode:="RUN-VALIDATION-STARTED"
        ParameterTables = ReadParameterTables(ParameterTableNames())
        LoadAllParameters ParameterTables
    'Report each parameter that differs from its delivered value (#534)
        CompareDeliveredParameters ParameterTables, ReadParameterTables(DeliveredTableNames())
        DeltaRows = ReadInputRows(SH_IN_DELTA, SBM_DELTA_COLUMNS, DeltaCount)
        VegaRows = ReadInputRows(SH_IN_VEGA, SBM_VEGA_COLUMNS, VegaCount)
        CurvatureRows = ReadInputRows(SH_IN_CURV, SBM_CURV_COLUMNS, CurvatureCount, SBM_CURV_FLAG_COLUMN)
        ValidateSBM DeltaRows, DeltaCount, VegaRows, VegaCount, CurvatureRows, CurvatureCount
        InputRows = ReadInputRows(SH_IN_DRC, DRC_INPUT_COLUMNS, InputCount)
        RunDRC InputRows, InputCount, True
        InputRows = ReadInputRows(SH_IN_DRC_SEC, DRC_SEC_INPUT_COLUMNS, InputCount)
        RunDrcSec InputRows, InputCount, True
        InputRows = ReadInputRows(SH_IN_RRAO, RRAO_INPUT_COLUMNS, InputCount)
        RunRRAO InputRows, InputCount
    'Log the counts
        LogMessage "INFO", "ValidateInputs", "Validated with " & LogErrorCount() & " error(s) and " & _
            LogWarningCount() & " warning(s); nothing was calculated", findingCode:="RUN-VALIDATION-FINISHED"
    'Write the lines of the log to the Log sheet
        WriteLog
        mLastValidation = "OK"

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
CleanUp:
    'Log an error, close the window, restore the settings and mark the workbook idle
        On Error Resume Next
        If ErrorNumber <> 0 Then
            mLastValidation = "Error " & ErrorNumber & ": " & ErrorDescription
            LogMessage "ERROR", "ValidateInputs", mLastValidation, findingCode:="RUN-VALIDATION-FAILED"
            WriteLog
        End If
        If Opened Then EndWrite
        If Captured Then RestoreSettings SavedScreen, SavedCalculation
        SetBusy False
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        ExecuteValidation = (ErrorNumber = 0)
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error and resume at the cleanup
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        Resume CleanUp

End Function

Public Sub LoadSampleDataAsked()

'
'-------------------------------------------------------------------------------
'                     LOAD SAMPLE DATA AFTER A CONFIRMATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the sample portfolio after the person confirms.
'
' WHY THIS EXISTS
'   The command overwrites what a person may have typed, so the ribbon asks first,
'   as the reference template does (#346).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for a confirmation and, when it is given, runs LoadSampleData and shows the
'   state of the outputs (RefreshOutputsState, #596).
'
' ERROR POLICY
'   Raises what LoadSampleData raises.
'
' DEPENDENCIES
'   LoadSampleData (M_Setup), RefreshOutputsState, APP_NAME.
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
    Const PROC_NAME             As String = "M_Main.LoadSampleDataAsked"

'-------------------------------------------------------------------------------
' ASK AND RUN
'-------------------------------------------------------------------------------
    'Ask first: vbOKCancel + vbExclamation, and 1 is vbOK
        If MsgBox("Load sample data replaces the rows of the six input sheets with the sample portfolio. Continue?", 49, APP_NAME) <> 1 Then Exit Sub
        LoadSampleData
    'Show that the outputs no longer match the inputs (#596)
        RefreshOutputsState

End Sub

Public Sub ClearInputs()

'
'-------------------------------------------------------------------------------
'                    EMPTY THE INPUT SHEETS AND THE OUTPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the data rows of the six input sheets and then the outputs, without a
'   dialog.
'
' WHY THIS EXISTS
'   A portfolio of one's own starts from empty input sheets, and the results on the
'   output sheets belong to rows that are gone (#516). The Clear inputs command runs
'   it after a confirmation; automation and the tests call it directly.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Empties the input sheets (ClearInputData), then the output sheets and the Log
'   (ExecuteClear). The settings and the parameters are not touched.
'
' ERROR POLICY
'   Raises what ClearInputData and ExecuteClear raise.
'
' DEPENDENCIES
'   ClearInputData (M_Setup), ExecuteClear.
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
    Const PROC_NAME             As String = "M_Main.ClearInputs"

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Empty the data rows of the six input sheets
        ClearInputData
    'Empty the output sheets and the Log
        ExecuteClear

End Sub

Public Sub ClearInputsAsked()

'
'-------------------------------------------------------------------------------
'                  EMPTY THE INPUT SHEETS AFTER A CONFIRMATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the six input sheets and the outputs after the person confirms.
'
' WHY THIS EXISTS
'   The command deletes what a person may have typed, so the ribbon asks first, as
'   Load sample data does (#516), with Cancel as the default button (#599).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for a confirmation and runs ClearInputs when it is given.
'
' ERROR POLICY
'   Raises what ClearInputs raises.
'
' DEPENDENCIES
'   ClearInputs, APP_NAME.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearInputsAsked"

'-------------------------------------------------------------------------------
' ASK AND RUN
'-------------------------------------------------------------------------------
    'Ask first: vbOKCancel + vbExclamation + vbDefaultButton2, so Cancel is the default, and 1 is vbOK (#599)
        If MsgBox("Clear inputs deletes every row of the six input sheets and empties the outputs. Continue?", 305, APP_NAME) = 1 Then ClearInputs

End Sub

Public Sub ClearPortfolioData()

'
'-------------------------------------------------------------------------------
'              REMOVE EVERY ROW OF THE PORTFOLIO FROM THE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties every place where the workbook keeps data of the portfolio, without a
'   dialog: the six input sheets, the six Import_ sheets, the outputs, Log and the
'   comparison of the regression test on Test_Expected.
'
' WHY THIS EXISTS
'   A workbook that holds a bank's own sensitivities is confidential. Before it is
'   passed on, or sent with a question, one command leaves none of them (#599).
'   Clear inputs keeps the Import_ sheets, so that a staged file can still be
'   committed.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Empties the input sheets (ClearInputData), every Import_ sheet with its file
'   name, time, count and fingerprints (ClearStaging), the records of a CSV file
'   still in memory (ClearCsvResult) and the Actual, AbsDiff and Status columns of
'   Test_Expected with its result line (ClearTestActuals), then the output sheets
'   and Log (ExecuteClear), which leaves the state of the outputs NONE. The
'   settings of Control and the P_ sheets are not touched.
'
' ERROR POLICY
'   Raises what ClearInputData, ClearStaging, ClearTestActuals and ExecuteClear
'   raise; what was emptied before the error stays empty.
'
' DEPENDENCIES
'   ClearInputData, ClearTestActuals (M_Setup); ClearStaging (CORE_Staging);
'   ClearCsvResult (CORE_CsvReader); CSV_KINDS, CSV_LIST_SEPARATOR (CORE_CsvSchema);
'   ExecuteClear.
'
' NOTES
'   The files the workbook wrote or read, such as an export of the results or a
'   CSV file, are outside it and stay where they are (workbook guide, Portfolio
'   data in the workbook).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearPortfolioData"

    Dim Kinds                   As Variant      'Kinds of CSV file, one Import_ sheet each
    Dim KindIndex               As Long         'Index in Kinds

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Empty the data rows of the six input sheets
        ClearInputData
    'Empty every Import_ sheet and free the records of a file still in memory
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        ClearCsvResult
    'Write Test_Expected again without the comparison of the last regression test
        ClearTestActuals
    'Empty the output sheets and the Log
        ExecuteClear
    'The Import_ sheets are empty: the ribbon asks again which commands can run
        On Error Resume Next
        If Not mRibbon Is Nothing Then mRibbon.Invalidate
        On Error GoTo 0

End Sub

Public Sub ClearPortfolioDataAsked()

'
'-------------------------------------------------------------------------------
'                REMOVE THE PORTFOLIO DATA AFTER A CONFIRMATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs ClearPortfolioData after the person confirms.
'
' WHY THIS EXISTS
'   The command deletes rows that may not be kept anywhere else, so the ribbon
'   asks first, with Cancel as the default button (#599).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for a confirmation that names what is deleted and what stays, and runs
'   ClearPortfolioData when it is given.
'
' ERROR POLICY
'   Raises what ClearPortfolioData raises.
'
' DEPENDENCIES
'   ClearPortfolioData, APP_NAME.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearPortfolioDataAsked"

'-------------------------------------------------------------------------------
' ASK AND RUN
'-------------------------------------------------------------------------------
    'Ask first: vbOKCancel + vbExclamation + vbDefaultButton2, so Cancel is the default, and 1 is vbOK
        If MsgBox("Clear portfolio data deletes every row of the six input sheets and of the six Import_ sheets, " & _
            "empties the outputs and Log, and removes the last regression test from Test_Expected. " & _
            "The settings and the parameters stay. Continue?", 305, APP_NAME) = 1 Then ClearPortfolioData

End Sub

Public Sub ResetParametersAsked()

'
'-------------------------------------------------------------------------------
'                   RESET THE PARAMETERS AFTER A CONFIRMATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Rewrites the parameter sheets and the settings of Control with the delivered values
'   after the person confirms.
'
' WHY THIS EXISTS
'   The command overwrites what a person may have typed, so the ribbon asks first,
'   as the reference template does (#346).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for a confirmation that names what is rewritten, with Cancel as the default
'   button, runs RestoreParameters when it is given and shows its note, if any (#598),
'   then the state of the outputs (RefreshOutputsState, #596).
'
' ERROR POLICY
'   Raises what RestoreParameters raises.
'
' DEPENDENCIES
'   RestoreParameters (M_Setup), RefreshOutputsState, APP_NAME.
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
    Const PROC_NAME             As String = "M_Main.ResetParametersAsked"

    Dim RestoreNote             As String       'Note of the restore

'-------------------------------------------------------------------------------
' ASK AND RUN
'-------------------------------------------------------------------------------
    'Ask first: vbOKCancel + vbExclamation + vbDefaultButton2, so Cancel is the default, and 1 is vbOK
        If MsgBox("Reset parameters rewrites the P_ sheets and the settings of Control with the delivered values; " & _
            "the reporting currency stays. Changes made to them are lost. Continue?", 305, APP_NAME) <> 1 Then Exit Sub
    'Restore and show the note, if any
        RestoreNote = RestoreParameters()
        If Len(RestoreNote) > 0 Then MsgBox RestoreNote, vbInformation, APP_NAME
    'Show whether the outputs still match the parameters (#596)
        RefreshOutputsState

End Sub

Public Sub ExportResults()

'
'-------------------------------------------------------------------------------
'                              EXPORT THE RESULTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Saves Results, the Out sheets and Log in a new workbook next to this one and says
'   where.
'
' WHY THIS EXISTS
'   The results of a run can be kept or sent without the macros and the inputs, as the
'   reference template's export does (#346).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the state of the outputs and, when they are out of date, asks whether to
'   export them anyway, with No as the default button (#596). Then runs
'   ExportResultsTo with DefaultExportPath and shows the path, or the error.
'
' ERROR POLICY
'   Does not raise: an error is shown in a message box.
'
' DEPENDENCIES
'   RefreshOutputsState, ExportResultsTo, DefaultExportPath, OUTPUTS_OUT_OF_DATE,
'   APP_NAME.
'
' NOTES
'   Excel only: the export opens a new workbook.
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
    Const PROC_NAME             As String = "M_Main.ExportResults"

    Dim SavedPath               As String        'Path of the saved workbook, empty on failure

'-------------------------------------------------------------------------------
' EXPORT
'-------------------------------------------------------------------------------
    'Ask before exporting outputs that are out of date (#596): vbYesNo + vbExclamation +
    'vbDefaultButton2, so No is the default, and 6 is vbYes
        If RefreshOutputsState() = OUTPUTS_OUT_OF_DATE Then
            If MsgBox("The outputs are out of date: an input, a setting or a parameter changed after the last run. " & _
                "Export them anyway?", 308, APP_NAME) <> 6 Then Exit Sub
        End If
    'Export and say where, or why not
        SavedPath = ExportResultsTo(DefaultExportPath())
        If SavedPath = vbNullString Then
            MsgBox "Export failed: " & mLastExport, vbCritical, APP_NAME
        Else
            MsgBox "Results exported to" & vbCrLf & SavedPath, vbInformation, APP_NAME
        End If

End Sub

Public Function ExportResultsTo(ByVal path As String) As String

'
'-------------------------------------------------------------------------------
'                         EXPORT THE RESULTS TO A FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Copies Results, the Out sheets and Log, as values with their formats and column
'   widths, into a new workbook and saves it as a macro-free file.
'
' WHY THIS EXISTS
'   ExportResults and the Excel check share one export.
'
' INPUTS
'   path
'     Full path of the .xlsx to write; an existing file is replaced
'
' RETURNS
'   The path on success, an empty text on failure; mLastExport holds the error.
'
' BEHAVIOR
'   Opens a new workbook and, for each of the seven sheets, copies the cells from column
'   B to the last used cell: the formats and the column widths, then the values, so no
'   shape, button or link of the navigation bar comes along, and a text that looks
'   like a number lands in a text cell and stays text. Removes the sheets the new
'   workbook started with, saves it as .xlsx (51) and closes it.
'
' ERROR POLICY
'   Does not raise: an error closes the new workbook unsaved and returns an empty text.
'
' DEPENDENCIES
'   GetSheet, SH_RESULTS, SH_OUT_SUMMARY, SH_OUT_CLASS, SH_OUT_BUCKETS, SH_OUT_DRC,
'   SH_OUT_DRC_SEC, SH_LOG.
'
' NOTES
'   Excel only. -4122 is xlPasteFormats and 8 xlPasteColumnWidths.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ExportResultsTo"

    Dim NewBook                 As Object        'Workbook of the export
    Dim SheetName               As Variant       'Sheet being exported
    Dim SourceSheet             As Object        'Sheet of this workbook
    Dim TargetSheet             As Object        'Sheet of the export
    Dim LastRow                 As Long          'Last used row of the sheet
    Dim LastColumn              As Long          'Last used column of the sheet
    Dim CopyAddress             As String        'Cells copied, from column B
    Dim FirstSheets             As Long          'Sheets the new workbook started with
    Dim SheetCount              As Long          'Sheets exported so far
    Dim SavedAlerts             As Boolean       'DisplayAlerts before the export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' COPY THE SHEETS
'-------------------------------------------------------------------------------
    'Open a new workbook and remember the alerts, which the save turns off
        SavedAlerts = Application.DisplayAlerts
        Set NewBook = Application.Workbooks.Add
        FirstSheets = NewBook.Worksheets.Count
    'Copy each sheet: formats and column widths first, then values, without shapes
        For Each SheetName In Array(SH_RESULTS, SH_OUT_SUMMARY, SH_OUT_CLASS, SH_OUT_BUCKETS, SH_OUT_DRC, _
            SH_OUT_DRC_SEC, SH_LOG)
            Set SourceSheet = GetSheet(CStr(SheetName))
            LastRow = SourceSheet.UsedRange.Row + SourceSheet.UsedRange.Rows.Count - 1
            LastColumn = SourceSheet.UsedRange.Column + SourceSheet.UsedRange.Columns.Count - 1
            CopyAddress = SourceSheet.Range(SourceSheet.Cells(1, 2), SourceSheet.Cells(LastRow, LastColumn)).Address
            Set TargetSheet = NewBook.Worksheets.Add(After:=NewBook.Worksheets(NewBook.Worksheets.Count))
            TargetSheet.Name = CStr(SheetName)
            SourceSheet.Range(CopyAddress).Copy
            TargetSheet.Range(CopyAddress).PasteSpecial -4122
            TargetSheet.Range(CopyAddress).PasteSpecial 8
            Application.CutCopyMode = False
            TargetSheet.Range(CopyAddress).Value = SourceSheet.Range(CopyAddress).Value
            SheetCount = SheetCount + 1
        Next SheetName

'-------------------------------------------------------------------------------
' SAVE
'-------------------------------------------------------------------------------
    'Remove the sheets the new workbook started with, save it and close it
        Application.DisplayAlerts = False
        Do While NewBook.Worksheets.Count > SheetCount
            NewBook.Worksheets(1).Delete
        Loop
        NewBook.SaveAs path, 51
        NewBook.Close False
        Application.DisplayAlerts = SavedAlerts
        mLastExport = "OK"
        ExportResultsTo = path

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the object references
        Set NewBook = Nothing
        Set SourceSheet = Nothing
        Set TargetSheet = Nothing
    'Return the path
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Keep the error, close the new workbook unsaved and return an empty text
        mLastExport = "Error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        Application.CutCopyMode = False
        If Not NewBook Is Nothing Then NewBook.Close False
        Application.DisplayAlerts = SavedAlerts
        ExportResultsTo = vbNullString

End Function

Private Function DefaultExportPath() As String

'
'-------------------------------------------------------------------------------
'                             NAME THE EXPORT FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the path of a new export file next to this workbook.
'
' WHY THIS EXISTS
'   Each export gets its own file, named after the product and the time.
'
' INPUTS
'   None
'
' RETURNS
'   The folder of this workbook, or the current folder when it was never saved, and
'   the name K-FRTB-ASA results YYYY-MM-DD HHMMSS.xlsx.
'
' BEHAVIOR
'   Builds the path from ThisWorkbook.Path and the time.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   APP_NAME
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.DefaultExportPath"

    Dim Folder                  As String        'Folder of the export

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Use the folder of the workbook, or the current folder for a workbook never saved
        Folder = ThisWorkbook.Path
        If Folder = vbNullString Then Folder = CurDir$
        DefaultExportPath = Folder & Application.PathSeparator & APP_NAME & " results " & _
            Format$(Now, "yyyy-mm-dd hhnnss") & ".xlsx"

End Function

Public Function ReadCsv_Silent(ByVal kind As String, ByVal path As String) As String

'
'-------------------------------------------------------------------------------
'                        READ A CSV FILE WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads one CSV input file and tells whether the format accepts it, without any
'   dialog.
'
' WHY THIS EXISTS
'   Automation and the tests read a file and take the outcome as one text.
'
' INPUTS
'   kind
'     Kind of file: Delta, Vega, Curvature, DRC, DRC_SEC or RRAO
'
'   path
'     Full path of the file
'
' RETURNS
'   RESULT=ACCEPTED; records=N for a file without a finding;
'   RESULT=REJECTED; findings=N; first=CODE|line|record|column for a file with
'   findings, the first one in the order of the format;
'   RESULT=FAILED; error=... for an unknown kind or a file that cannot be read.
'
' BEHAVIOR
'   Reads the file with CORE_CsvReader, which keeps the records and the findings for
'   the caller, and builds the text from its counts. No sheet is read or written.
'
' ERROR POLICY
'   Does not raise and shows no dialog: an error is returned as RESULT=FAILED.
'
' DEPENDENCIES
'   ReadCsvFile, CsvRecordCount, CsvFindingCount, CsvFindingText.
'
' NOTES
'   The format is docs/csv/CSV_CONTRACT.md.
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
    Const PROC_NAME             As String = "M_Main.ReadCsv_Silent"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' READ THE FILE
'-------------------------------------------------------------------------------
    'Read the file and build the outcome from the counts of the reader
        If ReadCsvFile(kind, path) Then
            ReadCsv_Silent = "RESULT=ACCEPTED; records=" & CStr(CsvRecordCount())
        Else
            ReadCsv_Silent = "RESULT=REJECTED; findings=" & CStr(CsvFindingCount()) & "; first=" & CsvFindingText(1)
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the error as the outcome
        ReadCsv_Silent = "RESULT=FAILED; error=" & Err.Description

End Function

Public Function ImportCsv_Silent(ByVal kind As String, ByVal path As String) As String

'
'-------------------------------------------------------------------------------
'                       STAGE A CSV FILE WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads one CSV input file and writes its records on the staging sheet of its kind,
'   without any dialog.
'
' WHY THIS EXISTS
'   Automation and the tests stage a file and take the outcome as one text (#526).
'
' INPUTS
'   kind
'     Kind of file: Delta, Vega, Curvature, DRC, DRC_SEC or RRAO
'
'   path
'     Full path of the file
'
' RETURNS
'   RESULT=LOADED; records=N; findings=K when the records are staged, with the value
'   findings of the file;
'   RESULT=REJECTED; findings=N; first=CODE|line|record|column for a file with a
'   structural finding, which is not staged;
'   RESULT=REFUSED; reason=... when the staging sheet has changes since its last load;
'   RESULT=FAILED; error=... for an unknown kind, a file that cannot be read and an
'   error of the write.
'
' BEHAVIOR
'   Calls ImportCsvFile without the permission to replace rows that changed: nobody is
'   there to confirm it. Empties the result of the reader on every path.
'
' ERROR POLICY
'   Does not raise and shows no dialog: an error is returned as RESULT=FAILED. The
'   staging sheet is then as it was before the call.
'
' DEPENDENCIES
'   ImportCsvFile (CORE_Staging); ClearCsvResult (CORE_CsvReader).
'
' NOTES
'   The staging step is docs/csv/CSV_CONTRACT.md.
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
    Const PROC_NAME             As String = "M_Main.ImportCsv_Silent"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' STAGE THE FILE
'-------------------------------------------------------------------------------
    'Read the file and stage it; rows that changed are never replaced here
        ImportCsv_Silent = ImportCsvFile(kind, path, False)
    'Free the records of the file
        ClearCsvResult

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the error as the outcome and free the records of the file
        ImportCsv_Silent = "RESULT=FAILED; error=" & Err.Description
        ClearCsvResult

End Function

Public Sub ImportDeltaCsv()

'
'-------------------------------------------------------------------------------
'                           IMPORT THE DELTA CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a Delta CSV file and stages it on Import_Delta.
'
' WHY THIS EXISTS
'   Each kind of file has its own command, which takes no argument.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook; then calls ImportCsvAsked with the kind.
'
' ERROR POLICY
'   None of its own: ImportCsvAsked shows an error as a message.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ImportCsvAsked.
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
' RUN
'-------------------------------------------------------------------------------
    'Show the press, then import a file of the kind
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        ImportCsvAsked "Delta"

End Sub

Public Sub ImportVegaCsv()

'
'-------------------------------------------------------------------------------
'                           IMPORT THE VEGA CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a Vega CSV file and stages it on Import_Vega.
'
' WHY THIS EXISTS
'   Each kind of file has its own command, which takes no argument.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook; then calls ImportCsvAsked with the kind.
'
' ERROR POLICY
'   None of its own: ImportCsvAsked shows an error as a message.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ImportCsvAsked.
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
' RUN
'-------------------------------------------------------------------------------
    'Show the press, then import a file of the kind
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        ImportCsvAsked "Vega"

End Sub

Public Sub ImportCurvatureCsv()

'
'-------------------------------------------------------------------------------
'                         IMPORT THE CURVATURE CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a Curvature CSV file and stages it on Import_Curvature.
'
' WHY THIS EXISTS
'   Each kind of file has its own command, which takes no argument.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook; then calls ImportCsvAsked with the kind.
'
' ERROR POLICY
'   None of its own: ImportCsvAsked shows an error as a message.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ImportCsvAsked.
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
' RUN
'-------------------------------------------------------------------------------
    'Show the press, then import a file of the kind
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        ImportCsvAsked "Curvature"

End Sub

Public Sub ImportDrcCsv()

'
'-------------------------------------------------------------------------------
'                            IMPORT THE DRC CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a DRC CSV file and stages it on Import_DRC.
'
' WHY THIS EXISTS
'   Each kind of file has its own command, which takes no argument.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook; then calls ImportCsvAsked with the kind.
'
' ERROR POLICY
'   None of its own: ImportCsvAsked shows an error as a message.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ImportCsvAsked.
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
' RUN
'-------------------------------------------------------------------------------
    'Show the press, then import a file of the kind
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        ImportCsvAsked "DRC"

End Sub

Public Sub ImportDrcSecCsv()

'
'-------------------------------------------------------------------------------
'                          IMPORT THE DRC_SEC CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a DRC_SEC CSV file, the securitizations of the DRC, and stages it on
'   Import_DRC_SEC.
'
' WHY THIS EXISTS
'   Each kind of file has its own command, which takes no argument.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook; then calls ImportCsvAsked with the kind.
'
' ERROR POLICY
'   None of its own: ImportCsvAsked shows an error as a message.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ImportCsvAsked.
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
' RUN
'-------------------------------------------------------------------------------
    'Show the press, then import a file of the kind
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        ImportCsvAsked "DRC_SEC"

End Sub

Public Sub ImportRraoCsv()

'
'-------------------------------------------------------------------------------
'                           IMPORT THE RRAO CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a RRAO CSV file and stages it on Import_RRAO.
'
' WHY THIS EXISTS
'   Each kind of file has its own command, which takes no argument.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook; then calls ImportCsvAsked with the kind.
'
' ERROR POLICY
'   None of its own: ImportCsvAsked shows an error as a message.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ImportCsvAsked.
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
' RUN
'-------------------------------------------------------------------------------
    'Show the press, then import a file of the kind
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        ImportCsvAsked "RRAO"

End Sub

Public Sub ImportCsvAsked(ByVal kind As String)

'
'-------------------------------------------------------------------------------
'                        ASK FOR A CSV FILE AND STAGE IT
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a CSV file of a kind, stages it and says what happened.
'
' WHY THIS EXISTS
'   The six import commands and the Import CSV menu of the ribbon differ by the kind
'   only. A person confirms here, and nowhere else, that rows changed since their
'   last load are replaced (#526, #529).
'
' INPUTS
'   kind
'     Kind of file: Delta, Vega, Curvature, DRC, DRC_SEC or RRAO
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing in silent mode. Asks for the file; a cancelled dialog ends the
'   command. Reads the file and stages it. When the staging sheet has changes since
'   its last load, asks whether to replace them, with No as the default answer: on
'   Yes it stages the file already read, on No the rows stay. Shows the staging
'   sheet and one message: the records staged, the first ten findings of the file,
'   or why nothing was loaded. Before the message, the ribbon is asked to read the
'   state of its commands again, as the status of the sheet changed.
'
' ERROR POLICY
'   Does not raise: an error is shown as a message. The staging sheet is then as it
'   was before the command.
'
' DEPENDENCIES
'   ImportCsvFile, StageCsvRead, StagingSheetName, ImportFindingsText (CORE_Staging);
'   ClearCsvResult (CORE_CsvReader); GoToSheet; APP_NAME.
'
' NOTES
'   The message boxes use numbers for their buttons and icons: 308 is vbYesNo +
'   vbExclamation + the second button as the default, and 6 is vbYes.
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
    Const PROC_NAME             As String = "M_Main.ImportCsvAsked"
    Const RESULT_LOADED         As String = "RESULT=LOADED"     'Start of the outcome of a staged file
    Const RESULT_REFUSED        As String = "RESULT=REFUSED"    'Start of the outcome when the rows changed
    Const MAX_FINDINGS          As Long = 10                    'Findings listed in the message

    Dim Picked                  As Variant      'Path of the file, or False when the dialog is cancelled
    Dim Outcome                 As String       'Outcome of the import, as one text
    Dim Findings                As String       'First findings of the file, one per line
    Dim SheetName               As String       'Staging sheet of the kind

'-------------------------------------------------------------------------------
' ASK FOR THE FILE
'-------------------------------------------------------------------------------
    'A silent run opens no dialog
        If mSilent Then Exit Sub
    'Ask for the file; a cancelled dialog ends the command
        Picked = Application.GetOpenFilename("CSV files (*.csv), *.csv", , "Import the " & kind & " CSV file")
        If VarType(Picked) = vbBoolean Then Exit Sub

'-------------------------------------------------------------------------------
' STAGE THE FILE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed 'Only the import is handled; style-ignore: OnErrorInit
    'Read the file and stage it, unless the rows of the sheet changed
        SheetName = StagingSheetName(kind)
        Outcome = ImportCsvFile(kind, CStr(Picked), False)
    'Rows that changed are replaced only when the person says so
        If Left$(Outcome, Len(RESULT_REFUSED)) = RESULT_REFUSED Then
            GoToSheet SheetName
            If MsgBox(SheetName & " has changes since its last load. Replace its rows with the rows of the file?", _
                308, APP_NAME) <> 6 Then
                ClearCsvResult
                Exit Sub
            End If
            Outcome = StageCsvRead(kind, CStr(Picked))
        End If

'-------------------------------------------------------------------------------
' SAY WHAT HAPPENED
'-------------------------------------------------------------------------------
    'Take the first findings, then free the records of the file
        Findings = ImportFindingsText(MAX_FINDINGS)
        ClearCsvResult
    'The status of the sheet changed: the ribbon asks again which commands can run
        If Not mRibbon Is Nothing Then mRibbon.Invalidate
    'Show the staging sheet and the outcome
        GoToSheet SheetName
        If Left$(Outcome, Len(RESULT_LOADED)) <> RESULT_LOADED Then
            MsgBox "The file was not loaded: its structure is not the one of a " & kind & " CSV file." & _
                vbCrLf & vbCrLf & Findings, vbCritical, APP_NAME
        ElseIf Len(Findings) > 0 Then
            MsgBox "The file is on " & SheetName & ". It has findings to correct:" & _
                vbCrLf & vbCrLf & Findings, vbExclamation, APP_NAME
        Else
            MsgBox "The file is on " & SheetName & ".", vbInformation, APP_NAME
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Say why the import failed and free the records of the file
        MsgBox "Import failed: " & Err.Description, vbCritical, APP_NAME
        ClearCsvResult

End Sub

Public Function WriteCsvTemplate_Silent(ByVal kind As String, ByVal path As String) As String

'
'-------------------------------------------------------------------------------
'                  WRITE A BLANK CSV TEMPLATE WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the blank CSV template of a kind to a file and returns the outcome as one
'   text, without any dialog.
'
' WHY THIS EXISTS
'   Automation and the tests write a template and take the outcome as one text
'   (#529).
'
' INPUTS
'   kind
'     Kind of file: Delta, Vega, Curvature, DRC, DRC_SEC or RRAO
'
'   path
'     Full path of the file; an existing file is replaced
'
' RETURNS
'   RESULT=WRITTEN; columns=N when the file was written; RESULT=FAILED; error=TEXT
'   otherwise.
'
' BEHAVIOR
'   Calls WriteCsvTemplate. The workbook is not changed.
'
' ERROR POLICY
'   Does not raise: an error is returned in the outcome.
'
' DEPENDENCIES
'   WriteCsvTemplate (CORE_Staging).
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
    Const PROC_NAME             As String = "M_Main.WriteCsvTemplate_Silent"

    Dim Columns                 As Long         'Columns of the template

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the file and return its number of columns
        Columns = WriteCsvTemplate(kind, path)
        WriteCsvTemplate_Silent = "RESULT=WRITTEN; columns=" & CStr(Columns)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the error as the outcome
        WriteCsvTemplate_Silent = "RESULT=FAILED; error=" & Err.Description

End Function

Public Sub WriteCsvTemplateAsked(ByVal kind As String)

'
'-------------------------------------------------------------------------------
'                    ASK WHERE TO SAVE A BLANK CSV TEMPLATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks where to save the blank CSV template of a kind, writes it and says what
'   happened.
'
' WHY THIS EXISTS
'   A person starts a file of their own from the header the format expects (#529).
'
' INPUTS
'   kind
'     Kind of file: Delta, Vega, Curvature, DRC, DRC_SEC or RRAO
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing in silent mode. Proposes the name APP_NAME_<kind>_template.csv; a
'   cancelled dialog ends the command. Writes the file with WriteCsvTemplate_Silent
'   and shows one message. The workbook is not changed.
'
' ERROR POLICY
'   Does not raise: an error is shown as a message.
'
' DEPENDENCIES
'   WriteCsvTemplate_Silent; APP_NAME.
'
' NOTES
'   docs/csv/templates holds the same files, and docs/csv/examples a filled example
'   of each kind.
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
    Const PROC_NAME             As String = "M_Main.WriteCsvTemplateAsked"
    Const RESULT_WRITTEN        As String = "RESULT=WRITTEN"    'Start of the outcome of a written file

    Dim Picked                  As Variant      'Path of the file, or False when the dialog is cancelled
    Dim Outcome                 As String       'Outcome of the write, as one text

'-------------------------------------------------------------------------------
' ASK FOR THE FILE
'-------------------------------------------------------------------------------
    'A silent run opens no dialog
        If mSilent Then Exit Sub
    'Ask where to save the file; a cancelled dialog ends the command
        Picked = Application.GetSaveAsFilename(APP_NAME & "_" & kind & "_template.csv", _
            "CSV files (*.csv), *.csv", , "Save the blank " & kind & " CSV template")
        If VarType(Picked) = vbBoolean Then Exit Sub

'-------------------------------------------------------------------------------
' WRITE THE FILE
'-------------------------------------------------------------------------------
    'Write the file and say what happened
        Outcome = WriteCsvTemplate_Silent(kind, CStr(Picked))
        If Left$(Outcome, Len(RESULT_WRITTEN)) = RESULT_WRITTEN Then
            MsgBox "The blank " & kind & " CSV template was saved as " & CStr(Picked) & ".", _
                vbInformation, APP_NAME
        Else
            MsgBox "The template was not saved: " & Mid$(Outcome, InStr(1, Outcome, "error=", BINARY_COMPARE) + 6), _
                vbCritical, APP_NAME
        End If

End Sub

Public Function ValidateStaging_Silent() As String

'
'-------------------------------------------------------------------------------
'                   VALIDATE THE STAGED ROWS WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the rows of every staging sheet and returns the outcome as one text,
'   without any dialog.
'
' WHY THIS EXISTS
'   Automation and the tests validate the staged rows and take the outcome as one text
'   (#527).
'
' INPUTS
'   None
'
' RETURNS
'   RESULT=VALID; errors=0; warnings=W; rows=N when no staged row has an error;
'   RESULT=INVALID; errors=K; warnings=W; rows=N; first=CODE|Sheet!Cell otherwise;
'   RESULT=REFUSED; reason=... when another operation runs, when no row is staged and
'   when a staged cell holds a formula;
'   RESULT=FAILED; error=... for an error of the validation.
'
' BEHAVIOR
'   Calls ExecuteStagingValidation.
'
' ERROR POLICY
'   Does not raise and shows no dialog.
'
' DEPENDENCIES
'   ExecuteStagingValidation.
'
' NOTES
'   The validation step is docs/csv/CSV_CONTRACT.md.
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
    Const PROC_NAME             As String = "M_Main.ValidateStaging_Silent"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Validate the staged rows and return the outcome
        ValidateStaging_Silent = ExecuteStagingValidation()

End Function

Public Sub ValidateStaging()

'
'-------------------------------------------------------------------------------
'                           VALIDATE THE STAGED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the rows of every staging sheet and shows the outcome.
'
' WHY THIS EXISTS
'   The second step of the import, as a command (#527).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook. Runs ExecuteStagingValidation. A validation that ran
'   shows the Log sheet and a message with the counts and the first error; a refusal or
'   a failure is a message. A silent run shows nothing.
'
' ERROR POLICY
'   None of its own: ExecuteStagingValidation does not raise.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ExecuteStagingValidation, OutcomeField, GoToSheet;
'   SH_LOG (CORE_Config); APP_NAME.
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
    Const PROC_NAME             As String = "M_Main.ValidateStaging"
    Const RESULT_VALID          As String = "RESULT=VALID"      'Start of the outcome without an error
    Const RESULT_INVALID        As String = "RESULT=INVALID"    'Start of the outcome with an error

    Dim Outcome                 As String       'Outcome of the validation, as one text

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Show the press, then validate the staged rows; a silent run shows nothing
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        Outcome = ExecuteStagingValidation()
        If mSilent Then Exit Sub
    'Show the findings, then the outcome
        If Left$(Outcome, Len(RESULT_VALID)) = RESULT_VALID Then
            GoToSheet SH_LOG
            MsgBox "The staged rows are valid." & vbCrLf & _
                "Warnings: " & OutcomeField(Outcome, "warnings") & vbCrLf & "See the Log sheet.", _
                vbInformation, APP_NAME
        ElseIf Left$(Outcome, Len(RESULT_INVALID)) = RESULT_INVALID Then
            GoToSheet SH_LOG
            MsgBox "The staged rows have errors to correct before they are committed." & vbCrLf & _
                "Errors: " & OutcomeField(Outcome, "errors") & "   Warnings: " & OutcomeField(Outcome, "warnings") & _
                vbCrLf & "First: " & OutcomeField(Outcome, "first") & vbCrLf & "See the Log sheet.", _
                vbExclamation, APP_NAME
        Else
            MsgBox "The staged rows were not validated: " & Mid$(Outcome, InStr(1, Outcome, "=", BINARY_COMPARE) + 1), _
                vbCritical, APP_NAME
        End If

End Sub

Private Function ExecuteStagingValidation() As String

'
'-------------------------------------------------------------------------------
'                    EXECUTE A VALIDATION OF THE STAGED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the rows of every staging sheet, writing the findings to Log, with Excel
'   prepared as for a run.
'
' WHY THIS EXISTS
'   ValidateStaging and ValidateStaging_Silent share one validation, with one place that
'   restores the Excel settings and the protection (#527).
'
' INPUTS
'   None
'
' RETURNS
'   The outcome of ValidateStagedRows; RESULT=REFUSED; reason=... when another operation
'   runs or StagingRefusal gives a reason; RESULT=FAILED; error=... for an error.
'
' BEHAVIOR
'   In order:
'     - refuses, writing nothing, while another operation runs, when no row is staged
'       and when a staged cell holds a formula
'     - marks the workbook busy and captures the screen updating and calculation
'       settings
'     - opens a write window and empties the log kept in memory
'     - logs the start, validates the staged rows (ValidateStagedRows) and logs the
'       outcome, or the error that stopped it, and writes the lines of the log to the
'       Log sheet (WriteLog), in both cases
'     - closes the write window, restores the settings and marks the workbook idle
'
' ERROR POLICY
'   Does not raise. The error is logged and returned.
'
' DEPENDENCIES
'   SetBusy, CaptureSettings, RestoreSettings, BeginWrite, EndWrite, ResetLog,
'   LogMessage, WriteLog; StagingRefusal, ValidateStagedRows (CORE_Staging).
'
' NOTES
'   Nothing is copied to the input sheets: that is the commit (#528).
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
    Const PROC_NAME             As String = "M_Main.ExecuteStagingValidation"

    Dim SavedScreen             As Boolean       'ScreenUpdating before the validation
    Dim SavedCalculation        As Long          'Calculation mode before the validation
    Dim Captured                As Boolean       'True once both were read
    Dim Opened                  As Boolean       'True once the write window is open
    Dim Marked                  As Boolean       'True once the workbook is marked busy
    Dim ErrorNumber             As Long          'Primary error; 0 for none
    Dim ErrorDescription        As String        'Description of the primary error
    Dim Refusal                 As String        'Why the validation cannot run, or empty
    Dim Outcome                 As String        'Outcome of the validation

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed
    'Refuse while another operation runs, and when there is nothing to judge
        If mBusy Then
            ExecuteStagingValidation = "RESULT=REFUSED; reason=another operation is running"
            Exit Function
        End If
        Refusal = StagingRefusal()
        If Len(Refusal) > 0 Then
            ExecuteStagingValidation = "RESULT=REFUSED; reason=" & Refusal
            Exit Function
        End If

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Mark the workbook busy and capture the Excel settings
        SetBusy True
        Marked = True
        CaptureSettings SavedScreen, SavedCalculation, Captured
    'Open the write window; the sheets are protected (#349)
        BeginWrite
        Opened = True
    'Log the start and validate the staged rows
        ResetLog
        LogMessage "INFO", "ValidateStaging", APP_NAME & " " & APP_VERSION & " validation of the staged rows started", _
            findingCode:="IMPORT-VALIDATION-STARTED"
        Outcome = ValidateStagedRows()
    'Log the outcome
        LogMessage "INFO", "ValidateStaging", Outcome & "; nothing was copied to the input sheets", _
            findingCode:="IMPORT-VALIDATION-FINISHED"
    'Write the lines of the log to the Log sheet
        WriteLog

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
CleanUp:
    'Log an error, close the window, restore the settings and mark the workbook idle
        On Error Resume Next
        If ErrorNumber <> 0 Then
            Outcome = "RESULT=FAILED; error=" & ErrorDescription
            LogMessage "ERROR", "ValidateStaging", "Error " & ErrorNumber & ": " & ErrorDescription, _
                findingCode:="IMPORT-VALIDATION-FAILED"
            If Opened Then WriteLog
        End If
        If Opened Then EndWrite
        If Captured Then RestoreSettings SavedScreen, SavedCalculation
        If Marked Then SetBusy False
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        ExecuteStagingValidation = Outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error and resume at the cleanup
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        Resume CleanUp

End Function

Public Function CommitStaging_Silent() As String

'
'-------------------------------------------------------------------------------
'                   COMMIT THE VALIDATED ROWS WITHOUT DIALOGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Replaces the rows of the input sheets with the validated staged rows and returns
'   the outcome as one text, without a confirmation or any other dialog.
'
' WHY THIS EXISTS
'   Automation and the tests commit the staged rows and take the outcome as one text
'   (#528).
'
' INPUTS
'   None
'
' RETURNS
'   RESULT=COMMITTED; delta=N; vega=N; curvature=N; drc=N; drc_sec=N; rrao=N, the rows
'   written to each input sheet, 0 for a sheet left as it is;
'   RESULT=REFUSED; reason=... when another operation runs, when no row is staged, when
'   a staged cell holds a formula and when the staged rows have no current VALID
'   validation;
'   RESULT=FAILED; error=...; rollback=NONE, VERIFIED or FAILED: ... when the commit
'   failed, with whether the input sheets were put back as they were.
'
' BEHAVIOR
'   Calls ExecuteStagingCommit.
'
' ERROR POLICY
'   Does not raise and shows no dialog.
'
' DEPENDENCIES
'   ExecuteStagingCommit.
'
' NOTES
'   The commit step is docs/csv/CSV_CONTRACT.md.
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
    Const PROC_NAME             As String = "M_Main.CommitStaging_Silent"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Commit the staged rows and return the outcome
        CommitStaging_Silent = ExecuteStagingCommit()

End Function

Public Sub CommitStaging()

'
'-------------------------------------------------------------------------------
'                           COMMIT THE VALIDATED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Replaces the rows of the input sheets with the validated staged rows, after a
'   confirmation, and shows the outcome.
'
' WHY THIS EXISTS
'   The third step of the import, as a command (#528).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook. Refuses with a message when CommitRefusal gives a
'   reason. Then asks, with Cancel as the default, naming for each input sheet the rows
'   that the staged rows replace, or that it is left as it is (CommitPlanText). Once
'   confirmed, runs ExecuteStagingCommit and shows the outcome. A silent run commits
'   nothing: a commit is confirmed in a dialog, which silent mode does not show;
'   automation calls CommitStaging_Silent.
'
' ERROR POLICY
'   Shows an error of the refusal in a message; ExecuteStagingCommit does not raise.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked, ExecuteStagingCommit, OutcomeField; CommitRefusal,
'   CommitPlanText (CORE_Staging);
'   APP_NAME.
'
' NOTES
'   Undo cannot take a commit back; the staged rows stay on the staging sheets.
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
    Const PROC_NAME             As String = "M_Main.CommitStaging"
    Const RESULT_COMMITTED      As String = "RESULT=COMMITTED"  'Start of the outcome of a commit
    Const RESULT_FAILED         As String = "RESULT=FAILED"     'Start of the outcome of a failed commit
    Const BUTTONS_OK_CANCEL     As Long = 1                     'vbOKCancel
    Const DEFAULT_SECOND        As Long = 256                   'vbDefaultButton2: Cancel is the default
    Const ANSWER_OK             As Long = 1                     'vbOK

    Dim Refusal                 As String       'Why the commit cannot run, or empty
    Dim Outcome                 As String       'Outcome of the commit, as one text
    Dim Rollback                As String       'Whether a failed commit was put back

'-------------------------------------------------------------------------------
' REFUSE
'-------------------------------------------------------------------------------
    'Show the press; one operation at a time; a silent run cannot confirm
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        If mSilent Then Exit Sub
        On Error GoTo Failed 'Only the check is handled; style-ignore: OnErrorInit
        Refusal = CommitRefusal()
        On Error GoTo 0
        If Len(Refusal) > 0 Then
            MsgBox "Nothing was committed: " & Refusal & "." & vbCrLf & vbCrLf & _
                "Validate the staged rows, correct any error, then commit.", vbExclamation, APP_NAME
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' CONFIRM, COMMIT AND REPORT
'-------------------------------------------------------------------------------
    'Ask, with Cancel as the default
        If MsgBox("Commit replaces the rows of the input sheets with the validated staged rows:" & vbCrLf & vbCrLf & _
            Replace(CommitPlanText(), vbLf, vbCrLf) & vbCrLf & vbCrLf & _
            "The outputs are cleared until the next run. Undo cannot take the commit back; the staged rows stay " & _
            "on the staging sheets." & vbCrLf & vbCrLf & "Commit?", _
            BUTTONS_OK_CANCEL + vbExclamation + DEFAULT_SECOND, APP_NAME) <> ANSWER_OK Then Exit Sub
    'Commit, then say what happened
        Outcome = ExecuteStagingCommit()
        If Left$(Outcome, Len(RESULT_COMMITTED)) = RESULT_COMMITTED Then
            MsgBox "The staged rows were committed to the input sheets." & vbCrLf & _
                "The outputs were cleared: press Run FRTB-ASA.", vbInformation, APP_NAME
        ElseIf Left$(Outcome, Len(RESULT_FAILED)) = RESULT_FAILED Then
            Rollback = OutcomeField(Outcome, "rollback")
            If Left$(Rollback, Len("FAILED")) = "FAILED" Then
                MsgBox "The commit failed: " & OutcomeField(Outcome, "error") & vbCrLf & vbCrLf & _
                    "The input sheets could not be put back as they were: " & Mid$(Rollback, Len("FAILED: ") + 1) & _
                    vbCrLf & "Check the input sheets before any run.", vbCritical, APP_NAME
            Else
                MsgBox "Nothing was committed: " & OutcomeField(Outcome, "error") & vbCrLf & _
                    "The input sheets are as they were.", vbCritical, APP_NAME
            End If
        Else
            MsgBox "Nothing was committed: " & Mid$(Outcome, InStr(1, Outcome, "=", BINARY_COMPARE) + 1), vbExclamation, APP_NAME
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Say why the staged rows could not be checked
        MsgBox "Nothing was committed: " & Err.Description, vbCritical, APP_NAME

End Sub

Private Function ExecuteStagingCommit() As String

'
'-------------------------------------------------------------------------------
'                    EXECUTE A COMMIT OF THE VALIDATED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Commits the validated staged rows to the input sheets, clears the outputs and
'   writes the outcome to Log, with Excel prepared as for a run.
'
' WHY THIS EXISTS
'   CommitStaging and CommitStaging_Silent share one commit, with one place that
'   restores the Excel settings and the protection (#528).
'
' INPUTS
'   None
'
' RETURNS
'   The outcome of CommitStagedRows; RESULT=REFUSED; reason=... when another operation
'   runs or CommitRefusal gives a reason; RESULT=FAILED; error=...; rollback=NONE for an
'   error before any input sheet was written. An error after the commit returned, such
'   as one of the clearing of the outputs, is added to its outcome as error=....
'
' BEHAVIOR
'   In order:
'     - refuses, writing nothing, while another operation runs and when CommitRefusal
'       gives a reason: nothing staged, a formula among the staged cells, or no current
'       VALID validation
'     - marks the workbook busy and captures the screen updating and calculation
'       settings
'     - opens a write window and empties the log kept in memory
'     - logs the start and commits (CommitStagedRows)
'     - after a commit, and after a failed one whose rollback was not verified, clears
'       the output sheets as Clear inputs does, so that no result is left for rows that
'       changed; a failed commit whose input sheets were put back leaves the outputs
'     - logs the outcome, or the error that stopped it, and writes the lines of the log
'       to the Log sheet (WriteLog)
'     - closes the write window, restores the settings and marks the workbook idle
'
' ERROR POLICY
'   Does not raise. The error is logged and returned.
'
' DEPENDENCIES
'   SetBusy, CaptureSettings, RestoreSettings, ClearResultSheets, BeginWrite, EndWrite,
'   ResetLog, LogMessage, WriteLog; CommitRefusal, CommitStagedRows (CORE_Staging).
'
' NOTES
'   The commit writes the input sheets as a person would type the rows; the next run
'   reads them.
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
    Const PROC_NAME             As String = "M_Main.ExecuteStagingCommit"
    Const RESULT_COMMITTED      As String = "RESULT=COMMITTED"  'Start of the outcome of a commit
    Const RESULTS_NOTE          As String = "No results yet: the input sheets changed with a commit of the import; " & _
        "press Run FRTB-ASA."    'Note on Results after a commit

    Dim SavedScreen             As Boolean       'ScreenUpdating before the commit
    Dim SavedCalculation        As Long          'Calculation mode before the commit
    Dim Captured                As Boolean       'True once both were read
    Dim Opened                  As Boolean       'True once the write window is open
    Dim Marked                  As Boolean       'True once the workbook is marked busy
    Dim ErrorNumber             As Long          'Primary error; 0 for none
    Dim ErrorDescription        As String        'Description of the primary error
    Dim Refusal                 As String        'Why the commit cannot run, or empty
    Dim Outcome                 As String        'Outcome of the commit
    Dim Rollback                As String        'Whether a failed commit was put back

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed
    'Refuse while another operation runs, and without a current VALID validation
        If mBusy Then
            ExecuteStagingCommit = "RESULT=REFUSED; reason=another operation is running"
            Exit Function
        End If
        Refusal = CommitRefusal()
        If Len(Refusal) > 0 Then
            ExecuteStagingCommit = "RESULT=REFUSED; reason=" & Refusal
            Exit Function
        End If

'-------------------------------------------------------------------------------
' COMMIT
'-------------------------------------------------------------------------------
    'Mark the workbook busy and capture the Excel settings
        SetBusy True
        Marked = True
        CaptureSettings SavedScreen, SavedCalculation, Captured
    'Open the write window; the sheets are protected (#349)
        BeginWrite
        Opened = True
    'Log the start and commit the staged rows
        ResetLog
        LogMessage "INFO", "CommitStaging", APP_NAME & " " & APP_VERSION & " commit of the staged rows started", _
            findingCode:="IMPORT-COMMIT-STARTED"
        Outcome = CommitStagedRows()
    'Clear the outputs when an input sheet may have changed, and log the outcome
        If Left$(Outcome, Len(RESULT_COMMITTED)) = RESULT_COMMITTED Then
            ClearResultSheets RESULTS_NOTE, False
            LogMessage "INFO", "CommitStaging", Outcome & "; the outputs were cleared", _
                findingCode:="IMPORT-COMMIT-FINISHED"
        Else
            Rollback = OutcomeField(Outcome, "rollback")
            If Len(Rollback) > 0 And Rollback <> "NONE" And Rollback <> "VERIFIED" Then ClearResultSheets RESULTS_NOTE, True
            LogMessage "ERROR", "CommitStaging", "The commit failed: " & Outcome, findingCode:="IMPORT-COMMIT-FAILED"
        End If
    'Write the lines of the log to the Log sheet
        WriteLog

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
CleanUp:
    'Log an error, close the window, restore the settings and mark the workbook idle
        On Error Resume Next
        If ErrorNumber <> 0 Then
            If Len(Outcome) = 0 Then
                Outcome = "RESULT=FAILED; error=" & ErrorDescription & "; rollback=NONE"
            Else
                Outcome = Outcome & "; error=" & ErrorDescription
            End If
            LogMessage "ERROR", "CommitStaging", "The commit failed: " & Outcome, findingCode:="IMPORT-COMMIT-FAILED"
            If Opened Then WriteLog
        End If
        If Opened Then EndWrite
        If Captured Then RestoreSettings SavedScreen, SavedCalculation
        If Marked Then SetBusy False
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        ExecuteStagingCommit = Outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error and resume at the cleanup
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        Resume CleanUp

End Function

Private Function OutcomeField(ByVal outcome As String, ByVal fieldName As String) As String

'
'-------------------------------------------------------------------------------
'                        READ A FIELD OF AN OUTCOME LINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a field of an outcome line such as
'   RESULT=INVALID; errors=2; first=CODE|Sheet!A1.
'
' WHY THIS EXISTS
'   The message of a command shows the counts of the outcome its silent twin returns.
'
' INPUTS
'   outcome
'     Outcome line, fields separated by "; "
'
'   fieldName
'     Name of the field, without the equals sign
'
' RETURNS
'   The value, or an empty text when the field is absent.
'
' BEHAVIOR
'   Splits the line on "; " and returns the text after the first equals sign of the
'   field with that name.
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
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.OutcomeField"

    Dim Fields                  As Variant      'Fields of the line
    Dim FieldIndex              As Long         'Field being compared

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Find the field by its name
        Fields = Split(outcome, "; ")
        For FieldIndex = LBound(Fields) To UBound(Fields)
            If Left$(CStr(Fields(FieldIndex)), Len(fieldName) + 1) = fieldName & "=" Then
                OutcomeField = Mid$(CStr(Fields(FieldIndex)), Len(fieldName) + 2)
                Exit Function
            End If
        Next FieldIndex

End Function

Public Sub ClearAllStaging()

'
'-------------------------------------------------------------------------------
'                         EMPTY EVERY CSV IMPORT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the six Import_ sheets, without a dialog.
'
' WHY THIS EXISTS
'   A staged file stays on its Import_ sheet until another file of the kind
'   replaces it. This command drops every staged file and leaves the input sheets,
'   the outputs and Log as they are (#671).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Empties every Import_ sheet with its file name, time, count and fingerprints
'   (ClearStaging), which leaves its status EMPTY, frees the records of a CSV file
'   still in memory (ClearCsvResult) and asks the ribbon to read its states again.
'
' ERROR POLICY
'   Raises what ClearStaging raises; the sheets emptied before the error stay
'   empty.
'
' DEPENDENCIES
'   ClearStaging (CORE_Staging); ClearCsvResult (CORE_CsvReader); CSV_KINDS,
'   CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   ClearAllStagingAsked runs it after a confirmation.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearAllStaging"

    Dim Kinds                   As Variant      'Kinds of CSV file, one Import_ sheet each
    Dim KindIndex               As Long         'Index in Kinds

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Empty every Import_ sheet and free the records of a file still in memory
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            ClearStaging CStr(Kinds(KindIndex))
        Next KindIndex
        ClearCsvResult
    'The Import_ sheets are empty: the ribbon asks again which commands can run
        On Error Resume Next
        If Not mRibbon Is Nothing Then mRibbon.Invalidate
        On Error GoTo 0

End Sub

Public Sub ClearAllStagingAsked()

'
'-------------------------------------------------------------------------------
'               EMPTY EVERY CSV IMPORT SHEET AFTER A CONFIRMATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs ClearAllStaging after the person confirms.
'
' WHY THIS EXISTS
'   The command deletes staged rows that may not be kept anywhere else, so the
'   ribbon asks first, with Cancel as the default button, as the other commands that
'   delete data do (#599, #671).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for a confirmation that names what is deleted and what stays, and runs
'   ClearAllStaging when it is given.
'
' ERROR POLICY
'   Raises what ClearAllStaging raises.
'
' DEPENDENCIES
'   ClearAllStaging, APP_NAME.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearAllStagingAsked"

'-------------------------------------------------------------------------------
' ASK AND RUN
'-------------------------------------------------------------------------------
    'Ask first: vbOKCancel + vbExclamation + vbDefaultButton2, so Cancel is the default, and 1 is vbOK
        If MsgBox("Clear CSV import deletes the rows of the six Import_ sheets. " & _
            "The input sheets, the outputs, the settings and the parameters stay. Continue?", 305, APP_NAME) = 1 Then ClearAllStaging

End Sub

Public Sub ClearStagingSheet()

'
'-------------------------------------------------------------------------------
'                       EMPTY THE CSV IMPORT SHEET SHOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the Import_ sheet whose Clear import button was clicked, after a
'   confirmation.
'
' WHY THIS EXISTS
'   A file loaded by mistake is dropped from its own sheet without touching the
'   files staged on the other five (#671). One macro serves the six sheets: a click
'   makes the sheet of the button the active one.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the clicked button and does nothing more while another
'   operation holds the workbook or in a silent run, which opens no dialog. Takes
'   the kind from the name of the active sheet and does nothing on a sheet that is
'   not an Import_ sheet. Asks for a confirmation with Cancel as the default button,
'   then empties the sheet with ClearStaging, frees the records of a CSV file still
'   in memory and asks the ribbon to read its states again.
'
' ERROR POLICY
'   An error of the clear is shown as a message; the sheet may be left partly
'   emptied.
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked; StagingSheetName, ClearStaging (CORE_Staging);
'   ClearCsvResult (CORE_CsvReader); CSV_KINDS, CSV_LIST_SEPARATOR
'   (CORE_CsvSchema); APP_NAME (CORE_Config).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearStagingSheet"

    Dim SheetName               As String       'Name of the active sheet
    Dim Kind                    As String       'Kind of the sheet, or empty
    Dim Kinds                   As Variant      'Kinds of CSV file, one Import_ sheet each
    Dim KindIndex               As Long         'Index in Kinds

'-------------------------------------------------------------------------------
' FIND THE SHEET
'-------------------------------------------------------------------------------
    'Show the press; a silent run opens no dialog
        PressFeedback
        If ButtonBlocked() Then Exit Sub
        If mSilent Then Exit Sub
    'Find the kind whose Import_ sheet is the active one
        SheetName = CStr(Application.ActiveSheet.Name)
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For KindIndex = LBound(Kinds) To UBound(Kinds)
            If StrComp(StagingSheetName(CStr(Kinds(KindIndex))), SheetName, BINARY_COMPARE) = 0 Then
                Kind = CStr(Kinds(KindIndex))
            End If
        Next KindIndex
        If Len(Kind) = 0 Then Exit Sub

'-------------------------------------------------------------------------------
' ASK AND CLEAR
'-------------------------------------------------------------------------------
    'Ask first: vbOKCancel + vbExclamation + vbDefaultButton2, so Cancel is the default, and 1 is vbOK
        If MsgBox("Clear import deletes the rows of " & SheetName & ". " & _
            "The other Import_ sheets and the input sheets stay. Continue?", 305, APP_NAME) <> 1 Then Exit Sub
    'Route errors to the handler
        On Error GoTo Failed 'Only the clear is handled; style-ignore: OnErrorInit
    'Empty the sheet and free the records of a file still in memory
        ClearStaging Kind
        ClearCsvResult
    'The status of the sheet changed: the ribbon asks again which commands can run
        If Not mRibbon Is Nothing Then mRibbon.Invalidate

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Say why the clear failed
        MsgBox "Clear import failed: " & Err.Description, vbCritical, APP_NAME

End Sub

Public Sub GoToSheet(ByVal sheetName As String)

'
'-------------------------------------------------------------------------------
'                                 GO TO A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Activates a sheet of this workbook.
'
' WHY THIS EXISTS
'   The Go to menu of the ribbon opens any sheet, as the navigation bar does (#346).
'
' INPUTS
'   sheetName
'     Name of the sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Activates the sheet.
'
' ERROR POLICY
'   A sheet that does not exist is ignored (On Error Resume Next).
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
'   2026-12-04
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.GoToSheet"

'-------------------------------------------------------------------------------
' ACTIVATE
'-------------------------------------------------------------------------------
    'Activate the sheet, ignoring a name that is not a sheet
        On Error Resume Next
        ThisWorkbook.Worksheets(sheetName).Activate
        On Error GoTo 0

End Sub

Public Sub ToggleNavigationBar()

'
'-------------------------------------------------------------------------------
'                    TOGGLE THE NAVIGATION BAR FROM A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows the navigation bar when it is hidden and hides it when it is shown.
'
' WHY THIS EXISTS
'   The two triangles in B1 of every sheet run it (#353), as the toggle of the ribbon does
'   through Ribbon_ToggleNav.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the clicked triangle pressed (PressFeedback), then asks
'   SetNavigationVisible for the state the bar is not in and asks the ribbon to
'   read its states again, so that its toggle follows the triangle.
'
' ERROR POLICY
'   The ribbon refresh ignores errors (On Error Resume Next).
'
' DEPENDENCIES
'   PressFeedback, ButtonBlocked; SetNavigationVisible, NavigationVisible (M_Setup).
'
' NOTES
'   A run, or another click still shown pressed, holds the workbook: the
'   triangle then does nothing.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' TOGGLE
'-------------------------------------------------------------------------------
    'Show the clicked triangle pressed for an instant
        PressFeedback
    'Do nothing while another click or a run holds the workbook
        If ButtonBlocked() Then Exit Sub
    'Ask for the state the bar is not in
        SetNavigationVisible Not NavigationVisible()
    'Refresh the ribbon, ignoring errors
        On Error Resume Next
        If Not mRibbon Is Nothing Then mRibbon.Invalidate
        On Error GoTo 0

End Sub

'
'-------------------------------------------------------------------------------
'
'                      PRESSED LOOK AND SILENT MODE (#436)
'
'-------------------------------------------------------------------------------
'

Public Sub PressFeedback()

'
'-------------------------------------------------------------------------------
'                        SHOW THE CLICKED BUTTON PRESSED
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows the clicked button pressed for an instant and draws it back before the
'   operation starts.
'
' WHY THIS EXISTS
'   A click on a sheet button gave no sign that it was taken until the
'   operation had finished (#436).
'
' INPUTS
'   None. The clicked shape is read from Application.Caller.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing in silent mode, or when it runs inside the wait of another
'   press. Otherwise finds the clicked shape (ClickedShape), marks a press in
'   progress (mPressing), lets VBA change a shape of a sheet whose protection
'   for the interface only was lost when the workbook was saved
'   (AllowShapeChanges), presses it (PressShape), holds it for PRESS_HOLD_SECONDS,
'   releases it (ReleaseShape) and waits PRESS_REDRAW_SECONDS, in which
'   Excel draws it back (Hold lets Excel work), so that the button is drawn
'   back before the operation starts and a long run never leaves it pressed. A macro run from
'   code, from Alt+F8 or by Application.Run has no clicked shape: nothing is
'   pressed.
'
' ERROR POLICY
'   Never stops the operation: an error releases the shape and returns.
'
' DEPENDENCIES
'   ClickedShape, PressShape, ReleaseShape, Hold; AllowShapeChanges (CORE_Sheet).
'
' NOTES
'   The first statement of every button macro; the second is ButtonBlocked.
'   The waits let Excel handle other clicks (DoEvents), so a second click
'   during the press runs its macro inside this one: mPressing makes that
'   macro stop at ButtonBlocked. Sheets protected for the interface only let
'   VBA move a shape and change its fill. The press puts back the place and
'   fill it changed, so it puts back ThisWorkbook.Saved too: a click on a
'   triangle, which only shows or hides the bar, asks for no save on closing.
'   Excel has no Application.ScreenRefresh
'   (a Word method): the waits are what let Excel draw the shape.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.PressFeedback"

    Dim Target                  As Object       'The clicked shape, or Nothing
    Dim WasSaved                As Boolean      'ThisWorkbook.Saved before the press
    Dim SavedKept               As Boolean      'True once WasSaved holds the flag

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler, which puts the shape back
        On Error GoTo FeedbackFailed

'-------------------------------------------------------------------------------
' PRESS AND RELEASE
'-------------------------------------------------------------------------------
    'Press, hold, release and redraw the clicked shape, unless in silent mode or inside another press
        If Not mSilent And Not mPressing Then
            Set Target = ClickedShape()
            If Not Target Is Nothing Then
                mPressing = True
                WasSaved = ThisWorkbook.Saved
                SavedKept = True
                AllowShapeChanges Target.Parent
                PressShape Target
                Hold PRESS_HOLD_SECONDS
                ReleaseShape
                Hold PRESS_REDRAW_SECONDS
                ThisWorkbook.Saved = WasSaved
                mPressing = False
            End If
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Set Target = Nothing
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
FeedbackFailed:
    'Put the shape back and let the operation go on
        On Error Resume Next 'The feedback is best effort; style-ignore: ErrorCapture
        mPressing = False
        ReleaseShape
        If SavedKept Then ThisWorkbook.Saved = WasSaved
        Set Target = Nothing

End Sub

Public Sub PressShape(ByVal target As Object)

'
'-------------------------------------------------------------------------------
'                                PRESS ONE SHAPE
'-------------------------------------------------------------------------------
' PURPOSE
'   Moves a shape PRESS_OFFSET_POINTS down and to the right and changes its fill,
'   after remembering its place and fill.
'
' WHY THIS EXISTS
'   PressFeedback presses the clicked button with it; it is public so that a
'   test can look at a pressed shape.
'
' INPUTS
'   target
'     The shape to press
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Releases the shape pressed before, if any, so that only one is pressed at a
'   time, then moves the shape and gives it PressedColor of its fill.
'
' ERROR POLICY
'   Raises: PressFeedback catches and releases.
'
' DEPENDENCIES
'   ReleaseShape, PressedColor.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.PressShape"

'-------------------------------------------------------------------------------
' PRESS
'-------------------------------------------------------------------------------
    'Release the shape pressed before, then remember this one, its place and fill
        ReleaseShape
        Set mPressedShape = target
        mPressedLeft = target.Left
        mPressedTop = target.Top
        mPressedFill = target.Fill.ForeColor.RGB
    'Move it down and to the right and change its fill
        target.Left = mPressedLeft + PRESS_OFFSET_POINTS
        target.Top = mPressedTop + PRESS_OFFSET_POINTS
        target.Fill.ForeColor.RGB = PressedColor(mPressedFill)

End Sub

Public Sub ReleaseShape()

'
'-------------------------------------------------------------------------------
'                               RELEASE THE SHAPE
'-------------------------------------------------------------------------------
' PURPOSE
'   Puts the pressed shape back in its place and its fill.
'
' WHY THIS EXISTS
'   PressFeedback releases the clicked button with it; it is public so that a
'   test can release a shape it pressed.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing when no shape is pressed. Otherwise forgets the shape first,
'   so that an error while restoring it does not leave it to be restored again,
'   then restores its place and fill.
'
' ERROR POLICY
'   Raises: PressFeedback catches.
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
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ReleaseShape"

    Dim Target                  As Object       'The shape to put back

'-------------------------------------------------------------------------------
' RELEASE
'-------------------------------------------------------------------------------
    'Leave when no shape is pressed
        If mPressedShape Is Nothing Then Exit Sub
    'Forget the shape, then put back its place and fill
        Set Target = mPressedShape
        Set mPressedShape = Nothing
        Target.Left = mPressedLeft
        Target.Top = mPressedTop
        Target.Fill.ForeColor.RGB = mPressedFill
        Set Target = Nothing

End Sub

Public Function ButtonBlocked() As Boolean

'
'-------------------------------------------------------------------------------
'                       TELL A BUTTON MACRO TO DO NOTHING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True while a button is shown pressed or a run is in progress.
'
' WHY THIS EXISTS
'   The wait of a press lets Excel run the macro of a second click inside the
'   first one, before the first operation starts (#436). Without this check the
'   second operation would run first and the first one after it.
'
' INPUTS
'   None
'
' RETURNS
'   mPressing Or mBusy.
'
' BEHAVIOR
'   Reads the state; changes nothing.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The second statement of every button macro, right after PressFeedback.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Blocked while a press or a run holds the workbook
        ButtonBlocked = mPressing Or mBusy

End Function

Public Sub SetSilentMode(ByVal silent As Boolean)

'
'-------------------------------------------------------------------------------
'                              SET THE SILENT MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Turns the silent mode of the button macros on or off.
'
' WHY THIS EXISTS
'   The acceptance checks run a button macro as a click runs it; in silent mode
'   it opens no message box and presses nothing.
'
' INPUTS
'   silent
'     True to turn the silent mode on
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the mode.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A test that turns it on turns it off again, also when it fails.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET
'-------------------------------------------------------------------------------
    'Store the mode
        mSilent = silent

End Sub

Public Function SilentMode() As Boolean

'
'-------------------------------------------------------------------------------
'                            RETURN THE SILENT MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True while the silent mode is on.
'
' WHY THIS EXISTS
'   A button macro in another module asks it before it shows a message.
'
' INPUTS
'   None
'
' RETURNS
'   True while the silent mode is on.
'
' BEHAVIOR
'   Returns the stored mode.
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
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored mode
        SilentMode = mSilent

End Function

Public Sub ShowMessageLater(ByVal messageText As String, ByVal messageStyle As Long)

'
'-------------------------------------------------------------------------------
'                  SHOW A MESSAGE ONCE THE MACRO HAS RETURNED
'-------------------------------------------------------------------------------
' PURPOSE
'   Opens a message box once the button macro that asks for it has returned.
'
' WHY THIS EXISTS
'   A message box opened in the macro that moved a button leaves the button
'   drawn pressed while the box is open, whatever redraw is asked for before it
'   (#436). Excel draws the button back only once the macro has returned and
'   Excel has been idle; a box scheduled for at once can still open first.
'
' INPUTS
'   messageText
'     The text of the message
'
'   messageStyle
'     The buttons and icon of the message box, as MsgBox takes them
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing in silent mode. Otherwise keeps the message and asks Excel,
'   through Application.OnTime, to run ShowPendingMessage of this workbook at
'   the first whole second at least MESSAGE_DELAY_SECONDS after the macro asked
'   for it, which leaves Excel idle long enough to draw the button back.
'
' ERROR POLICY
'   A host that refuses OnTime shows the message at once.
'
' DEPENDENCIES
'   ShowPendingMessage, CancelMessageTimer, PendingMessageMacro.
'
' NOTES
'   The time is kept in mMessageAt, so that Auto_Close can cancel the message
'   with the same time and macro, as OnTime requires.
'   OnTime rounds its time to the closest second, so a time 0.25 s ahead could
'   round back to a second already past and run at once; a whole second needs
'   no rounding, and the wait is 0.25 to 1.25 s. The time is today's date plus
'   the seconds of Timer, so a schedule just before midnight falls on the next
'   day.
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
    Const PROC_NAME             As String = "M_Main.ShowMessageLater"

'-------------------------------------------------------------------------------
' KEEP AND SCHEDULE
'-------------------------------------------------------------------------------
    'Show nothing in silent mode
        If mSilent Then Exit Sub
    'Cancel a message still waiting, so that only one is scheduled
        CancelMessageTimer
    'Keep the message for ShowPendingMessage
        mPendingText = messageText
        mPendingStyle = messageStyle
    'Ask Excel to show it a moment after the macro has returned; show it at once if that fails
        On Error GoTo ShowAtOnce 'Only the schedule is handled; style-ignore: OnErrorInit
        mMessageAt = Date + (Int(Timer + MESSAGE_DELAY_SECONDS) + 1) / SECONDS_PER_DAY
        Application.OnTime mMessageAt, PendingMessageMacro()

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ShowAtOnce:
    'Show the message now
        On Error GoTo 0 'Shows the message at once; style-ignore: ErrorCapture
        mMessageAt = 0
        ShowPendingMessage

End Sub

Public Sub ShowPendingMessage()

'
'-------------------------------------------------------------------------------
'                        SHOW THE MESSAGE KEPT FOR LATER
'-------------------------------------------------------------------------------
' PURPOSE
'   Opens the message box that ShowMessageLater kept.
'
' WHY THIS EXISTS
'   Application.OnTime runs a macro by name, so this procedure is public; it is
'   not a command of its own.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Takes the kept message and forgets it and its time, then shows it, if there
'   was one.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   APP_NAME (CORE_Config).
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
    Const PROC_NAME             As String = "M_Main.ShowPendingMessage"

    Dim MessageText             As String       'The kept message

'-------------------------------------------------------------------------------
' SHOW
'-------------------------------------------------------------------------------
    'Take the message and forget it, then show it
        MessageText = mPendingText
        mPendingText = vbNullString
        mMessageAt = 0
        If Len(MessageText) > 0 Then MsgBox MessageText, mPendingStyle, APP_NAME

End Sub

Private Sub Auto_Close()

'
'-------------------------------------------------------------------------------
'                CANCEL THE END MESSAGE WHEN THE WORKBOOK CLOSES
'-------------------------------------------------------------------------------
' PURPOSE
'   Cancels the end message that ShowMessageLater scheduled and that has not
'   opened yet.
'
' WHY THIS EXISTS
'   A workbook closed in the second between the end of a run and its message
'   would leave the timer of Application.OnTime behind; while Excel stays open
'   with another workbook, Excel would open this workbook again to run
'   ShowPendingMessage.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Excel runs it when the user closes the workbook. Cancels the scheduled
'   message, if there is one, and forgets it.
'
' ERROR POLICY
'   Never raises: a timer that has already run or that Excel no longer knows
'   is ignored.
'
' DEPENDENCIES
'   CancelMessageTimer.
'
' NOTES
'   Private, so that it is not listed among the macros; Excel runs it all the
'   same. A close that the user then cancels drops the message.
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
    Const PROC_NAME             As String = "M_Main.Auto_Close"

'-------------------------------------------------------------------------------
' CANCEL
'-------------------------------------------------------------------------------
    'Cancel the scheduled message and forget it
        CancelMessageTimer
        mPendingText = vbNullString

End Sub

Private Sub CancelMessageTimer()

'
'-------------------------------------------------------------------------------
'                         CANCEL THE SCHEDULED MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Cancels the call of ShowPendingMessage that ShowMessageLater scheduled.
'
' INPUTS
'   None. Reads mMessageAt.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing when no message is scheduled. Otherwise cancels the call with
'   the same time and macro that scheduled it and forgets the time.
'
' ERROR POLICY
'   Never raises: a timer that has already run or that Excel no longer knows
'   is ignored.
'
' DEPENDENCIES
'   PendingMessageMacro.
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
    Const PROC_NAME             As String = "M_Main.CancelMessageTimer"

'-------------------------------------------------------------------------------
' CANCEL
'-------------------------------------------------------------------------------
    'Do nothing when no message is scheduled
        If mMessageAt = 0 Then Exit Sub
    'Cancel the call, ignoring a timer that has already run, and forget its time
        On Error Resume Next
        Application.OnTime mMessageAt, PendingMessageMacro(), , False
        On Error GoTo 0
        mMessageAt = 0

End Sub

Private Function PendingMessageMacro() As String

'
'-------------------------------------------------------------------------------
'                       NAME THE MACRO OF THE END MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns ShowPendingMessage of this workbook as Application.OnTime takes it.
'
' INPUTS
'   None
'
' RETURNS
'   'Workbook name'!ShowPendingMessage, with each apostrophe of the name
'   doubled.
'
' ERROR POLICY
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
    Const PROC_NAME             As String = "M_Main.PendingMessageMacro"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Quote the workbook name for OnTime
        PendingMessageMacro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ShowPendingMessage"

End Function

Private Function ClickedShape() As Object

'
'-------------------------------------------------------------------------------
'                            FIND THE CLICKED SHAPE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the shape whose click started the macro, or Nothing.
'
' WHY THIS EXISTS
'   PressFeedback needs the shape to press. A click on a shape inside a group
'   gives the name of the member, not of the group, so a search of the sheet
'   alone would miss it.
'
' INPUTS
'   None. Reads Application.Caller and the shapes of the active sheet.
'
' RETURNS
'   The clicked shape; Nothing when the macro was not started by a click on a
'   shape of the active sheet, or when the caller is a whole group.
'
' BEHAVIOR
'   Reads the name of the caller and returns Nothing when there is none. Looks
'   for a shape of that name on the active sheet, then among the members of
'   each group, and returns it unless it is a whole group.
'
' ERROR POLICY
'   An error value or an unknown name returns Nothing.
'
' DEPENDENCIES
'   Application.Caller, MSO_GROUP.
'
' NOTES
'   For a shape inside a group, Application.Caller is the name of the member,
'   so the members of each group are searched too.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClickedShape"

    Dim ShapeName               As String       'Name the caller gives, or empty
    Dim Item                    As Object       'Shape of the active sheet being searched
    Dim Found                   As Object       'Shape with that name, or Nothing

'-------------------------------------------------------------------------------
' READ THE CALLER
'-------------------------------------------------------------------------------
    'Read the name of the caller; an error value leaves it empty
        On Error Resume Next
        ShapeName = CStr(Application.Caller)
        On Error GoTo 0
        If Len(ShapeName) = 0 Then Exit Function

'-------------------------------------------------------------------------------
' FIND THE SHAPE
'-------------------------------------------------------------------------------
    'Look for it among the shapes of the active sheet, then among the members of each group
        On Error Resume Next
        Set Found = Application.ActiveSheet.Shapes(ShapeName)
        On Error GoTo 0
        If Found Is Nothing Then
            For Each Item In Application.ActiveSheet.Shapes
                If Item.Type = MSO_GROUP Then
                    On Error Resume Next
                    Set Found = Item.GroupItems(ShapeName)
                    On Error GoTo 0
                    If Not Found Is Nothing Then Exit For
                End If
            Next Item
        End If
    'Return it, unless it is a whole group: a group is not a button
        If Not Found Is Nothing Then
            If Found.Type <> MSO_GROUP Then Set ClickedShape = Found
        End If
    'Release the object reference
        Set Found = Nothing

End Function

Private Function PressedColor(ByVal fillColor As Long) As Long

'
'-------------------------------------------------------------------------------
'                          RETURN THE COLOR OF A PRESS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the fill of a pressed shape: lighter than a dark fill, darker than a
'   light one.
'
' INPUTS
'   fillColor
'     The fill of the shape, as an RGB Long
'
' RETURNS
'   The fill 30% of the way to white when its brightness is below 128,
'   otherwise 18% of the way to black.
'
' ERROR POLICY
'   None
'
' NOTES
'   The brightness weighs red, green and blue 299, 587 and 114 per thousand.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.PressedColor"

    Dim Red                     As Long         'Red of the fill, 0 to 255
    Dim Green                   As Long         'Green of the fill, 0 to 255
    Dim Blue                    As Long         'Blue of the fill, 0 to 255

'-------------------------------------------------------------------------------
' COMPUTE
'-------------------------------------------------------------------------------
    'Split the fill into its three components
        Red = fillColor And 255
        Green = (fillColor \ 256) And 255
        Blue = (fillColor \ 65536) And 255
    'Lighten a dark fill and darken a light one
        If (Red * 299 + Green * 587 + Blue * 114) \ 1000 < 128 Then
            PressedColor = RGB(Red + (255 - Red) * 3 \ 10, Green + (255 - Green) * 3 \ 10, Blue + (255 - Blue) * 3 \ 10)
        Else
            PressedColor = RGB(Red * 82 \ 100, Green * 82 \ 100, Blue * 82 \ 100)
        End If

End Function

Private Sub Hold(ByVal seconds As Double)

'
'-------------------------------------------------------------------------------
'                                 WAIT A MOMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Waits the given seconds and lets Excel draw meanwhile.
'
' INPUTS
'   seconds
'     How long to wait
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   None
'
' NOTES
'   Timer restarts at midnight: a wait across it ends there.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.Hold"

    Dim StartTime               As Double       'Timer when the wait started

'-------------------------------------------------------------------------------
' WAIT
'-------------------------------------------------------------------------------
    'Let Excel draw until the time has passed or Timer restarts
        StartTime = Timer
        Do While Timer >= StartTime And Timer - StartTime < seconds
            DoEvents
        Loop

End Sub

'
'-------------------------------------------------------------------------------
'
'                                      RUN
'
'-------------------------------------------------------------------------------
'

Private Function ExecuteRun() As Boolean

'
'-------------------------------------------------------------------------------
'                                 EXECUTE A RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs SBM, DRC and RRAO with Excel prepared for speed, and puts Excel back
'   as it was.
'
' WHY THIS EXISTS
'   RunFRTB, RunFRTB_Silent and the tests share one run, with one place that
'   restores the Excel settings
'   and the protection after a success and after a failure.
'
' INPUTS
'   None
'
' RETURNS
'   True when the run finished without error.
'
' BEHAVIOR
'   In order:
'     - marks the run busy and captures the screen updating and calculation
'     settings
'     - opens a write window, clears the outputs and empties the log kept in
'     memory
'     - loads the parameters and logs the treatments that COM_SPOT_TENOR and
'     OFFSHORE_CCY_MAP choose (RUN-TREATMENT, #669)
'     - runs SBM, DRC and RRAO, each on the rows of its input sheets that ReadInputRows returns, writes Out_Buckets and
'     Out_RiskClass (WriteSbmBucketOutput, WriteSbmRiskClassOutput) after the
'     SBM, Out_DRC (WriteDrcOutput) after the DRC and Out_DRC_SEC
'     (WriteDrcSecOutput) after the securitization DRC, calculates the total
'     (RunTotal), writes Out_Summary and Results (WriteSummaryOutput,
'     WriteResultsOutput) and writes the lines of the log to the Log sheet
'     (WriteLog), then keeps the fingerprint of what the run read and shows the
'     outputs as current (WriteRunFingerprint, WriteOutputsState, #596)
'     - on an error, stores it in the status, logs it, writes the lines of the
'     log and clears the result sheets again
'     - closes the write window, restores the settings and marks the run idle
'
' ERROR POLICY
'   Does not raise. The error is stored in the status and logged; the cleanup
'   ignores its own errors.
'
' DEPENDENCIES
'   CORE_Params, CORE_SBM, CORE_DRC, CORE_RRAO, CORE_Total, CORE_Util,
'   CORE_Sheet, CORE_Input and CORE_Output, and the helpers of this module for the Excel
'   settings, the busy state and the clearing of the outputs.
'
' NOTES
'   The error handler resumes at CleanUp, the label that the success path falls
'   into.
'
'   The findings stay in memory until WriteLog writes them (#475); an error of
'   that write is an error of the run.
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
    Const PROC_NAME             As String = "M_Main.ExecuteRun"

    Dim SavedScreen             As Boolean       'ScreenUpdating before the run
    Dim SavedCalculation        As Long          'Calculation mode before the run
    Dim Captured                As Boolean       'True once both were read
    Dim Opened                  As Boolean       'True once the write window is open
    Dim ErrorNumber             As Long          'Primary error; 0 for none
    Dim ErrorDescription        As String        'Description of the primary error
    Dim ParameterTables         As Variant       'Tables of Control and the P_* sheets
    Dim InputRows               As Variant       'Rows of In_DRC, In_DRC_SEC and In_RRAO, read for their calculation module
    Dim InputCount              As Long          'Number of those rows
    Dim DeltaRows               As Variant       'Rows of In_Delta
    Dim DeltaCount              As Long          'Number of those rows
    Dim VegaRows                As Variant       'Rows of In_Vega
    Dim VegaCount               As Long          'Number of those rows
    Dim CurvatureRows           As Variant       'Rows of In_Curvature, with the flag of each row resolved
    Dim CurvatureCount          As Long          'Number of those rows

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' RUN
'-------------------------------------------------------------------------------
    'Mark the run busy and capture the Excel settings
        SetBusy True
        CaptureSettings SavedScreen, SavedCalculation, Captured
    'Open the write window; the sheets are protected (#349)
        BeginWrite
        Opened = True
    'Clear the outputs first, so that no earlier results survive a failure
        ExecuteClear
    'Log the start, load the parameters and run the three engines
        ResetLog
        LogMessage "INFO", "RunFRTB", APP_NAME & " " & APP_VERSION & " started", findingCode:="RUN-STARTED"
        ParameterTables = ReadParameterTables(ParameterTableNames())
        LoadAllParameters ParameterTables
    'Log the treatments the run uses (#669)
        LogMessage "INFO", "RunFRTB", TreatmentNote(), findingCode:="RUN-TREATMENT"
    'Report each parameter that differs from its delivered value (#534)
        CompareDeliveredParameters ParameterTables, ReadParameterTables(DeliveredTableNames())
        DeltaRows = ReadInputRows(SH_IN_DELTA, SBM_DELTA_COLUMNS, DeltaCount)
        VegaRows = ReadInputRows(SH_IN_VEGA, SBM_VEGA_COLUMNS, VegaCount)
        CurvatureRows = ReadInputRows(SH_IN_CURV, SBM_CURV_COLUMNS, CurvatureCount, SBM_CURV_FLAG_COLUMN)
        RunSBM DeltaRows, DeltaCount, VegaRows, VegaCount, CurvatureRows, CurvatureCount
        WriteSbmBucketOutput
        WriteSbmRiskClassOutput
        InputRows = ReadInputRows(SH_IN_DRC, DRC_INPUT_COLUMNS, InputCount)
        RunDRC InputRows, InputCount
        WriteDrcOutput
        InputRows = ReadInputRows(SH_IN_DRC_SEC, DRC_SEC_INPUT_COLUMNS, InputCount)
        RunDrcSec InputRows, InputCount
        WriteDrcSecOutput
        InputRows = ReadInputRows(SH_IN_RRAO, RRAO_INPUT_COLUMNS, InputCount)
        RunRRAO InputRows, InputCount
    'Calculate the total, write the summary and the results and record the status
        RunTotal
        WriteSummaryOutput
        WriteResultsOutput
        LogMessage "INFO", "RunFRTB", "Finished with " & LogErrorCount() & " error(s) and " & LogWarningCount() & _
            " warning(s)", findingCode:="RUN-FINISHED"
    'Write the lines of the log to the Log sheet
        WriteLog
    'Keep the fingerprint of what the run read and show the outputs as current (#596)
        WriteRunFingerprint RunFingerprint(ParameterTables, ParameterTableNames())
        WriteOutputsState OUTPUTS_CURRENT
        mLastStatus = "OK"

'-------------------------------------------------------------------------------
' CLEAN UP
'-------------------------------------------------------------------------------
CleanUp:
    'Store and log an error, then drop the rows written before it
        On Error Resume Next
        If ErrorNumber <> 0 Then
            mLastStatus = "Error " & ErrorNumber & ": " & ErrorDescription
            LogMessage "ERROR", "RunFRTB", mLastStatus, findingCode:="RUN-FAILED"
            WriteLog
            ClearResultSheets "Run failed (see the Log sheet): " & ErrorDescription, True
        End If
        If Opened Then EndWrite
        If Captured Then RestoreSettings SavedScreen, SavedCalculation
        SetBusy False
        On Error GoTo 0

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        ExecuteRun = (ErrorNumber = 0)
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Capture the error and resume at the cleanup
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        Resume CleanUp

End Function

Private Sub CaptureSettings(ByRef savedScreen As Boolean, ByRef savedCalculation As Long, ByRef captured As Boolean)

'
'-------------------------------------------------------------------------------
'                          CAPTURE THE EXCEL SETTINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the screen updating and calculation settings, then turns screen
'   updating off and calculation to manual.
'
' INPUTS
'   savedScreen, savedCalculation
'     Receive the settings before the change
'
'   captured
'     Receives True when both settings were read
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Best effort: a host without these properties leaves captured False.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CAPTURE
'-------------------------------------------------------------------------------
    'Read the settings, then prepare Excel for the run; ignore errors
        On Error Resume Next
        savedScreen = Application.ScreenUpdating
        savedCalculation = Application.Calculation
        captured = (Err.Number = 0)
        Err.Clear
        Application.ScreenUpdating = False
        Application.Calculation = XL_CALCULATION_MANUAL
        On Error GoTo 0

End Sub

Private Sub RestoreSettings(ByVal savedScreen As Boolean, ByVal savedCalculation As Long)

'
'-------------------------------------------------------------------------------
'                          RESTORE THE EXCEL SETTINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Puts the calculation mode and the screen updating back to the captured
'   values.
'
' INPUTS
'   savedScreen, savedCalculation
'     The values captured before the run
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESTORE
'-------------------------------------------------------------------------------
    'Restore the settings, ignoring errors
        On Error Resume Next
        Application.Calculation = savedCalculation
        Application.ScreenUpdating = savedScreen
        On Error GoTo 0

End Sub

'
'-------------------------------------------------------------------------------
'
'                                    REPORTS
'
'-------------------------------------------------------------------------------
'

Public Function OutputsState() As String

'
'-------------------------------------------------------------------------------
'                         TELL THE STATE OF THE OUTPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether the outputs still match what the workbook holds now.
'
' WHY THIS EXISTS
'   A change of an input, a setting or a parameter after a run leaves the outputs as
'   they were; the state says so (#596).
'
' INPUTS
'   None
'
' RETURNS
'   OUTPUTS_CURRENT when the fingerprint of the workbook is the one the last run kept;
'   OUTPUTS_OUT_OF_DATE when it differs, cannot be computed, or the outputs hold a
'   result without a fingerprint; OUTPUTS_NONE with no result.
'
' BEHAVIOR
'   Reads the fingerprint the last run kept. Without one, returns OUT OF DATE when
'   Out_Summary still has a TOTAL, as in a workbook run before #596, and NONE otherwise.
'   With one, reads the setting and parameter tables and compares RunFingerprint.
'
' ERROR POLICY
'   Does not raise: an error is OUT OF DATE.
'
' DEPENDENCIES
'   StoredRunFingerprint (CORE_Output); RunFingerprint (CORE_Staging);
'   ReadParameterTables (CORE_Input); ParameterTableNames (CORE_Params);
'   OutSummaryValue; OUTPUTS_* (CORE_Config).
'
' NOTES
'   It reads every input row and table once, so it runs on a command or when an output
'   sheet is shown, not on every change of a cell.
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
    Const PROC_NAME             As String = "M_Main.OutputsState"

    Dim Stored                  As String       'Fingerprint the last run kept
    Dim Total                   As Variant      'TOTAL of Out_Summary

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Treat any error as out of date
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'Without a fingerprint, a total left on Out_Summary cannot be trusted
        Stored = StoredRunFingerprint()
        If Len(Stored) = 0 Then
            Total = OutSummaryValue("TOTAL")
            If IsNumeric(Total) And Not IsEmpty(Total) Then
                OutputsState = OUTPUTS_OUT_OF_DATE
            Else
                OutputsState = OUTPUTS_NONE
            End If
            Exit Function
        End If
    'Compare the fingerprint of the workbook with the one of the run
        If RunFingerprint(ReadParameterTables(ParameterTableNames()), ParameterTableNames()) = Stored Then
            OutputsState = OUTPUTS_CURRENT
        Else
            OutputsState = OUTPUTS_OUT_OF_DATE
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'An error is out of date
        OutputsState = OUTPUTS_OUT_OF_DATE 'An error means out of date; style-ignore: ErrorCapture

End Function

Public Function RefreshOutputsState() As String

'
'-------------------------------------------------------------------------------
'                    CHECK AND SHOW THE STATE OF THE OUTPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the state of the outputs and shows it on Results and Out_Summary.
'
' WHY THIS EXISTS
'   The commands that change inputs or parameters, Export results and the display of
'   Results, Out_Summary or Cover (OutputSheetShown) and the opening of the workbook
'   (WorkbookOpened, #611) show the state as it is now (#596).
'
' INPUTS
'   None
'
' RETURNS
'   The state: OUTPUTS_CURRENT, OUTPUTS_OUT_OF_DATE or OUTPUTS_NONE.
'
' BEHAVIOR
'   While a run or a command holds the workbook, returns the state shown without a
'   check. Otherwise runs OutputsState and, when it differs from the state shown, writes
'   it in a write window.
'
' ERROR POLICY
'   Does not raise: an error of the write leaves the state shown as it was.
'
' DEPENDENCIES
'   OutputsState; ShownOutputsState, WriteOutputsState (CORE_Output); BeginWrite,
'   EndWrite (CORE_Sheet); mBusy.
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
    Const PROC_NAME             As String = "M_Main.RefreshOutputsState"

    Dim State                   As String       'State of the outputs now

'-------------------------------------------------------------------------------
' CHECK AND WRITE
'-------------------------------------------------------------------------------
    'Leave a busy workbook alone
        If mBusy Then
            RefreshOutputsState = ShownOutputsState()
            Exit Function
        End If
    'Check the state and write it when it changed
        State = OutputsState()
        If State <> ShownOutputsState() Then
            On Error Resume Next
            BeginWrite
            If Err.Number = 0 Then
                WriteOutputsState State
                EndWrite
            End If
            On Error GoTo 0
        End If
        RefreshOutputsState = State

End Function

Public Sub OutputSheetShown(ByVal sheetName As String)

'
'-------------------------------------------------------------------------------
'                 CHECK THE STATE WHEN AN OUTPUT SHEET IS SHOWN
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks and shows the state of the outputs when Results, Out_Summary or Cover is
'   shown.
'
' WHY THIS EXISTS
'   A value typed in a cell changes no command, so the state is checked when the
'   reader looks at the outputs (#596). Workbook_SheetActivate of the workbook module
'   calls it on every sheet that is shown.
'
' INPUTS
'   sheetName
'     Name of the sheet just shown
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For Results, Out_Summary and Cover, whose status reads the state on Out_Summary
'   (#611), runs RefreshOutputsState, which does nothing while a run or a command holds
'   the workbook; then calculates Cover when it is the sheet shown, since its
'   currency and its footer read Control, whose identity and currency can change
'   without a change of the state; ignores every other sheet.
'
' ERROR POLICY
'   Does not raise: an event handler must not stop the workbook.
'
' DEPENDENCIES
'   RefreshOutputsState; GetSheet (CORE_Sheet); SH_RESULTS, SH_OUT_SUMMARY, SH_COVER
'   (CORE_Config).
'
' NOTES
'   src/document/ThisWorkbook.cls holds the event handler; the build and the
'   synchronization write it into the workbook module. With manual calculation Excel
'   does not calculate Cover by itself; the calculation mode does not change (#600).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.OutputSheetShown"

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Only the three sheets that show the state, then the whole of Cover when it is shown
        On Error Resume Next
        If sheetName = SH_RESULTS Or sheetName = SH_OUT_SUMMARY Or sheetName = SH_COVER Then RefreshOutputsState
        If sheetName = SH_COVER Then GetSheet(SH_COVER).Calculate
        On Error GoTo 0

End Sub

Public Sub WorkbookOpened()

'
'-------------------------------------------------------------------------------
'                          SET UP THE WORKBOOK AT OPEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows the cover and hides its notice about disabled macros when the workbook opens
'   with macros enabled.
'
' WHY THIS EXISTS
'   Workbook_Open of the workbook module runs it (#611). The notice of Cover is a formula
'   on the workbook name NAME_MACROS_ENABLED, FALSE in every saved file: only code that
'   runs can set it to TRUE, so a reader who opens the file without macros sees it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps the Saved flag, activates Cover (Home in a workbook without it), sets the name
'   to TRUE, checks the state of the outputs that the status of Cover shows, since
'   activating the sheet that is already active raises no event, and gives the Saved
'   flag back, so that opening the workbook is not a change that asks to be saved.
'
' ERROR POLICY
'   Does not raise: an event handler must not stop the workbook.
'
' DEPENDENCIES
'   ActivateFirstSheet (M_Setup); SetMacrosEnabledName; RefreshOutputsState.
'
' NOTES
'   src/document/ThisWorkbook.cls holds the event handler.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.WorkbookOpened"

    Dim WasSaved                As Boolean      'The Saved flag of the workbook at open

'-------------------------------------------------------------------------------
' SET UP
'-------------------------------------------------------------------------------
    'Keep the Saved flag, show the cover and hide its notice
        On Error Resume Next
        WasSaved = ThisWorkbook.Saved
        ActivateFirstSheet
        SetMacrosEnabledName True
    'Check the state of the outputs that the status of the cover shows
        RefreshOutputsState
    'Give the Saved flag back
        ThisWorkbook.Saved = WasSaved
        On Error GoTo 0

End Sub

Public Sub WorkbookSaving()

'
'-------------------------------------------------------------------------------
'                   SHOW THE NOTICE OF THE COVER IN THE FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the workbook name NAME_MACROS_ENABLED to FALSE before the workbook is saved.
'
' WHY THIS EXISTS
'   Workbook_BeforeSave of the workbook module runs it (#611): every saved file shows the
'   notice of Cover until code that runs hides it again.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Does not raise: an event handler must not stop the save.
'
' DEPENDENCIES
'   SetMacrosEnabledName.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET THE NAME
'-------------------------------------------------------------------------------
    'Show the notice in the file about to be written
        SetMacrosEnabledName False

End Sub

Public Sub WorkbookSaved(ByVal success As Boolean)

'
'-------------------------------------------------------------------------------
'                      HIDE THE NOTICE OF THE COVER AGAIN
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the workbook name NAME_MACROS_ENABLED back to TRUE after the workbook is saved.
'
' WHY THIS EXISTS
'   Workbook_AfterSave of the workbook module runs it (#611): the workbook that stays open
'   runs its macros, so its cover hides the notice again.
'
' INPUTS
'   success
'     True when the save succeeded
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the name to TRUE and, after a save that succeeded, sets the Saved flag again, so
'   that the change of the name does not ask for another save.
'
' ERROR POLICY
'   Does not raise: an event handler must not stop the workbook.
'
' DEPENDENCIES
'   SetMacrosEnabledName.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET THE NAME
'-------------------------------------------------------------------------------
    'Hide the notice again and keep the workbook saved
        SetMacrosEnabledName True
        On Error Resume Next
        If success Then ThisWorkbook.Saved = True
        On Error GoTo 0

End Sub

Private Sub SetMacrosEnabledName(ByVal enabled As Boolean)

'
'-------------------------------------------------------------------------------
'                       SET THE NAME THAT THE COVER READS
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the workbook name NAME_MACROS_ENABLED to TRUE or FALSE and calculates Cover,
'   whose notice about disabled macros reads it.
'
' WHY THIS EXISTS
'   With manual calculation, Excel does not calculate a formula when a name it reads
'   changes: the notice would stay as it was at open, and a file saved without a
'   calculation could keep it hidden (#600).
'
' INPUTS
'   enabled
'     True hides the notice of Cover, False shows it
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next): a workbook built before the cover has no
'   such name and no Cover.
'
' DEPENDENCIES
'   SheetExists, GetSheet (CORE_Sheet); NAME_MACROS_ENABLED, SH_COVER (CORE_Config).
'
' NOTES
'   The calculation mode of the application does not change.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET THE NAME
'-------------------------------------------------------------------------------
    'Set the formula of the name and calculate the cover that reads it
        On Error Resume Next
        ThisWorkbook.Names(NAME_MACROS_ENABLED).RefersTo = IIf(enabled, "=TRUE", "=FALSE")
        If SheetExists(SH_COVER) Then GetSheet(SH_COVER).Calculate
        On Error GoTo 0

End Sub

Public Function OutSummaryValue(ByVal item As String) As Variant

'
'-------------------------------------------------------------------------------
'                             READ A SUMMARY VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of an Out_Summary item by name.
'
' WHY THIS EXISTS
'   Callers and tests read the capital figures by item name and not by row.
'
' INPUTS
'   item
'     Item name, compared without regard to case
'
' RETURNS
'   The value, or Empty when the item is not found.
'
' BEHAVIOR
'   Walks the rows of Out_Summary until the first blank item and returns the
'   value of the matching one.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   GetSheet, TableCell (CORE_Sheet); IsBlank (CORE_Util).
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
    Const PROC_NAME             As String = "M_Main.OutSummaryValue"

    Dim SummarySheet            As Object        'Out_Summary sheet
    Dim RowIndex                As Long          'Row being read

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Locate the sheet and return Empty unless the item is found
        Set SummarySheet = GetSheet(SH_OUT_SUMMARY)
        OutSummaryValue = Empty
        RowIndex = LAYOUT_FIRST_DATA_ROW

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Search the items for the name
        Do While Not IsBlank(TableCell(SummarySheet, RowIndex, 1).Value)
            If UCase$(CStr(TableCell(SummarySheet, RowIndex, 1).Value)) = UCase$(item) Then
                OutSummaryValue = TableCell(SummarySheet, RowIndex, 2).Value
                Exit Function
            End If
            RowIndex = RowIndex + 1
        Loop
    'Release the object reference
        Set SummarySheet = Nothing

End Function
