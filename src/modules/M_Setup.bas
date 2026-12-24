Attribute VB_Name = "M_Setup"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_Setup
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the workbook from an empty one: the cover (#611), every other sheet with the
'   K-FRTB-ASA frame (brand bar, title bar, subtitle, tab color), the default regulatory
'   parameters (CRR, EU profile),
'   a synthetic sample portfolio, the empty staging sheets of the CSV import, the buttons
'   and the expected results of the regression test.
'
' WHY THIS EXISTS
'   The macro-free template src/workbook/FRTB_Template.xlsx is this build saved without VBA;
'   FinishWorkbook adds the buttons and reapplies the view settings to a workbook opened
'   from it.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Rebuilds the sheets, parameters, sample data and expected values, adds the sheet buttons
'   and the navigation bars, and sets the tab colors and the window settings.
'
' ERROR POLICY
'   Formatting is best effort: a host that rejects a format property keeps the content and
'   skips the format. Content writes raise normally.
'
' DEPENDENCIES
'   CORE_Config for names, layout and palette; CORE_Sheet for sheet access, table
'   formatting and the write windows; CORE_Util for the conversions; CORE_CsvSchema and
'   CORE_Staging for the files and the sheets of the CSV import.
'
' NOTES
'   Excel VBA; also runs in LibreOffice Calc with VBA support for the automated tests. No
'   references beyond the defaults.
'
' PUBLIC SURFACE
'   BuildWorkbook: rebuild every sheet (overwrites the inputs), then FinishWorkbook.
'   FinishWorkbook: add the sheet buttons and window settings to a workbook opened from the
'   template.
'   AddNavigationBars: add the bar of links in column A of every sheet but Cover; Excel
'   only, because the bar is made of shapes (#347).
'   FirstScrollingRow: the first row below the frozen rows of a sheet (#674).
'   ActivateFirstSheet: activate Cover, or Home in a workbook built before it (#611).
'   ResetParameters, RestoreParameters: rewrite the P_* sheets and the settings of Control
'   with the delivered values; RestoreParameters returns a note for the person.
'   LoadSampleData: rewrite the In_* sheets with the sample portfolio.
'   ClearInputData: empty the data rows of the In_* sheets.
'   ClearTestActuals: write Test_Expected again without the comparison of the last
'   regression test (#599).
'   SetNavigationVisible, NavigationVisible: show, hide and read the navigation bar, for the
'   ribbon's toggle.
'   RemoveSheetShapes: delete every shape of every sheet, for the build script's template.
'
'   Every public macro opens a write window (BeginWrite, EndWrite of CORE_Sheet) around its
'   work, because the sheets and the workbook structure are protected without a password
'   (#349); FinishWorkbook protects them last.
'
' STATE OWNERSHIP
'   Turns alerts, screen updating and printer communication off while building and back on
'   at the end, so Excel applies the page setup of every sheet in one batch instead of
'   querying the printer for each property (#295). Activates each sheet once to set
'   gridlines and frozen panes.
'
' REFERENCE
'   Parameter values: the CRR (Regulation (EU) No 575/2013), Articles 325c to 325ay, in the
'   consolidated text of January 1, 2027, with Delegated Regulations (EU) 2022/2058 and
'   2026/1221, checked against those texts on 2026-12-12 (docs/crr3-differences.md). Verify
'   them against the regulation that applies to you before relying on any result.
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const NAV_COUNT     As Long = 33            'Entries of NavEntry: every managed sheet once (#347)

    'The Cover sheet (#611): a grid of narrow columns and low rows, with a mosaic on the right.
    'tools/cover_mosaic.py holds the same values for the mosaic
    Private Const COVER_LAST_ROW        As Long = 86        'Last row of the cover: the last of the mosaic
    Private Const COVER_LAST_COLUMN     As Long = 191       'Last column of the cover: the last of the mosaic (GI)
    Private Const COVER_MARGIN_WIDTH    As Double = 3.04    'Width of columns A and B, in characters
    Private Const COVER_COLUMN_WIDTH    As Double = 0.92    'Width of the other columns: about 11 pixels, near the height of a row
    Private Const COVER_ROW_HEIGHT      As Double = 9.75    'Height of the rows that hold no text, in points
    Private Const COVER_TEXT_COLOR      As Long = 6041601   '01305C text
    Private Const COVER_LINK_COLOR      As Long = 10571542  '164FA1 links, headings and the version
    Private Const COVER_SEED            As Long = 611       'Seed of the generator
    Private Const COVER_FIRST_ROW       As Long = 1         'First row of the mosaic
    Private Const COVER_ROWS            As Long = 86        'Rows of the mosaic
    Private Const COVER_FIRST_COLUMN    As Long = 52        'First column of the mosaic (AZ)
    Private Const COVER_COLUMNS         As Long = 140       'Columns of the mosaic
    Private Const COVER_TILE_ROWS       As Long = 6         'Rows of a tile
    Private Const COVER_TILE_COLUMNS    As Long = 8         'Columns of a tile
    Private Const COVER_FADE_LEFT       As Long = 44        'Cells over which the mosaic fades on the left
    Private Const COVER_FADE_RIGHT      As Long = 6         'Cells over which the mosaic fades on the right
    Private Const COVER_FADE_TOP        As Long = 3         'Cells over which the mosaic fades at the top
    Private Const COVER_FADE_BOTTOM     As Long = 5         'Cells over which the mosaic fades at the bottom
    Private Const COVER_JITTER          As Long = 170       'Largest move of a tile from the shade of its column
    Private Const COVER_SHADES          As Long = 24        'Shades of the mosaic, white included

    'Input number formats. A format such as #,##0.#### ends a whole number with the decimal
    'separator in Excel ("5.000.000,"), so amounts show two decimals and years one to three (#206).
    'Declarations stay above the first procedure: Excel accepts only comments after End Sub (#327)
    Private Const FMT_AMOUNT    As String = "#,##0.00"  'Number format of amounts: two decimals
    Private Const FMT_YEARS     As String = "0.0##"     'Number format of years: one to three decimals


'
'-------------------------------------------------------------------------------
'
'                       BUILD, FINISH AND RESET COMMANDS
'
'-------------------------------------------------------------------------------
'

Public Sub BuildWorkbook()

'
'-------------------------------------------------------------------------------
'                              BUILD THE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Rebuilds every managed sheet from empty content and finishes the workbook.
'
' WHY THIS EXISTS
'   The workbook is built from code: the macro-free template is this build saved without
'   VBA.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window, runs BuildAllSheets, closes the write window and raises again the
'   error that the build raised, if any.
'
' ERROR POLICY
'   The error of the build is captured, the write window is closed, then the same number,
'   source and description are raised again.
'
' DEPENDENCIES
'   BeginWrite, EndWrite (CORE_Sheet); BuildAllSheets.
'
' NOTES
'   Overwrites the input sheets (In_*) and the parameter sheets (P_*) with the sample
'   portfolio and the default parameters.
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
    Const PROC_NAME             As String = "M_Setup.BuildWorkbook"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' RUN THE BUILD
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Run the build and keep the error it raises, if any
        On Error Resume Next
        BuildAllSheets
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0

'-------------------------------------------------------------------------------
' CLOSE AND RAISE
'-------------------------------------------------------------------------------
    'Close the write window
        EndWrite
    'Raise the error of the build again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource

End Sub

Private Sub BuildAllSheets()

'
'-------------------------------------------------------------------------------
'                               BUILD EVERY SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates or clears every managed sheet, builds each of them and finishes the workbook.
'
' WHY THIS EXISTS
'   The build steps run in one fixed order here; BuildWorkbook adds the write window around
'   them.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - turns alerts and screen updating off
'     - adds each managed sheet that is missing and clears the others
'     - deletes the blank sheets that are not managed
'     - builds Cover, Home, the ReadMe sheet, Control, the output sheets, the input sheets
'       and the staging sheets
'     - writes the parameters, the sample data and the expected results
'     - turns alerts back on and runs FinishWorkbook
'
' ERROR POLICY
'   No handler of its own: an error leaves the procedure at once and is taken by the caller.
'
' DEPENDENCIES
'   ManagedSheets (CORE_Config); EnsureSheet, RemoveDefaultSheets, FinishWorkbook and the
'   Build* and Write* procedures of this module.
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
    Const PROC_NAME             As String = "M_Setup.BuildAllSheets"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' PREPARE THE SHEETS
'-------------------------------------------------------------------------------
    'Turn alerts and screen updating off
        SetAlerts False
    'Add each managed sheet that is missing, clear the others
        SheetNames = ManagedSheets()
        For Index = LBound(SheetNames) To UBound(SheetNames)
            EnsureSheet CStr(SheetNames(Index))
        Next Index
    'Delete the blank default sheets
        RemoveDefaultSheets

'-------------------------------------------------------------------------------
' BUILD THE SHEETS
'-------------------------------------------------------------------------------
    'Build the cover, start, ReadMe, Control, output, input and staging sheets
        BuildCover
        BuildHome
        BuildReadme
        BuildControl
        BuildOutputSheets
        BuildInputSheets
        BuildStagingSheets

'-------------------------------------------------------------------------------
' WRITE THE CONTENT
'-------------------------------------------------------------------------------
    'Write the default parameters and their delivered copy, the sample portfolio and the expected results
        WriteParameters
        WriteDeliveredParameters
        WriteSampleData
        WriteExpectedResults

'-------------------------------------------------------------------------------
' FINISH
'-------------------------------------------------------------------------------
    'Turn alerts and screen updating back on
        SetAlerts True
    'Add the buttons and apply the window settings
        FinishWorkbook

End Sub

Public Sub FinishWorkbook()

'
'-------------------------------------------------------------------------------
'                              FINISH THE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the sheet buttons and reapplies the tab colors and the window settings to a
'   workbook opened from the template.
'
' WHY THIS EXISTS
'   The XLSX template retains the presentation settings, but the macro buttons are
'   deliberately excluded from it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window, runs FinishAllSheets, closes the write window and raises again the
'   error that the run raised, if any.
'
' ERROR POLICY
'   The error is captured, the write window is closed, then the same number, source and
'   description are raised again.
'
' DEPENDENCIES
'   BeginWrite, EndWrite (CORE_Sheet); FinishAllSheets.
'
' NOTES
'   BuildAllSheets calls it last, and the build script calls it for a workbook opened from
'   the template (tools/Build-Workbook.ps1).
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
    Const PROC_NAME             As String = "M_Setup.FinishWorkbook"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' RUN THE FINISH
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Run the finish and keep the error it raises, if any
        On Error Resume Next
        FinishAllSheets
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        On Error GoTo 0

'-------------------------------------------------------------------------------
' CLOSE AND RAISE
'-------------------------------------------------------------------------------
    'Close the write window
        EndWrite
    'Raise the error of the run again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource

End Sub

Private Sub FinishAllSheets()

'
'-------------------------------------------------------------------------------
'                           APPLY THE FINISHING STEPS
'-------------------------------------------------------------------------------
' PURPOSE
'   Applies the tab color to every managed sheet that exists, adds the buttons, applies the
'   window settings and activates Cover, or Home in a workbook without it.
'
' BEHAVIOR
'   Turns alerts and screen updating off while it works and back on at the end.
'
' ERROR POLICY
'   Activating the first sheet is best effort (On Error Resume Next).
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
    Const PROC_NAME             As String = "M_Setup.FinishAllSheets"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' APPLY
'-------------------------------------------------------------------------------
    'Turn alerts and screen updating off
        SetAlerts False
    'Set the tab color of each managed sheet that exists
        SheetNames = ManagedSheets()
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If SheetExists(CStr(SheetNames(Index))) Then ApplyTabColor GetSheet(CStr(SheetNames(Index)))
        Next Index
    'Add the buttons and apply the window settings
        AddWorkbookButtons
        ApplyWindowSettings
    'Activate the first sheet; ignore a host that refuses
        On Error Resume Next
        ActivateFirstSheet
        On Error GoTo 0
    'Turn alerts and screen updating back on
        SetAlerts True

End Sub

Public Sub ActivateFirstSheet()

'
'-------------------------------------------------------------------------------
'                           ACTIVATE THE FIRST SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Activates Cover, or Home in a workbook built before the cover (#611).
'
' WHY THIS EXISTS
'   The build, the navigation bars and the opening of the workbook end on the same sheet.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Activates Cover when it exists, otherwise Home when it exists.
'
' ERROR POLICY
'   None here: the callers ignore a host that refuses.
'
' DEPENDENCIES
'   SheetExists, GetSheet (CORE_Sheet); SH_COVER, SH_HOME (CORE_Config).
'
' NOTES
'   The synchronization adds no sheet, so a workbook synchronized from an older one has no
'   cover until it is built again.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ACTIVATE
'-------------------------------------------------------------------------------
    'Activate the cover, or Home without it
        If SheetExists(SH_COVER) Then
            GetSheet(SH_COVER).Activate
        ElseIf SheetExists(SH_HOME) Then
            GetSheet(SH_HOME).Activate
        End If

End Sub

Public Sub ResetParameters()

'
'-------------------------------------------------------------------------------
'                             RESET THE PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Rewrites the P_* sheets and the settings of Control with the delivered values.
'
' WHY THIS EXISTS
'   The parameter sheets and the settings hold values that can be edited; this command
'   writes the delivered values again, so a run reports PARAMETERS = AS DELIVERED (#598).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs RestoreParameters and leaves its note aside: the macro list and the acceptance
'   checks call it without a message.
'
' ERROR POLICY
'   Raises what RestoreParameters raises.
'
' DEPENDENCIES
'   RestoreParameters.
'
' NOTES
'   ResetParametersAsked of M_Main calls RestoreParameters and shows the note.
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
    Const PROC_NAME             As String = "M_Setup.ResetParameters"

    Dim RestoreNote             As String       'Note of the restore, not shown here

'-------------------------------------------------------------------------------
' RUN THE RESET
'-------------------------------------------------------------------------------
    'Restore the delivered values
        RestoreNote = RestoreParameters()

End Sub

Public Function RestoreParameters() As String

'
'-------------------------------------------------------------------------------
'                 RESTORE THE DELIVERED PARAMETERS AND SETTINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Rewrites the P_* sheets and the settings of Control with the delivered values and
'   keeps the reporting currency.
'
' WHY THIS EXISTS
'   After a restore of everything a run reports PARAMETERS = AS DELIVERED (#598).
'
' INPUTS
'   None
'
' RETURNS
'   A note for the person, or an empty string: the note says when the reporting currency
'   went back to the delivered one because the delivered currency table does not list it.
'
' BEHAVIOR
'   Opens a write window, turns alerts off, runs RestoreDelivered, turns alerts on, closes
'   the write window and raises again the error of the run, if any.
'
' ERROR POLICY
'   The error is captured, alerts are turned on and the write window is closed, then the
'   same number, source and description are raised again.
'
' DEPENDENCIES
'   BeginWrite, EndWrite (CORE_Sheet); SetAlerts, RestoreDelivered.
'
' NOTES
'   REPORTING_CCY is a choice of the run, which the comparison with Delivered leaves out,
'   so it stays; the currency table is a parameter table of P_General and is restored.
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
    Const PROC_NAME             As String = "M_Setup.RestoreParameters"

    Dim RestoreNote             As String       'Note of the restore
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' RUN THE RESTORE
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Rewrite the parameters and the settings with alerts off and keep the error, if any
        On Error Resume Next
        SetAlerts False
        RestoreDelivered RestoreNote
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description

'-------------------------------------------------------------------------------
' RESTORE AND RAISE
'-------------------------------------------------------------------------------
    'Turn alerts back on
        SetAlerts True
    'Restore normal error handling
        On Error GoTo 0
    'Close the write window
        EndWrite
    'Raise the error of the run again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource
    'Return the note
        RestoreParameters = RestoreNote

End Function

Private Sub RestoreDelivered(ByRef note As String)

'
'-------------------------------------------------------------------------------
'                  WRITE THE DELIVERED PARAMETERS AND SETTINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Rewrites the P_* sheets and Control as the build writes them and writes the reporting
'   currency and the identity of the cover back.
'
' WHY THIS EXISTS
'   RestoreParameters runs it inside its write window and keeps its error.
'
' INPUTS
'   note
'     Set to the note for the person when the reporting currency is not kept
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads REPORTING_CCY of Control, runs WriteParameters, clears the cells of Control and
'   runs BuildControl, then writes the reporting currency back when the delivered
'   [CURRENCIES] of P_General lists it. A blank one stays the delivered EUR; one that the
'   table does not list stays EUR too, and note says so. ENTITY and CLASSIFICATION of
'   [IDENTITY] are written back as they were (#611).
'
' ERROR POLICY
'   Not handled here; RestoreParameters captures the error.
'
' DEPENDENCIES
'   GetSheet (CORE_Sheet); WriteParameters, ClearCells, BuildControl, TableKeyCell;
'   SH_CONTROL, SH_P_GENERAL, TAG_IDENTITY (CORE_Config).
'
' NOTES
'   ClearCells leaves the buttons and the validation rules of Control, as on the P_*
'   sheets.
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
    Const PROC_NAME             As String = "M_Setup.RestoreDelivered"

    Dim ControlSheet            As Object       'Control sheet
    Dim KeyCell                 As Object       'Key cell of REPORTING_CCY
    Dim KeptCurrency            As String       'Reporting currency before the restore
    Dim IdentityKeys            As Variant      'Keys of the identity table
    Dim KeptIdentity(0 To 1)    As Variant      'Identity values before the restore
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' READ THE REPORTING CURRENCY
'-------------------------------------------------------------------------------
    'Read the reporting currency typed on Control, if the row is there
        Set ControlSheet = GetSheet(SH_CONTROL)
        Set KeyCell = TableKeyCell(ControlSheet, "SETTINGS", "REPORTING_CCY")
        If Not KeyCell Is Nothing Then KeptCurrency = Trim$(CStr(KeyCell.Offset(0, 1).Value))
    'Read the identity of the cover, if the rows are there
        IdentityKeys = Array("ENTITY", "CLASSIFICATION")
        For Index = 0 To 1
            Set KeyCell = TableKeyCell(ControlSheet, TAG_IDENTITY, CStr(IdentityKeys(Index)))
            If Not KeyCell Is Nothing Then KeptIdentity(Index) = KeyCell.Offset(0, 1).Value
        Next Index

'-------------------------------------------------------------------------------
' WRITE THE DELIVERED VALUES
'-------------------------------------------------------------------------------
    'Rewrite the P_* sheets, the currency table included
        WriteParameters
    'Rewrite Control with the delivered settings
        ClearCells ControlSheet
        BuildControl

'-------------------------------------------------------------------------------
' KEEP THE REPORTING CURRENCY
'-------------------------------------------------------------------------------
    'Write the reporting currency back when the delivered currency table lists it
        If Len(KeptCurrency) > 0 Then
            If TableKeyCell(GetSheet(SH_P_GENERAL), "CURRENCIES", KeptCurrency) Is Nothing Then
                note = "The reporting currency " & KeptCurrency & " is not in the delivered currency table of " & _
                    SH_P_GENERAL & ", so REPORTING_CCY is EUR again."
            Else
                TableKeyCell(ControlSheet, "SETTINGS", "REPORTING_CCY").Offset(0, 1).Value = KeptCurrency
            End If
        End If
    'Write the identity of the cover back
        For Index = 0 To 1
            If Not IsEmpty(KeptIdentity(Index)) Then
                TableKeyCell(ControlSheet, TAG_IDENTITY, CStr(IdentityKeys(Index))).Offset(0, 1).Value = _
                    KeptIdentity(Index)
            End If
        Next Index
    'Release the object references
        Set ControlSheet = Nothing
        Set KeyCell = Nothing

End Sub

Private Function TableKeyCell(ByVal ws As Object, ByVal tag As String, ByVal key As String) As Object

'
'-------------------------------------------------------------------------------
'                       FIND THE KEY CELL OF A TABLE ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the first cell of the data row of a tagged table whose key is key.
'
' WHY THIS EXISTS
'   RestoreDelivered reads and writes the reporting currency, and looks it up in the
'   currency table, by key and not by a fixed row.
'
' INPUTS
'   ws
'     Sheet of the table
'
'   tag
'     Tag of the table without brackets
'
'   key
'     Key to find; the case and the spaces around it are ignored
'
' RETURNS
'   The key cell, or Nothing when the tag or the key is not there.
'
' BEHAVIOR
'   Starts below the header row of the tag and stops at the first blank key.
'
' ERROR POLICY
'   Not handled here.
'
' DEPENDENCIES
'   FindTagRow (CORE_Input); TableCell (CORE_Sheet).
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
    Const PROC_NAME             As String = "M_Setup.TableKeyCell"

    Dim RowIndex                As Long         'Row being tested
    Dim KeyText                 As String       'Key of the row being tested

'-------------------------------------------------------------------------------
' FIND THE ROW
'-------------------------------------------------------------------------------
    'Assume the key is absent and find the tag
        Set TableKeyCell = Nothing
        RowIndex = FindTagRow(ws, tag)
        If RowIndex = 0 Then Exit Function
    'Test each data row below the header until the first blank key
        RowIndex = RowIndex + 2
        Do
            KeyText = UCase$(Trim$(CStr(TableCell(ws, RowIndex, 1).Value)))
            If Len(KeyText) = 0 Then Exit Function
            If KeyText = UCase$(Trim$(key)) Then
                Set TableKeyCell = TableCell(ws, RowIndex, 1)
                Exit Function
            End If
            RowIndex = RowIndex + 1
        Loop

End Function

Public Sub LoadSampleData()

'
'-------------------------------------------------------------------------------
'                           LOAD THE SAMPLE PORTFOLIO
'-------------------------------------------------------------------------------
' PURPOSE
'   Rewrites the In_* sheets with the synthetic sample portfolio.
'
' WHY THIS EXISTS
'   The regression test compares the sample portfolio with its expected values.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rebuilds the input sheets and writes the sample records (RebuildInputSheets).
'
' ERROR POLICY
'   Raises what RebuildInputSheets raises.
'
' DEPENDENCIES
'   RebuildInputSheets.
'
' NOTES
'   Clearing an input sheet keeps the data validation of its input cells (#348).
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
    Const PROC_NAME             As String = "M_Setup.LoadSampleData"

'-------------------------------------------------------------------------------
' LOAD
'-------------------------------------------------------------------------------
    'Rebuild the input sheets and write the sample records
        RebuildInputSheets True

End Sub

Public Sub ClearInputData()

'
'-------------------------------------------------------------------------------
'                            EMPTY THE INPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the data rows of the In_* sheets, as in a workbook without a portfolio.
'
' WHY THIS EXISTS
'   A portfolio of one's own starts from empty input sheets: a sample row left on a
'   sheet is valid input, and a run adds it to the result (#516).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rebuilds the input sheets and writes no record (RebuildInputSheets): every row
'   below the headers goes, also below the pre-formatted rows, and the headers, their
'   notes, the formats of the input rows and the data validation are as in a new
'   workbook.
'
' ERROR POLICY
'   Raises what RebuildInputSheets raises.
'
' DEPENDENCIES
'   RebuildInputSheets.
'
' NOTES
'   The outputs are not touched here: M_Main.ClearInputs empties them in the same
'   command.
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
    Const PROC_NAME             As String = "M_Setup.ClearInputData"

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Rebuild the input sheets and write no record
        RebuildInputSheets False

End Sub

Public Sub ClearTestActuals()

'
'-------------------------------------------------------------------------------
'                WRITE TEST_EXPECTED AGAIN WITHOUT A COMPARISON
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the Test_Expected sheet as a new workbook has it: the expected values,
'   without the Actual, AbsDiff and Status of a regression test or its result line.
'
' WHY THIS EXISTS
'   The regression test of the development workbook writes the results of the last
'   run next to the expected values; after a run of a bank's own portfolio they
'   are values of that portfolio, which Clear portfolio data removes (#599).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Inside a write window and with alerts off, writes the sheet again
'   (WriteExpectedResults).
'
' ERROR POLICY
'   An error of the write is captured, alerts and the write window are restored,
'   then the same number, source and description are raised again.
'
' DEPENDENCIES
'   WriteExpectedResults, SetAlerts; BeginWrite, EndWrite (CORE_Sheet).
'
' NOTES
'   The expected values are those of the sample portfolio, delivered with the
'   workbook; they hold no data of the portfolio in the input sheets.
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
    Const PROC_NAME             As String = "M_Setup.ClearTestActuals"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' WRITE THE SHEET
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Write the sheet with alerts off
        On Error Resume Next
        SetAlerts False
        WriteExpectedResults
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description

'-------------------------------------------------------------------------------
' RESTORE AND RAISE
'-------------------------------------------------------------------------------
    'Turn alerts back on
        SetAlerts True
    'Restore normal error handling
        On Error GoTo 0
    'Close the write window
        EndWrite
    'Raise the error of the write again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource

End Sub

Private Sub RebuildInputSheets(ByVal withSample As Boolean)

'
'-------------------------------------------------------------------------------
'                           REBUILD THE INPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Rebuilds the In_* sheets, empty or with the sample portfolio.
'
' WHY THIS EXISTS
'   LoadSampleData and ClearInputData rebuild the same sheets; they differ only in the
'   sample records.
'
' INPUTS
'   withSample
'     True writes the sample records, False leaves the input rows empty.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window and turns alerts off. Rebuilds the input sheets and, when that
'   raised no error and the sample is asked for, writes the sample records. Then turns
'   alerts on, closes the write window and raises again the error of the run, if any.
'
' ERROR POLICY
'   The error is captured, alerts are turned on and the write window is closed, then the
'   same number, source and description are raised again.
'
' DEPENDENCIES
'   SetAlerts, BuildInputSheets, WriteSampleData; BeginWrite, EndWrite (CORE_Sheet).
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
    Const PROC_NAME             As String = "M_Setup.RebuildInputSheets"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorSource             As String       'Captured error source
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' RUN THE REBUILD
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Rebuild the input sheets with alerts off, then write the samples when asked and no error was raised
        On Error Resume Next
        SetAlerts False
        BuildInputSheets
        If Err.Number = 0 And withSample Then WriteSampleData
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description

'-------------------------------------------------------------------------------
' RESTORE AND RAISE
'-------------------------------------------------------------------------------
    'Turn alerts back on
        SetAlerts True
    'Restore normal error handling
        On Error GoTo 0
    'Close the write window
        EndWrite
    'Raise the error of the run again
        If ErrorNumber <> 0 Then Err.Raise ErrorNumber, ErrorSource, ErrorDescription 'style-ignore: RaiseSource

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 SHEET HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub SetAlerts(ByVal enabled As Boolean)

'
'-------------------------------------------------------------------------------
'                        SET ALERTS AND SCREEN UPDATING
'-------------------------------------------------------------------------------
' PURPOSE
'   Turns Excel alerts, screen updating and printer communication on or off together.
'
' INPUTS
'   enabled
'     True turns the three settings on, False turns them off.
'
' BEHAVIOR
'   Sets Application.DisplayAlerts, ScreenUpdating and PrintCommunication to the value. Each
'   PageSetup change queries the default printer, which can wait for a timeout per property
'   when that printer is unreachable (#295).
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next): a host without a property skips it.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET THE STATE
'-------------------------------------------------------------------------------
    'Ignore a host that lacks a property
        On Error Resume Next
    'Set alerts and screen updating
        Application.DisplayAlerts = enabled
        Application.ScreenUpdating = enabled
    'Each PageSetup change queries the default printer, which can wait for a timeout per property
    'when that printer is unreachable (#295); hosts without the property ignore it
        Application.PrintCommunication = enabled
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub ClearCells(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                          CLEAR THE CELLS OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears the contents and the formats of every cell of a sheet.
'
' WHY THIS EXISTS
'   Clear would also remove the data validation of the input cells (#348), so contents and
'   formats are cleared and the validation stays.
'
' INPUTS
'   ws
'     Sheet to empty
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Clear the contents and then the formats
        ws.Cells.ClearContents
        ws.Cells.ClearFormats

End Sub

Private Sub EnsureSheet(ByVal sheetName As String)

'
'-------------------------------------------------------------------------------
'                             ENSURE A SHEET EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Makes sure a worksheet with the given name exists: an existing one is cleared, a missing
'   one is added.
'
' INPUTS
'   sheetName
'     Name of the worksheet
'
' BEHAVIOR
'   A new worksheet is added after the last worksheet of this workbook and named.
'
' ERROR POLICY
'   None handled here: an error from the host is raised.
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
    Const PROC_NAME             As String = "M_Setup.EnsureSheet"

    Dim NewSheet                As Object       'Worksheet that is added
    Dim Book                    As Object       'This workbook

'-------------------------------------------------------------------------------
' ENSURE THE SHEET
'-------------------------------------------------------------------------------
    'Refer to this workbook
        Set Book = ThisWorkbook
    'Clear the sheet when it exists, otherwise add it after the last sheet and name it
        If SheetExists(sheetName) Then
            Book.Worksheets(sheetName).Cells.Clear
        Else
            Set NewSheet = Book.Worksheets.Add(After:=Book.Worksheets(Book.Worksheets.Count))
            NewSheet.Name = sheetName
        End If
    'Release the object references
        Set NewSheet = Nothing
        Set Book = Nothing

End Sub

Private Function IsManaged(ByVal sheetName As String) As Boolean

'
'-------------------------------------------------------------------------------
'                           TEST FOR A MANAGED SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a sheet name is in the list of managed sheets.
'
' INPUTS
'   sheetName
'     Name to look up. The comparison ignores case
'
' RETURNS
'   True when the name is in the list returned by ManagedSheets, otherwise False.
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
    Const PROC_NAME             As String = "M_Setup.IsManaged"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' SEARCH THE LIST
'-------------------------------------------------------------------------------
    'Read the managed sheet names
        SheetNames = ManagedSheets()
    'Assume the sheet is not managed
        IsManaged = False
    'Stop at the first name that matches, ignoring case
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If UCase$(CStr(SheetNames(Index))) = UCase$(sheetName) Then
                IsManaged = True
                Exit Function
            End If
        Next Index

End Function

Private Sub RemoveDefaultSheets()

'
'-------------------------------------------------------------------------------
'                        DELETE THE BLANK DEFAULT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the blank worksheets that are not part of the layout, such as the default Sheet1
'   of a new workbook.
'
' WHY THIS EXISTS
'   A new workbook starts with a default sheet that is not part of the layout.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Walks the worksheets from the last to the first. A sheet that is not managed and has A1,
'   A2, B1 and C1 blank is deleted. Sheets with content are never deleted.
'
' ERROR POLICY
'   A sheet that cannot be deleted is skipped (On Error Resume Next).
'
' DEPENDENCIES
'   IsManaged; IsBlank (CORE_Util); LAYOUT_FIRST_COL (CORE_Config).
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
    Const PROC_NAME             As String = "M_Setup.RemoveDefaultSheets"

    Dim Index                   As Long         'Loop counter
    Dim CurrentSheet            As Object       'Worksheet being tested

'-------------------------------------------------------------------------------
' DELETE BLANK SHEETS
'-------------------------------------------------------------------------------
    'Walk the worksheets from the last to the first and delete the blank ones that are not managed
        For Index = ThisWorkbook.Worksheets.Count To 1 Step -1
            Set CurrentSheet = ThisWorkbook.Worksheets(Index)
            If Not IsManaged(CurrentSheet.Name) Then
                If IsBlank(CurrentSheet.Cells(1, 1).Value) And IsBlank(CurrentSheet.Cells(2, 1).Value) And _
                    IsBlank(CurrentSheet.Cells(1, 2).Value) And _
                    IsBlank(CurrentSheet.Cells(1, LAYOUT_FIRST_COL).Value) Then
                    On Error Resume Next
                    CurrentSheet.Delete
                    On Error GoTo 0
                End If
            End If
        Next Index
    'Release the object reference
        Set CurrentSheet = Nothing

End Sub

Private Sub ApplyFrame( _
    ByVal ws As Object, _
    ByVal title As String, _
    ByVal subtitle As String, _
    ByVal lastCol As Long)
'
'-------------------------------------------------------------------------------
'                             APPLY THE SHEET FRAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes and formats the frame shared by every sheet: brand bar, title bar, subtitle and
'   spacer rows, with the page setup and the tab color.
'
' WHY THIS EXISTS
'   Every sheet of the workbook shows the same frame (the workbook frame).
'
' INPUTS
'   ws
'     Sheet to format
'
'   title
'     Sheet name that SheetTitle turns into the text of the title bar
'
'   subtitle
'     Text of the subtitle row
'
'   lastCol
'     Last column of the brand bar and the title bar
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - writes the product name, the title and the subtitle
'     - sets the font, the width of columns A and B and the black fill of column A, where
'       the navigation bar sits (#347)
'     - colors and sizes the brand bar (row 1), the title bar (row 2, from column B: column A
'       stays black) and the subtitle (row 3), and aligns the product name and the title to
'       the left of column C with no indent
'     - sets the heights of rows 1 to 4
'     - sets the page setup: A4 landscape, one page wide, margins, footer and the title rows
'       that repeat
'     - extends the print area to the frame and sets the tab color
'
' ERROR POLICY
'   Formatting is best effort (On Error Resume Next); the text writes raise normally.
'
' DEPENDENCIES
'   APP_NAME, layout and color constants (CORE_Config); SheetTitle, ApplyTabColor;
'   ExtendPrintArea (CORE_Sheet).
'
' NOTES
'   The title rows that repeat depend on the sheet: $1:$3 on README and Home, $1:$6 on
'   Control, Test_Expected and the P_* sheets, the rows down to the table header on the
'   Import_* sheets, $1:$5 on the others.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE THE TEXTS
'-------------------------------------------------------------------------------
    'Write the product name, the sheet title and the subtitle
        ws.Cells(1, LAYOUT_FIRST_COL).Value = APP_NAME
        ws.Cells(2, LAYOUT_FIRST_COL).Value = SheetTitle(title)
        ws.Cells(LAYOUT_SUBTITLE_ROW, LAYOUT_FIRST_COL).Value = subtitle

'-------------------------------------------------------------------------------
' FORMAT THE FRAME
'-------------------------------------------------------------------------------
    'Ignore formatting errors from here to the end of the formatting
        On Error Resume Next
    'Set the sheet font and center the cells vertically
        ws.Cells.Font.Name = FONT_NAME
        ws.Cells.Font.Size = 10
        ws.Cells.VerticalAlignment = -4108  'xlCenter
    'Set the width of column A and fill it black: the navigation bar sits there (#347)
        ws.Columns(1).ColumnWidth = LAYOUT_NAV_WIDTH
        ws.Columns(1).Interior.Color = COLOR_BRAND_BAR
    'Set the width of column B, the gutter between the bar and the table
        ws.Columns(2).ColumnWidth = LAYOUT_GUTTER_WIDTH
    'Color the brand bar and size the product name
        With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
            .Interior.Color = COLOR_BRAND_BAR
            .Font.Color = COLOR_BRAND_TEXT
        End With
        ws.Cells(1, LAYOUT_FIRST_COL).Font.Size = 14
    'Keep column A black on the title row, and color the title bar from the gutter (column B)
        ws.Cells(2, 1).Interior.Color = COLOR_BRAND_BAR
        With ws.Range(ws.Cells(2, LAYOUT_FIRST_COL - 1), ws.Cells(2, lastCol))
            .Interior.Color = COLOR_TITLE_BAR
            .Font.Color = COLOR_WHITE
        End With
    'Size the title
        ws.Cells(2, LAYOUT_FIRST_COL).Font.Size = 18
        ws.Cells(2, LAYOUT_FIRST_COL).Font.Bold = True
    'Align the product name and the title to the left edge of the column, without an indent
        ws.Range(ws.Cells(1, LAYOUT_FIRST_COL), ws.Cells(2, LAYOUT_FIRST_COL)).HorizontalAlignment = -4131  'xlLeft
        ws.Range(ws.Cells(1, LAYOUT_FIRST_COL), ws.Cells(2, LAYOUT_FIRST_COL)).IndentLevel = 0
    'Style the subtitle
        With ws.Cells(LAYOUT_SUBTITLE_ROW, LAYOUT_FIRST_COL).Font
            .Italic = True
            .Color = COLOR_SUBTITLE
        End With
    'Set the heights of the frame rows
        ws.Rows(1).RowHeight = 24
        ws.Rows(2).RowHeight = 26.1
        ws.Rows(3).RowHeight = 30
        ws.Rows(4).RowHeight = 9.95
    'Set the page setup, with the repeated title rows chosen by sheet
        With ws.PageSetup
            .PrintArea = vbNullString
            .Orientation = 2  'xlLandscape
            .PaperSize = 9  'xlPaperA4
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
            .LeftMargin = 18
            .RightMargin = 18
            .TopMargin = 36
            .BottomMargin = 36
            .CenterHeader = vbNullString
            .CenterFooter = "&""Aptos,Regular""&9Page &P of &N"
            If ws.Name = SH_README Or ws.Name = SH_HOME Then
                .PrintTitleRows = "$1:$3"
            ElseIf ws.Name = SH_CONTROL Or ws.Name = SH_TEST Or Left$(ws.Name, 2) = "P_" Then
                .PrintTitleRows = "$1:$6"
            ElseIf Left$(ws.Name, Len(STAGING_PREFIX)) = STAGING_PREFIX Then
                .PrintTitleRows = "$1:$" & CStr(STAGING_HEADER_ROW)
            Else
                .PrintTitleRows = "$1:$5"
            End If
        End With
    'Restore normal error handling
        On Error GoTo 0

'-------------------------------------------------------------------------------
' SET PRINT AREA AND TAB COLOR
'-------------------------------------------------------------------------------
    'Extend the print area to the frame
        ExtendPrintArea ws, 4, lastCol
    'Set the tab color of the sheet
        ApplyTabColor ws

End Sub

Private Function SheetTitle(ByVal sheetName As String) As String

'
'-------------------------------------------------------------------------------
'                          RETURN THE TITLE OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of the title bar for a sheet name; a sheet without a title in the list
'   keeps its name.
'
' WHY THIS EXISTS
'   The sheet names are short identifiers; the title bar shows a descriptive text.
'
' INPUTS
'   sheetName
'     Name of the sheet
'
' RETURNS
'   The title of the 18 sheets in the list; the sheet name itself for any other name.
'
' BEHAVIOR
'   Looks the name up with a Select Case.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Sheet name constants (CORE_Config).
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look up the title; keep the name when there is none
        Select Case sheetName
            Case SH_IN_DELTA
                SheetTitle = "Delta sensitivities"
            Case SH_IN_VEGA
                SheetTitle = "Vega sensitivities"
            Case SH_IN_CURV
                SheetTitle = "Curvature sensitivities"
            Case SH_IN_DRC
                SheetTitle = "Default risk positions"
            Case SH_IN_DRC_SEC
                SheetTitle = "Securitization default risk positions"
            Case SH_IN_RRAO
                SheetTitle = "Residual risk positions"
            Case SH_IMP_DELTA
                SheetTitle = "Delta CSV import"
            Case SH_IMP_VEGA
                SheetTitle = "Vega CSV import"
            Case SH_IMP_CURV
                SheetTitle = "Curvature CSV import"
            Case SH_IMP_DRC
                SheetTitle = "DRC CSV import"
            Case SH_IMP_DRC_SEC
                SheetTitle = "DRC_SEC CSV import"
            Case SH_IMP_RRAO
                SheetTitle = "RRAO CSV import"
            Case SH_OUT_SUMMARY
                SheetTitle = "Calculation summary"
            Case SH_OUT_CLASS
                SheetTitle = "Capital by risk class"
            Case SH_OUT_BUCKETS
                SheetTitle = "Bucket aggregation"
            Case SH_OUT_DRC
                SheetTitle = "Default risk calculation"
            Case SH_OUT_DRC_SEC
                SheetTitle = "Securitization default risk calculation"
            Case SH_TEST
                SheetTitle = "Regression tests"
            Case SH_P_GENERAL
                SheetTitle = "General parameters"
            Case SH_P_GIRR
                SheetTitle = "Interest rate parameters"
            Case SH_P_CSR
                SheetTitle = "Credit spread parameters"
            Case SH_P_CSR_SEC
                SheetTitle = "Securitization parameters"
            Case SH_P_EQ
                SheetTitle = "Equity parameters"
            Case SH_P_COM
                SheetTitle = "Commodity parameters"
            Case SH_P_FX
                SheetTitle = "Foreign exchange parameters"
            Case SH_P_DRC
                SheetTitle = "Default risk parameters"
            Case SH_P_RRAO
                SheetTitle = "Residual risk parameters"
            Case Else
                SheetTitle = sheetName
        End Select

End Function

Private Sub ApplyTabColor(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                               SET THE TAB COLOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the tab color of a sheet by its role (RoleColor).
'
' WHY THIS EXISTS
'   Set again by FinishWorkbook because not every host keeps the tab color in the saved
'   template.
'
' INPUTS
'   ws
'     Sheet to color
'
' BEHAVIOR
'   Roles: navy for README and Home, green for tests, blue for outputs, purple for the
'   staging sheets, gold for inputs and parameters.
'
' ERROR POLICY
'   A host that rejects the property is ignored (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SET THE TAB COLOR
'-------------------------------------------------------------------------------
    'Set the color of the role of the sheet; ignore a host that rejects it
        On Error Resume Next
        ws.Tab.Color = RoleColor(ws.Name)
        On Error GoTo 0

End Sub

Private Function RoleColor(ByVal sheetName As String) As Long

'
'-------------------------------------------------------------------------------
'                        RETURN THE TAB COLOR OF A ROLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the tab color of a sheet's role, chosen from the sheet name.
'
' INPUTS
'   sheetName
'     Name of the sheet
'
' RETURNS
'   TAB_REFERENCE for Cover, Home and README, TAB_TEST for the test sheet, TAB_OUTPUT for
'   Results, Log and the Out_* sheets, TAB_STAGING for the Import_* sheets, TAB_INPUT for
'   every other sheet.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Choose the color by the name of the sheet
        Select Case True
            Case sheetName = SH_README, sheetName = SH_HOME, sheetName = SH_COVER
                RoleColor = TAB_REFERENCE
            Case sheetName = SH_TEST
                RoleColor = TAB_TEST
            Case sheetName = SH_RESULTS, sheetName = SH_LOG, Left$(sheetName, 4) = "Out_"
                RoleColor = TAB_OUTPUT
            Case Left$(sheetName, Len(STAGING_PREFIX)) = STAGING_PREFIX
                RoleColor = TAB_STAGING
            Case Else
                RoleColor = TAB_INPUT
        End Select

End Function

'
'-------------------------------------------------------------------------------
'
'                                 TABLE HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub PutRow(ByVal ws As Object, ByVal r As Long, ByVal values As Variant)

'
'-------------------------------------------------------------------------------
'                             WRITE A ROW OF VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a list of values into one row of the table area, from the first table column (C).
'
' WHY THIS EXISTS
'   Text is stored as text, so that a reference such as "325ah" is never converted to a
'   date or a number.
'
' INPUTS
'   ws
'     Sheet to write to
'
'   r
'     Row to write
'
'   values
'     Array of the values, in column order
'
' BEHAVIOR
'   A non-empty text value gets the Text number format ("@") before it is written.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.PutRow"

    Dim Index                   As Long         'Position in the array
    Dim ColumnIndex             As Long         'Table column being written

'-------------------------------------------------------------------------------
' WRITE THE VALUES
'-------------------------------------------------------------------------------
    'Start before the first table column
        ColumnIndex = 0
    'Write each value; give a non-empty text the Text format first
        For Index = LBound(values) To UBound(values)
            ColumnIndex = ColumnIndex + 1
            If VarType(values(Index)) = vbString Then
                If values(Index) <> vbNullString Then TableCell(ws, r, ColumnIndex).NumberFormat = "@"
            End If
            TableCell(ws, r, ColumnIndex).Value = values(Index)
        Next Index

End Sub

Private Sub PutSample(ByVal ws As Object, ByVal n As Long, ByVal values As Variant)

'
'-------------------------------------------------------------------------------
'                             WRITE A SAMPLE RECORD
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes input record n (1-based) of an input sheet.
'
' INPUTS
'   ws
'     Input sheet
'
'   n
'     Number of the record: it goes in the n-th row below the header row
'
'   values
'     Array of the values, in column order
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE THE RECORD
'-------------------------------------------------------------------------------
    'Write the values in the row of the record
        PutRow ws, LAYOUT_HEADER_ROW + n, values

End Sub

Private Sub SetWidths(ByVal ws As Object, ByVal widths As Variant)

'
'-------------------------------------------------------------------------------
'                             SET THE COLUMN WIDTHS
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the widths of the table columns of a sheet from a list, starting at the first table
'   column (C).
'
' INPUTS
'   ws
'     Sheet to format
'
'   widths
'     Array of the column widths, in column order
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.SetWidths"

    Dim Index                   As Long         'Position in the array
    Dim ColumnIndex             As Long         'Table column being sized

'-------------------------------------------------------------------------------
' SET THE WIDTHS
'-------------------------------------------------------------------------------
    'Ignore formatting errors
        On Error Resume Next
    'Start before the first table column
        ColumnIndex = 0
    'Set the width of each column from the list
        For Index = LBound(widths) To UBound(widths)
            ColumnIndex = ColumnIndex + 1
            ws.Columns(LAYOUT_FIRST_COL + ColumnIndex - 1).ColumnWidth = widths(Index)
        Next Index
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub WriteSectionHeading( _
    ByVal ws As Object, _
    ByVal r As Long, _
    ByVal text As String, _
    ByVal nCols As Long)
'
'-------------------------------------------------------------------------------
'                            WRITE A SECTION HEADING
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes a section heading in the first table column of a row: navy bold text over a
'   medium navy rule.
'
' INPUTS
'   ws
'     Sheet to write to
'
'   r
'     Row of the heading
'
'   text
'     Text of the heading
'
'   nCols
'     Number of columns the rule spans
'
' BEHAVIOR
'   The text is 14 pt bold, the rule is the bottom border of the first nCols columns, the
'   row is 30 high.
'
' ERROR POLICY
'   The text write raises normally; the formatting ignores errors (On Error Resume Next).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE THE HEADING
'-------------------------------------------------------------------------------
    'Write the text
        TableCell(ws, r, 1).Value = text
    'Ignore formatting errors
        On Error Resume Next
    'Make the text bold, 14 pt, navy
        With TableCell(ws, r, 1).Font
            .Bold = True
            .Size = 14
            .Color = COLOR_INPUT_HEADER
        End With
    'Draw the medium navy rule under the columns
        With ws.Range(TableCell(ws, r, 1), TableCell(ws, r, nCols)).Borders(9)  'xlEdgeBottom
            .LineStyle = 1
            .Weight = -4138  'xlMedium
            .Color = COLOR_INPUT_HEADER
        End With
    'Set the row height
        ws.Rows(r).RowHeight = 30
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Function PutTable( _
    ByVal ws As Object, _
    ByVal r As Long, _
    ByVal tag As String, _
    ByVal title As String, _
    ByVal headers As Variant) As Long
'
'-------------------------------------------------------------------------------
'                         WRITE A TAGGED TABLE HEADING
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the heading of a tagged parameter table: a section heading "[TAG] title" that the
'   engine reads, then a navy header row.
'
' INPUTS
'   ws
'     Sheet to write to
'
'   r
'     Row of the section heading
'
'   tag
'     Tag of the table, written in brackets
'
'   title
'     Title that follows the tag
'
'   headers
'     Array of the column captions
'
' RETURNS
'   The first data row, which is two rows below the heading.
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
    Const PROC_NAME             As String = "M_Setup.PutTable"

    Dim ColumnCount             As Long         'Number of columns of the table

'-------------------------------------------------------------------------------
' WRITE THE HEADING
'-------------------------------------------------------------------------------
    'Count the columns from the captions
        ColumnCount = UBound(headers) - LBound(headers) + 1
    'Write the section heading and the header row
        WriteSectionHeading ws, r, "[" & tag & "]  " & title, ColumnCount
        WriteTableHeader ws, r + 1, headers, COLOR_INPUT_HEADER
    'Return the first data row
        PutTable = r + 2

End Function

Private Sub MarkDuplicateKeys(ByVal ws As Object, ByVal r1 As Long, ByVal r2 As Long)

'
'-------------------------------------------------------------------------------
'                            HIGHLIGHT REPEATED KEYS
'-------------------------------------------------------------------------------
' PURPOSE
'   Highlights a key that repeats in the first column of a Key | Value table, which the run
'   ignores with a warning (#350).
'
' WHY THIS EXISTS
'   The rule is conditional formatting, so it needs no event and follows the cells.
'
' INPUTS
'   ws
'     Sheet of the table
'
'   r1
'     First data row of the table
'
'   r2
'     Last data row of the table
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds a conditional format to the key cells from r1 to the row below r2, which the run
'   reads too. The format applies to a key that is not blank and appears more than once,
'   with the fail fill and the fail text colors. The formula is first written in the
'   language of the running Excel (LocalFormula); when the host does not take it, the
'   English form is used (#350).
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   LocalFormula; COLOR_FAIL_FILL, COLOR_FAIL_TEXT (CORE_Config); TableCell, LiftSheetProtection,
'   RestoreSheetProtection (CORE_Sheet).
'
' NOTES
'   Excel reads a relative reference in a formula added by a macro from the active cell, so
'   the formula finds its own cell with ROW. Excel refuses FormatConditions.Add on a sheet
'   protected for the interface only, even from a macro, so the sheet is opened for the rule and
'   protected again.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.MarkDuplicateKeys"

    Dim KeyRange                As Object       'Key cells and the row below
    Dim FormatRule              As Object       'Conditional format being added
    Dim FirstCellAddress        As String       'Address of the first key cell
    Dim KeyExpression           As String       'Formula text that reads the key of the current row
    Dim EnglishFormula          As String       'Rule formula in English
    Dim WasLifted               As Boolean      'True when the sheet was protected and is open for the rule

'-------------------------------------------------------------------------------
' ADD THE RULE
'-------------------------------------------------------------------------------
    'Ignore errors from the host
        On Error Resume Next
    'Open a protected sheet: a macro cannot add a conditional format to one protected for the interface only
        WasLifted = LiftSheetProtection(ws)
    'Take the key cells and the row below, which the run reads too
        Set KeyRange = ws.Range(TableCell(ws, r1, 1), TableCell(ws, r2 + 1, 1))
    'Build the formula: a key that is not blank and appears more than once
        FirstCellAddress = TableCell(ws, r1, 1).Address
        KeyExpression = "INDEX(" & KeyRange.Address & ",ROW()-ROW(" & FirstCellAddress & ")+1)"
        EnglishFormula = "=AND(" & KeyExpression & "<>"""",COUNTIF(" & KeyRange.Address & "," & KeyExpression & ")>1)"
    'FormatConditions.Add reads its formula in the language of the Excel that runs it, so the local
    'form comes first; the English form is the fallback for a host that takes it (#350)
        Set FormatRule = KeyRange.FormatConditions.Add(2, , LocalFormula(ws, EnglishFormula))
        If FormatRule Is Nothing Then
            Err.Clear
            Set FormatRule = KeyRange.FormatConditions.Add(2, , EnglishFormula)
        End If
    'Color the repeated key with the fail fill and text
        FormatRule.Interior.Color = COLOR_FAIL_FILL
        FormatRule.Font.Color = COLOR_FAIL_TEXT
    'Protect the sheet again
        If WasLifted Then RestoreSheetProtection ws
    'Restore normal error handling
        On Error GoTo 0
    'Release the object references
        Set KeyRange = Nothing
        Set FormatRule = Nothing

End Sub

Private Function LocalFormula(ByVal ws As Object, ByVal english As String) As String

'
'-------------------------------------------------------------------------------
'                    TRANSLATE A FORMULA TO THE LOCAL EXCEL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a formula in the language and separators of the running Excel.
'
' INPUTS
'   ws
'     Sheet whose cell BH1, beyond the used columns, is used as the scratch cell
'
'   english
'     Formula in English
'
' RETURNS
'   The local form, or the English form when the host has no FormulaLocal.
'
' BEHAVIOR
'   Writes the English form into a scratch cell, reads FormulaLocal, clears the cell and
'   reads UsedRange so that Excel drops the cell from the used range.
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.LocalFormula"

    Dim ScratchCell             As Object       'Cell BH1, used to translate the formula
    Dim UsedArea                As Object       'Used range, read to reset it after the scratch cell

'-------------------------------------------------------------------------------
' TRANSLATE
'-------------------------------------------------------------------------------
    'Ignore errors from the host
        On Error Resume Next
    'Write the English form, read the local form and clear the cell. The cell is not the last one
    'of the sheet: it would stretch the used range to the last row and column, and a check that walks
    'the used range cell by cell would not end
        Set ScratchCell = ws.Cells(1, 60)
        ScratchCell.Formula = english
        LocalFormula = ScratchCell.FormulaLocal
        ScratchCell.Clear
    'Read the used range, which makes Excel drop the cleared cell from it
        Set UsedArea = ws.UsedRange
    'Restore normal error handling
        On Error GoTo 0
    'Fall back to the English form when there is no local form
        If LocalFormula = vbNullString Then LocalFormula = english
    'Release the object references
        Set ScratchCell = Nothing
        Set UsedArea = Nothing

End Function

Private Sub FormatParamRows( _
    ByVal ws As Object, _
    ByVal r1 As Long, _
    ByVal r2 As Long, _
    ByVal nCols As Long, _
    ByVal firstValueCol As Long, _
    ByVal lastValueCol As Long, _
    ByVal pctCols As String, _
    Optional ByVal keyTable As Boolean = False)
'
'-------------------------------------------------------------------------------
'                     FORMAT THE ROWS OF A PARAMETER TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Formats the data rows of a parameter table: the editable columns in the input fill,
'   percentages where the column (or, in Key | Value tables, the key) denotes a rate.
'
' WHY THIS EXISTS
'   The parameter tables of the P_* sheets and of Control share one set of formats.
'
' INPUTS
'   ws
'     Sheet of the table
'
'   r1
'     First data row
'
'   r2
'     Last data row
'
'   nCols
'     Number of columns of the table
'
'   firstValueCol
'     First editable column
'
'   lastValueCol
'     Last editable column
'
'   pctCols
'     Comma-separated list of the columns shown as percentages, or KEY to choose by the key
'     in the first column (RHO*, RW*, GAMMA*, THETA, ALPHA)
'
'   keyTable
'     True for a Key | Value table: repeated keys are highlighted
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Formats the borders and fonts of the rows, optionally marks repeated keys, fills the
'   editable cells with the input fill and unlocks them, makes the first column bold and
'   sets the percentage format on the numeric cells that qualify.
'
' ERROR POLICY
'   The formatting is best effort (On Error Resume Next).
'
' DEPENDENCIES
'   FormatDataRows, TableCell (CORE_Sheet); IsNumber (CORE_Util); MarkDuplicateKeys;
'   COLOR_INPUT_CELL (CORE_Config).
'
' NOTES
'   The editable cells stay editable on a protected sheet (#349).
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
    Const PROC_NAME             As String = "M_Setup.FormatParamRows"

    Dim RowIndex                As Long         'Row being formatted
    Dim ColumnIndex             As Long         'Column being formatted
    Dim KeyName                 As String       'Upper-case key of the row

'-------------------------------------------------------------------------------
' FORMAT THE ROWS
'-------------------------------------------------------------------------------
    'Format the borders and the fonts of the data rows
        FormatDataRows ws, r1, r2, nCols, 0, "", False
    'Highlight repeated keys in a Key | Value table
        If keyTable Then MarkDuplicateKeys ws, r1, r2
    'Ignore formatting errors
        On Error Resume Next
    'Fill the editable columns with the input fill and unlock them: editable on a protected sheet (#349)
        ws.Range(TableCell(ws, r1, firstValueCol), TableCell(ws, r2, lastValueCol)).Interior.Color = COLOR_INPUT_CELL
        ws.Range(TableCell(ws, r1, firstValueCol), TableCell(ws, r2, lastValueCol)).Locked = False
    'Make the first column bold
        ws.Range(TableCell(ws, r1, 1), TableCell(ws, r2, 1)).Font.Bold = True
    'Show the cells of the percentage columns, or the rate keys of a Key | Value table, as percentages;
    'the compare mode 0 of InStr is vbBinaryCompare
        For RowIndex = r1 To r2
            For ColumnIndex = firstValueCol To lastValueCol
                If InStr(1, "," & pctCols & ",", "," & CStr(ColumnIndex) & ",", 0) > 0 Then
                    If IsNumber(TableCell(ws, RowIndex, ColumnIndex).Value) Then
                        TableCell(ws, RowIndex, ColumnIndex).NumberFormat = "0.0##%"
                    End If
                ElseIf pctCols = "KEY" Then
                    KeyName = UCase$(CStr(TableCell(ws, RowIndex, 1).Value))
                    If (Left$(KeyName, 3) = "RHO" Or Left$(KeyName, 2) = "RW" Or Left$(KeyName, 5) = "GAMMA" Or _
                        KeyName = "THETA" Or KeyName = "ALPHA") And IsNumber(TableCell(ws, RowIndex, ColumnIndex).Value) Then
                        TableCell(ws, RowIndex, ColumnIndex).NumberFormat = "0.0##%"
                    End If
                End If
            Next ColumnIndex
        Next RowIndex
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub WrapColumn(ByVal ws As Object, ByVal r1 As Long, ByVal r2 As Long, ByVal k As Long)

'
'-------------------------------------------------------------------------------
'                     WRAP A COLUMN AND SET THE ROW HEIGHTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Wraps column k of rows r1 to r2 and sets each row high enough for its lines.
'
' WHY THIS EXISTS
'   AutoFit measured the text in the fallback font of the headless build, which is narrower
'   than Aptos, so Excel cut the second line off (#206).
'
' INPUTS
'   ws
'     Sheet of the table
'
'   r1
'     First row
'
'   r2
'     Last row
'
'   k
'     Table column to wrap
'
' BEHAVIOR
'   The line count is the same on every host: words, broken after a hyphen too, filled into
'   1.2 characters per unit of column width (Excel fit 50 characters of these texts into a
'   column 40 wide). A row that needs more than one line gets 4 + 13.5 points per line.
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WrapColumn"

    Dim RowIndex                As Long         'Row being sized
    Dim LineCount               As Long         'Lines the text needs
    Dim CharsPerLine            As Long         'Characters that fit in one line

'-------------------------------------------------------------------------------
' WRAP THE COLUMN
'-------------------------------------------------------------------------------
    'Ignore formatting errors
        On Error Resume Next
    'Turn the wrap on for the cells of the column
        ws.Range(TableCell(ws, r1, k), TableCell(ws, r2, k)).WrapText = True
    'Compute how many characters fit in one line of the column
        CharsPerLine = Int(ws.Columns(LAYOUT_FIRST_COL + k - 1).ColumnWidth * 1.2)
    'Set the height of each row from the lines its text needs
        For RowIndex = r1 To r2
            LineCount = WrappedLines(CStr(TableCell(ws, RowIndex, k).Value), CharsPerLine)
            If LineCount > 1 Then ws.Rows(RowIndex).RowHeight = 4 + 13.5 * LineCount
        Next RowIndex
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Function WrappedLines(ByVal text As String, ByVal perLine As Long) As Long

'
'-------------------------------------------------------------------------------
'                           COUNT THE LINES OF A TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the lines that a text needs at perLine characters a line, breaking at spaces and
'   after hyphens.
'
' WHY THIS EXISTS
'   Every host gets the same line count, unlike AutoFit.
'
' INPUTS
'   text
'     Text to measure
'
'   perLine
'     Characters that fit in one line
'
' RETURNS
'   The number of lines, at least 1. 1 when perLine is less than 1 or the text is empty.
'
' BEHAVIOR
'   Splits the text into words, breaking after a hyphen too. Fills the words into lines,
'   with one space between words except after a hyphen. A word longer than a line takes as
'   many lines as its length needs.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   tests/test_template.py repeats this algorithm in Python to check the row heights.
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
    Const PROC_NAME             As String = "M_Setup.WrappedLines"

    Dim WordList                As Variant      'Words of the text
    Dim Index                   As Long         'Loop counter
    Dim CurrentWord             As String       'Word being placed
    Dim UsedChars               As Long         'Characters used in the current line
    Dim LineCount               As Long         'Lines counted so far
    Dim GapChars                As Long         'Space before the word, 0 or 1
    Dim AfterHyphen             As Boolean      'True when the previous word ended with a hyphen

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Start with one line
        WrappedLines = 1
    'Return one line when there is no width or no text
        If perLine < 1 Or Len(text) = 0 Then Exit Function
    'Split the text into words, breaking after each hyphen
        LineCount = 1
        WordList = Split(Replace(text, "-", "- "), " ")

'-------------------------------------------------------------------------------
' COUNT THE LINES
'-------------------------------------------------------------------------------
    'Place each word on the current line or on a new one
        For Index = LBound(WordList) To UBound(WordList)
            CurrentWord = WordList(Index)
            If Len(CurrentWord) > 0 Then
                If UsedChars > 0 And Not AfterHyphen Then
                    GapChars = 1
                Else
                    GapChars = 0
                End If
                If UsedChars > 0 And UsedChars + GapChars + Len(CurrentWord) > perLine Then
                    LineCount = LineCount + 1
                    UsedChars = 0
                    GapChars = 0
                End If
                UsedChars = UsedChars + GapChars + Len(CurrentWord)
                Do While UsedChars > perLine
                    LineCount = LineCount + 1
                    UsedChars = UsedChars - perLine
                Loop
                AfterHyphen = (Right$(CurrentWord, 1) = "-")
            End If
        Next Index

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the line count
        WrappedLines = LineCount

End Function

'
'-------------------------------------------------------------------------------
'
'                          BUTTONS AND WINDOW SETTINGS
'
'-------------------------------------------------------------------------------
'

Private Sub AddButtonRow(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                         ADD THE BUTTON ROW OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the command buttons of a sheet as one row of rounded rectangles in its title bar,
'   right-aligned to the bar and never over the title.
'
' WHY THIS EXISTS
'   The buttons of a sheet come from SheetButtons and sit in one row of its title bar
'   (#347). They are shapes with a macro assigned, so that they follow the cells and look
'   like the rest of the workbook.
'
' INPUTS
'   ws
'     Sheet that receives the buttons
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the buttons of the sheet and removes the ones already there. A sheet without
'   buttons ends there. Otherwise sizes each button from its caption (24 + 7.2 per
'   character, 6 between them), finds the right end of the title bar by walking back from
'   column 60, and places the row so that it ends 8 points before that edge, or at
'   LAYOUT_BUTTONS_RIGHT points when the bar ends further right, but never starts before the
'   end of the title. Each button is a rounded rectangle named btn_ plus its
'   macro, with its caption, its macro (OnAction) and placement xlMove, so that it follows
'   the cells when column A is hidden. The command that runs the calculation is navy with
'   white text; the others are light blue with navy text. Each has a navy line of 0.75
'   points and Aptos 11 pt bold text.
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   SheetButtons, RemoveButtons; FONT_NAME, COLOR_TITLE_BAR, COLOR_INPUT_HEADER,
'   COLOR_TOTAL_FILL, COLOR_WHITE (CORE_Config).
'
' NOTES
'   Each button is 19.5 pt high. A button clips its caption rather than wrapping it.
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
    Const PROC_NAME             As String = "M_Setup.AddButtonRow"

    Dim ButtonDefs              As Variant      'Buttons of the sheet, or Empty
    Dim Index                   As Long         'Loop counter
    Dim ButtonCount             As Long         'Number of buttons
    Dim TotalWidth              As Double       'Width of the whole row
    Dim ButtonLeft              As Double       'Left edge of the next button
    Dim BarRight                As Double       'Right end of the title bar
    Dim TitleEnd                As Double       'Estimated right end of the title text
    Dim ColumnIndex             As Long         'Column being tested
    Dim Button                  As Object       'Button being added
    Dim ButtonWidths()          As Double       'Width of each button
    Dim IsPrimary               As Boolean      'True for the button that runs the calculation

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Read the buttons of the sheet
        ButtonDefs = SheetButtons(ws.Name)
    'Remove the buttons that are already on the sheet
        RemoveButtons ws
    'Leave when the sheet has no buttons
        If IsEmpty(ButtonDefs) Then Exit Sub
    'Ignore formatting errors
        On Error Resume Next

'-------------------------------------------------------------------------------
' MEASURE THE ROW
'-------------------------------------------------------------------------------
    'Size each button from its caption and add the widths and the gaps
        ButtonCount = UBound(ButtonDefs) - LBound(ButtonDefs) + 1
        ReDim ButtonWidths(0 To ButtonCount - 1)
        For Index = 0 To ButtonCount - 1
            ButtonWidths(Index) = 24 + 7.2 * Len(CStr(ButtonDefs(LBound(ButtonDefs) + Index)(0)))
            TotalWidth = TotalWidth + ButtonWidths(Index) + IIf(Index < ButtonCount - 1, 6, 0)
        Next Index
    'Find the right end of the title bar, walking back from column 60
        For ColumnIndex = 60 To 1 Step -1
            If ws.Cells(2, ColumnIndex).Interior.Color = COLOR_TITLE_BAR Then
                BarRight = ws.Cells(2, ColumnIndex).Left + ws.Cells(2, ColumnIndex).Width
                Exit For
            End If
        Next ColumnIndex
    'Estimate where the title text ends
        TitleEnd = ws.Cells(2, LAYOUT_FIRST_COL).Left + 11 * Len(CStr(ws.Cells(2, LAYOUT_FIRST_COL).Value)) + 18
    'Right-align the row to the bar, or end it at LAYOUT_BUTTONS_RIGHT on a wide sheet so it
    'stays in view, but never over the title (#670)
        ButtonLeft = BarRight - TotalWidth - 8
        If ButtonLeft + TotalWidth > LAYOUT_BUTTONS_RIGHT Then ButtonLeft = LAYOUT_BUTTONS_RIGHT - TotalWidth
        If ButtonLeft < TitleEnd Then ButtonLeft = TitleEnd

'-------------------------------------------------------------------------------
' ADD THE BUTTONS
'-------------------------------------------------------------------------------
    'Add each button as a rounded rectangle with its caption, macro and style
        For Index = 0 To ButtonCount - 1
            Set Button = Nothing
            'Add a rounded rectangle (msoShapeRoundedRectangle)
            Set Button = ws.Shapes.AddShape(5, ButtonLeft, ws.Cells(2, 1).Top + 3.5, _
                ButtonWidths(Index), 19.5)
            If Not Button Is Nothing Then
                IsPrimary = (CStr(ButtonDefs(LBound(ButtonDefs) + Index)(1)) = "RunFRTB")
                Button.Name = "btn_" & CStr(ButtonDefs(LBound(ButtonDefs) + Index)(1))
                Button.OnAction = CStr(ButtonDefs(LBound(ButtonDefs) + Index)(1))
                Button.Placement = 2  'xlMove: follows its cells and keeps its size
                Button.Adjustments.Item(1) = 0.28
                Button.Shadow.Visible = 0
                Button.Fill.ForeColor.RGB = IIf(IsPrimary, COLOR_INPUT_HEADER, COLOR_TOTAL_FILL)
                Button.Line.ForeColor.RGB = COLOR_INPUT_HEADER
                Button.Line.Weight = 0.75
                Button.TextFrame2.WordWrap = 0
                Button.TextFrame2.MarginLeft = 5.67
                Button.TextFrame2.MarginRight = 5.67
                Button.TextFrame2.MarginTop = 0
                Button.TextFrame2.MarginBottom = 0
                Button.TextFrame2.VerticalAnchor = 3  'msoAnchorMiddle
                Button.TextFrame2.TextRange.Text = CStr(ButtonDefs(LBound(ButtonDefs) + Index)(0))
                Button.TextFrame2.TextRange.ParagraphFormat.Alignment = 2  'msoAlignCenter
                Button.TextFrame2.TextRange.Font.Name = FONT_NAME
                Button.TextFrame2.TextRange.Font.Size = 11
                Button.TextFrame2.TextRange.Font.Bold = -1
                Button.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(IsPrimary, COLOR_WHITE, COLOR_INPUT_HEADER)
            End If
            ButtonLeft = ButtonLeft + ButtonWidths(Index) + 6
        Next Index
    'Restore normal error handling
        On Error GoTo 0
    'Release the object reference
        Set Button = Nothing

End Sub

Public Function SheetButtons(ByVal sheetName As String) As Variant

'
'-------------------------------------------------------------------------------
'                         RETURN THE BUTTONS OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the buttons of a sheet as one Array(caption, macro) each, or Empty.
'
' WHY THIS EXISTS
'   The buttons depend on the role of the sheet: the run and its companions, Clear outputs
'   on every output sheet, and the regression test on its own sheet.
'
' INPUTS
'   sheetName
'     Name of the sheet
'
' RETURNS
'   An array of Array(caption, macro name) items, or Empty for a sheet without buttons:
'     - Control: Run FRTB-ASA, Clear outputs, Run regression test
'     - Results: Run FRTB-ASA, Clear outputs
'     - Log and the Out_* sheets: Clear outputs
'     - the test sheet: Run regression test
'   In a production workbook, without the regression test, Control has no Run
'   regression test and the test sheet no button (#597).
'     - each staging sheet: Import <kind> file, Validate staging, Commit import
'
' BEHAVIOR
'   Builds the three items, then picks the list by the sheet name, with the test item
'   only when RegressionTestAvailable (M_Main). The items of the
'   staging sheets are written in full, one list per sheet, so that the press
'   feedback test finds every macro.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Sheet name constants (CORE_Config); RegressionTestAvailable (M_Main).
'
' NOTES
'   The macros are RunFRTB, ClearOutputs and Test_RunRegression; on the staging sheets
'   the import command of the kind, ValidateStaging, CommitStaging (#529) and
'   ClearStagingSheet (#671).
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
    Const PROC_NAME             As String = "M_Setup.SheetButtons"

    Dim RunItem                 As Variant      'Caption and macro of the run button
    Dim ClearItem               As Variant      'Caption and macro of the clear button
    Dim TestItem                As Variant      'Caption and macro of the test button
    Dim HasTest                 As Boolean      'True when the workbook has the regression test

'-------------------------------------------------------------------------------
' DEFINE THE BUTTONS
'-------------------------------------------------------------------------------
    'Define the run, clear and test buttons
        RunItem = Array("Run FRTB-ASA", "RunFRTB")
        ClearItem = Array("Clear outputs", "ClearOutputs")
        TestItem = Array("Run regression test", "Test_RunRegression")
    'Leave the test button out of a production workbook, which has no test modules
        HasTest = RegressionTestAvailable()

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Choose the list of buttons by the name of the sheet
        Select Case True
            Case sheetName = SH_CONTROL And HasTest
                SheetButtons = Array(RunItem, ClearItem, TestItem)
            Case sheetName = SH_CONTROL
                SheetButtons = Array(RunItem, ClearItem)
            Case sheetName = SH_RESULTS
                SheetButtons = Array(RunItem, ClearItem)
            Case sheetName = SH_LOG, Left$(sheetName, 4) = "Out_"
                SheetButtons = Array(ClearItem)
            Case sheetName = SH_TEST And HasTest
                SheetButtons = Array(TestItem)
            Case sheetName = SH_TEST
                SheetButtons = Empty
            Case sheetName = SH_IMP_DELTA
                SheetButtons = Array(Array("Import Delta file", "ImportDeltaCsv"), _
                    Array("Validate staging", "ValidateStaging"), Array("Commit import", "CommitStaging"), _
                    Array("Clear import", "ClearStagingSheet"))
            Case sheetName = SH_IMP_VEGA
                SheetButtons = Array(Array("Import Vega file", "ImportVegaCsv"), _
                    Array("Validate staging", "ValidateStaging"), Array("Commit import", "CommitStaging"), _
                    Array("Clear import", "ClearStagingSheet"))
            Case sheetName = SH_IMP_CURV
                SheetButtons = Array(Array("Import Curvature file", "ImportCurvatureCsv"), _
                    Array("Validate staging", "ValidateStaging"), Array("Commit import", "CommitStaging"), _
                    Array("Clear import", "ClearStagingSheet"))
            Case sheetName = SH_IMP_DRC
                SheetButtons = Array(Array("Import DRC file", "ImportDrcCsv"), _
                    Array("Validate staging", "ValidateStaging"), Array("Commit import", "CommitStaging"), _
                    Array("Clear import", "ClearStagingSheet"))
            Case sheetName = SH_IMP_DRC_SEC
                SheetButtons = Array(Array("Import DRC_SEC file", "ImportDrcSecCsv"), _
                    Array("Validate staging", "ValidateStaging"), Array("Commit import", "CommitStaging"), _
                    Array("Clear import", "ClearStagingSheet"))
            Case sheetName = SH_IMP_RRAO
                SheetButtons = Array(Array("Import RRAO file", "ImportRraoCsv"), _
                    Array("Validate staging", "ValidateStaging"), Array("Commit import", "CommitStaging"), _
                    Array("Clear import", "ClearStagingSheet"))
            Case Else
                SheetButtons = Empty
        End Select

End Function

Private Sub RemoveButtons(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                         REMOVE THE BUTTONS OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the buttons of a sheet: the shapes named btn_, and any form-control button
'   that an older build left.
'
' INPUTS
'   ws
'     Sheet to clear
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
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
    Dim ShapeIndex              As Long         'Shape being tested, counted down

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Delete the button shapes and any form-control button; ignore a host that refuses
        On Error Resume Next
        For ShapeIndex = ws.Shapes.Count To 1 Step -1
            If Left$(ws.Shapes(ShapeIndex).Name, 4) = "btn_" Then ws.Shapes(ShapeIndex).Delete
        Next ShapeIndex
        ws.Buttons.Delete
        On Error GoTo 0

End Sub

Public Function FirstScrollingRow(ByVal sheetName As String) As Long

'
'-------------------------------------------------------------------------------
'                 RETURN THE FIRST ROW OF A SHEET THAT SCROLLS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the first row below the frozen rows of a managed sheet, or 0 for Cover, which
'   has no panes.
'
' WHY THIS EXISTS
'   ApplyWindowSettings freezes the rows above it, and the navigation bar starts its lower
'   part below the deepest of them on every sheet (#674); one rule serves both.
'
' INPUTS
'   sheetName
'     Name of the sheet
'
' RETURNS
'   0 for Cover; LAYOUT_FIRST_DATA_ROW for the In_*, Out_* sheets, Log and Results;
'   STAGING_FIRST_DATA_ROW for the Import_* sheets; LAYOUT_HEADER_ROW + 2 for Control,
'   Test_Expected and the P_* sheets; 4 for any other sheet.
'
' BEHAVIOR
'   Reads the kind of sheet from its name, as ApplyWindowSettings freezes it.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   SH_COVER, SH_LOG, SH_RESULTS, SH_CONTROL, SH_TEST, STAGING_PREFIX, LAYOUT_FIRST_DATA_ROW,
'   STAGING_FIRST_DATA_ROW, LAYOUT_HEADER_ROW (CORE_Config).
'
' NOTES
'   TEST_Acceptance.CheckNavigation reads it to check the bar against the frozen rows.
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
    Const PROC_NAME             As String = "M_Setup.FirstScrollingRow"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Choose the row by the kind of sheet
        If sheetName = SH_COVER Then
            FirstScrollingRow = 0
        ElseIf Left$(sheetName, 3) = "In_" Or Left$(sheetName, 4) = "Out_" Or sheetName = SH_LOG Or _
            sheetName = SH_RESULTS Then
            FirstScrollingRow = LAYOUT_FIRST_DATA_ROW
        ElseIf Left$(sheetName, Len(STAGING_PREFIX)) = STAGING_PREFIX Then
            FirstScrollingRow = STAGING_FIRST_DATA_ROW
        ElseIf sheetName = SH_CONTROL Or sheetName = SH_TEST Or Left$(sheetName, 2) = "P_" Then
            FirstScrollingRow = LAYOUT_HEADER_ROW + 2
        Else
            FirstScrollingRow = 4
        End If

End Function

Private Sub ApplyWindowSettings()

'
'-------------------------------------------------------------------------------
'                           APPLY THE WINDOW SETTINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Hides the gridlines and freezes the panes below the table header on every managed sheet,
'   with columns A and B frozen and no other, so the navigation bar stays in view.
'
' WHY THIS EXISTS
'   Needs each sheet to be active once. Every sheet freezes the bar and its gutter (columns
'   A and B) and the rows above its table, and nothing else.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each managed sheet: activates it, hides the gridlines, removes the panes and freezes
'   new ones:
'     - In_*, Out_* and Log: the rows above the first data row and columns A and B
'     - Results: the rows above the first data row and columns A and B
'     - the Import_* sheets: the rows above the first staged row and columns A and B
'     - Control, the test sheet and the P_* sheets: rows 1 to 6, the header row and the row
'       below it, and columns A and B
'     - Cover: no panes, and the row and column headings hidden too (#611)
'     - any other sheet: rows 1 to 3 and columns A and B
'   Then selects A1.
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   ActiveWindow of the Excel application; FirstScrollingRow; ManagedSheets (CORE_Config).
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "M_Setup.ApplyWindowSettings"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter
    Dim CurrentSheet            As Object       'Sheet being set up
    Dim FirstRow                As Long         'First row that scrolls, or 0 for no panes

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Read the managed sheet names
        SheetNames = ManagedSheets()
    'Ignore errors from the host
        On Error Resume Next

'-------------------------------------------------------------------------------
' SET UP THE SHEETS
'-------------------------------------------------------------------------------
    'Activate each sheet, hide the gridlines and freeze the panes chosen by the kind of sheet
        For Index = LBound(SheetNames) To UBound(SheetNames)
            Set CurrentSheet = ThisWorkbook.Worksheets(CStr(SheetNames(Index)))
            CurrentSheet.Activate
            Application.ActiveWindow.DisplayGridlines = False
            Application.ActiveWindow.FreezePanes = False
            Application.ActiveWindow.DisplayHeadings = (CurrentSheet.Name <> SH_COVER)
            'Freeze the rows above the first row that scrolls; the cover has no table to keep
            'in view, and no panes
            FirstRow = FirstScrollingRow(CurrentSheet.Name)
            If FirstRow > 0 Then
                CurrentSheet.Cells(FirstRow, LAYOUT_FIRST_COL).Select
                Application.ActiveWindow.FreezePanes = True
            End If
            CurrentSheet.Cells(1, 1).Select
        Next Index
    'Restore normal error handling
        On Error GoTo 0
    'Release the object reference
        Set CurrentSheet = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 README SHEET
'
'-------------------------------------------------------------------------------
'

Private Sub BuildReadme()

'
'-------------------------------------------------------------------------------
'                            BUILD THE README SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the README sheet: the frame and three guide blocks, "How to use", "Input
'   conventions" and "Sheet map".
'
' WHY THIS EXISTS
'   The sheet tells the user how to run the workbook and how to fill the input sheets.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the frame and sets the column widths. Then writes each block as a section heading
'   followed by guide rows (label | text): seven usage steps, seven input conventions and
'   two sheet-map rows.
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the text writes raise normally.
'
' DEPENDENCIES
'   ApplyFrame, SetWidths, WriteSectionHeading, WriteGuideRows; APP_TITLE, APP_VERSION
'   (CORE_Config).
'
' NOTES
'   The subtitle names the version and states that the results are not validated for
'   regulatory use.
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
    Const PROC_NAME             As String = "M_Setup.BuildReadme"

    Dim ReadmeSheet             As Object       'README sheet
    Dim RowIndex                As Long         'Row being written

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Locate the README sheet
        Set ReadmeSheet = GetSheet(SH_README)
    'Write the frame and set the column widths
        ApplyFrame ReadmeSheet, "ReadMe", APP_TITLE & " (CRR Articles 325c-325ay) in Excel VBA. Version " & APP_VERSION & _
            ": results are not validated for regulatory use.", 4
        SetWidths ReadmeSheet, Array(55, 150)

'-------------------------------------------------------------------------------
' WRITE THE GUIDE
'-------------------------------------------------------------------------------
    'Write the "How to use" block
        RowIndex = 5
        WriteSectionHeading ReadmeSheet, RowIndex, "How to use", 2
        RowIndex = WriteGuideRows(ReadmeSheet, RowIndex + 1, Array( _
            "1. Enable macros", "Open the .xlsm and click Enable Content. If Excel shows that macros are blocked, close the file, open its Properties, tick Unblock and reopen it.", _
            "2. Settings", "Control: reporting currency and the switches (sqrt(2) for the most liquid GIRR currencies and FX pairs, on as the CRR requires; FX curvature divisor). Cream cells are inputs.", _
            "3. Sensitivities", "In_Delta, In_Vega, In_Curvature: one row per sensitivity, in the reporting currency. Rows with the same risk factor are netted.", _
            "4. Positions", "In_DRC: one row per position for the default risk charge. In_DRC_SEC: one row per securitization position, outside or in the ACTP. In_RRAO: gross notional of instruments with residual risks, by category of P_RRAO.", _
            "5. Run", "Click Run FRTB-ASA (macro RunFRTB). Results, Out_*, Out_Summary and Log are rewritten on every run.", _
            "6. Review", "Log lists every rejected row with the reason; a rejected row is never counted as zero. Results shows the capital by risk class, component and correlation scenario.", _
            "7. Test", "Test_Expected compares the sample portfolio with values from an independent reference implementation (Run regression test, development build)."))
    'Write the "Input conventions" block
        RowIndex = RowIndex + 1
        WriteSectionHeading ReadmeSheet, RowIndex, "Input conventions", 2
        RowIndex = WriteGuideRows(ReadmeSheet, RowIndex + 1, Array( _
            "Risk classes", "GIRR, CSR_NS (credit spread, non-securitization), CSR_SEC_NCTP (credit spread, securitization not in the correlation trading portfolio), CSR_SEC_CTP (credit spread, securitization in the alternative correlation trading portfolio, ACTP), EQ, COM, FX. An ACTP position also goes to In_RRAO as OTHER (CRR Article 325u(2)(b)(ii)); its hedges do not.", _
            "Buckets", "GIRR and FX: ISO currency code, one for all variants of a currency (KRW, not KRO). CSR_NS 1-20 as in CRR Article 325ah (delta: bucket 10 as 10A, credit quality step 1, or 10B, steps 2 to 3), CSR_SEC_NCTP 1-25 as in CRR Article 325am (SEC-ERBA credit quality), CSR_SEC_CTP 1-18 as in CRR Article 325ak, EQ 1-13 as in CRR Article 325ap, COM 1-11 with 3A and 3B as in CRR Article 325as (see the P_* sheets).", _
            "Qualifier", "GIRR: curve name; XCCY: the currency the basis is over, EUR or USD, not the bucket's own; INFLATION: not read, one risk factor per currency. CSR_NS and EQ: issuer or index. CSR_SEC_NCTP: tranche. CSR_SEC_CTP: issuer of an underlying exposure. COM: commodity. FX: the currency.", _
            "Sub-type", "GIRR: YIELD, INFLATION or XCCY; curvature YIELD only. CSR_NS, CSR_SEC_NCTP and CSR_SEC_CTP: BOND or CDS. EQ: SPOT or REPO; vega and curvature SPOT only. COM: delivery location. FX: none.", _
            "Tenors", "GIRR 0.25-30y, CSR 0.5-10y, COM 0.25-30y (0, spot, goes to 0.25y); vega option and GIRR underlying maturities 0.5, 1, 3, 5, 10y. GIRR INFLATION and XCCY vega: option maturity only.", _
            "Amounts", "Sensitivities as defined in CRR Articles 325r and 325s (for example GIRR: PV change for 1bp / 0.0001). Vega: vega x implied volatility. Curvature: CVR up and CVR down per risk factor; References reporting ccy TRUE marks FX options that reference the reporting currency (CRR Article 325q(5)).", _
            "DRC", "Signed notional and market value (negative for shorts), maturity in years (cash equity: 0.25 or at least 1, CRR Article 325x(4)), bucket CORP, SOV or LGM, credit quality CQS1 ... CQS6, UNRATED, DEFAULTED or ZERO_RW, seniority EQUITY, NON_SENIOR, SENIOR or COVERED.", _
            "DRC securitizations", "Portfolio NCTP or CTP, pool and tranche, bucket of DRC_SEC_BUCKETS (NCTP) or the index (CTP), product TRANCHED or NON_TRANCHED, risk weight of the tranche in the non-trading book or, for a non-tranched ACTP hedge, its credit quality; signed market value, maturity in years, cash Y or N (CRR Articles 325z-325ad)."))
    'Write the "Sheet map" block
        RowIndex = RowIndex + 1
        WriteSectionHeading ReadmeSheet, RowIndex, "Sheet map", 2
        RowIndex = WriteGuideRows(ReadmeSheet, RowIndex + 1, Array( _
            "Cover", "The first sheet: what the file is, the state of its last run and links to start from. The entity and the classification under its links come from [IDENTITY] on Control.", _
            "Where is a sheet", "Home lists every sheet with its role and links to it. On every other sheet but Cover the bar in column A does the same.", _
            "Tab colors", "Navy: Cover, Home and README. Gold: inputs and parameters (Control, In_*, P_*); parameter codes in column C are read by the engine, and only cream cells are meant to be changed. Blue: outputs (Results, Out_*, Log). Green: Test_Expected."))
    'Give the first row of text the height Home has, whatever it wraps to
        ReadmeSheet.Rows(LAYOUT_FIRST_DATA_ROW).RowHeight = LAYOUT_LEAD_ROW_HEIGHT
    'Release the object reference
        Set ReadmeSheet = Nothing

End Sub

Private Function WriteGuideRows(ByVal ws As Object, ByVal r As Long, ByVal pairs As Variant) As Long

'
'-------------------------------------------------------------------------------
'                        WRITE THE GUIDE ROWS OF A BLOCK
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes two-column guide rows (label | text) with dashed inner borders and a thin outer
'   border.
'
' WHY THIS EXISTS
'   The README sheet shows its text as blocks of label and text rows.
'
' INPUTS
'   ws
'     Sheet to write to
'
'   r
'     First row of the block
'
'   pairs
'     Array of label and text values: label, text, label, text, ...
'
' RETURNS
'   The row after the block.
'
' BEHAVIOR
'   Writes each pair in the first two table columns, wraps the text, draws the borders,
'   makes the labels bold, sets the text to 9 pt and the rows to 33.95 points, and extends
'   the print area.
'
' ERROR POLICY
'   The writes raise normally; the formatting ignores errors (On Error Resume Next).
'
' DEPENDENCIES
'   TableCell, FormatBorders, ExtendPrintArea (CORE_Sheet); COLOR_GRID (CORE_Config).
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
    Const PROC_NAME             As String = "M_Setup.WriteGuideRows"

    Dim Index                   As Long         'Position in the array
    Dim FirstRow                As Long         'First row of the block

'-------------------------------------------------------------------------------
' WRITE THE ROWS
'-------------------------------------------------------------------------------
    'Remember the first row of the block
        FirstRow = r
    'Write each label and text pair in its row
        For Index = LBound(pairs) To UBound(pairs) Step 2
            TableCell(ws, r, 1).Value = pairs(Index)
            TableCell(ws, r, 2).Value = pairs(Index + 1)
            r = r + 1
        Next Index

'-------------------------------------------------------------------------------
' FORMAT THE BLOCK
'-------------------------------------------------------------------------------
    'Ignore formatting errors
        On Error Resume Next
    'Wrap the text of the block
        With ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, r - 1, 2))
            .WrapText = True
        End With
    'Draw the dashed inner borders
        FormatBorders ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, r - 1, 2)), COLOR_GRID, -4115
    'Draw the thin outer border
        With ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, r - 1, 2))
            .Borders(7).LineStyle = 1  'xlEdgeLeft
            .Borders(8).LineStyle = 1  'xlEdgeTop
            .Borders(9).LineStyle = 1  'xlEdgeBottom
            .Borders(10).LineStyle = 1  'xlEdgeRight
        End With
    'Make the labels bold and the texts 9 pt
        ws.Range(TableCell(ws, FirstRow, 1), TableCell(ws, r - 1, 1)).Font.Bold = True
        ws.Range(TableCell(ws, FirstRow, 2), TableCell(ws, r - 1, 2)).Font.Size = 9
    'Set the row height of the block
        ws.Range(ws.Rows(FirstRow), ws.Rows(r - 1)).RowHeight = 33.95
    'Restore normal error handling
        On Error GoTo 0
    'Extend the print area to the block
        ExtendPrintArea ws, r - 1, LAYOUT_FIRST_COL + 1

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the row after the block
        WriteGuideRows = r

End Function

'
'-------------------------------------------------------------------------------
'
'                              COVER SHEET (#611)
'
'-------------------------------------------------------------------------------
'

Private Sub BuildCover()

'
'-------------------------------------------------------------------------------
'                             BUILD THE COVER SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the first sheet of the workbook: what the file is, the state of its last run,
'   links to the sheets to start from and a mosaic of small square cells on the right.
'
' WHY THIS EXISTS
'   The cover tells a reader what the file is and whether its results can be read, before
'   any table (#611).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lays out a grid of narrow columns and low rows, raises the rows that hold text, then
'   writes in column C:
'     - the label with the version, the product name, the subtitle and the scope
'     - the warning of incomplete results in row COVER_BANNER_ROW, the formula of
'       IncompleteBannerFormula, empty unless the last run rejected input rows (#640)
'     - the status block: formulas that find each value by its key on Control and
'       Out_Summary, with a text of their own when the value is missing; the values sit
'       in column U
'     - the links to Home, Results, Out_Summary and README
'     - the notice for a workbook opened with macros disabled, a formula on the workbook
'       name NAME_MACROS_ENABLED, which the build sets to FALSE
'     - under the notice, the entity and the classification of [IDENTITY] on Control, in
'       view without scrolling (#670)
'   and the mosaic, from PaintCoverMosaic. The sheet has no input cell; SetProtection
'   locks it like every other sheet.
'
' ERROR POLICY
'   The writes raise normally; the formatting and the name are best effort (On Error
'   Resume Next).
'
' DEPENDENCIES
'   GetSheet (CORE_Sheet); PaintCoverMosaic, CoverKeyValue, IncompleteBannerFormula;
'   APP_NAME, APP_VERSION, the sheet names, NAME_MACROS_ENABLED, TAG_IDENTITY, the
'   OUTPUTS_* states, COVER_BANNER_ROW and the palette (CORE_Config).
'
' NOTES
'   The text overflows to the right across the empty cells of the grid. The text uses
'   ChrW for the middle dot and the dash, so the module stays ASCII.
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
    Const PROC_NAME             As String = "M_Setup.BuildCover"

    Dim CoverSheet              As Object       'Cover sheet
    Dim CurrencyValue           As String       'Formula of the reporting currency
    Dim StateText               As String       'Formula of the state shown on Out_Summary
    Dim Entity                  As String       'Formula of the entity
    Dim Classification          As String       'Formula of the classification
    Dim Errors                  As String       'Formula of the number of errors
    Dim Warnings                As String       'Formula of the number of warnings
    Dim NoIdentity              As String       'Footer when no identity is set
    Dim Links                   As Variant      'Sheets the cover links to
    Dim LinkColumns             As Variant      'Column of each link
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' LAY OUT THE GRID
'-------------------------------------------------------------------------------
    'Locate the Cover sheet
        Set CoverSheet = GetSheet(SH_COVER)
    'Ignore formatting errors
        On Error Resume Next
    'Set the font, a margin of two columns and a grid of narrow columns and low rows; the
    'rows that hold text are raised to fit it
        CoverSheet.Cells.Font.Name = FONT_NAME
        CoverSheet.Cells.Font.Size = 9
        CoverSheet.Cells.Font.Color = COVER_TEXT_COLOR
        CoverSheet.Cells.VerticalAlignment = -4108  'xlCenter
        CoverSheet.Range(CoverSheet.Columns(1), CoverSheet.Columns(2)).ColumnWidth = COVER_MARGIN_WIDTH
        CoverSheet.Range(CoverSheet.Columns(3), CoverSheet.Columns(COVER_LAST_COLUMN)).ColumnWidth = COVER_COLUMN_WIDTH
        CoverSheet.Rows("1:" & CStr(COVER_LAST_ROW)).RowHeight = COVER_ROW_HEIGHT
        CoverSheet.Rows(15).RowHeight = 13.5
        CoverSheet.Rows(18).RowHeight = 36
        CoverSheet.Rows(21).RowHeight = 24
        CoverSheet.Rows(24).RowHeight = 15
        CoverSheet.Rows(COVER_BANNER_ROW).RowHeight = 13.5
        CoverSheet.Rows("28:34").RowHeight = 13.5
        CoverSheet.Rows("37:38").RowHeight = 13.5
        CoverSheet.Rows(40).RowHeight = 13.5
        CoverSheet.Rows(42).RowHeight = 12
    'Print the cover on one landscape page, centered
        With CoverSheet.PageSetup
            .PrintArea = CoverSheet.Range(CoverSheet.Cells(1, 1), _
                CoverSheet.Cells(COVER_LAST_ROW, COVER_LAST_COLUMN)).Address
            .PrintTitleRows = vbNullString
            .Orientation = 2  'xlLandscape
            .PaperSize = 9  'xlPaperA4
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
            .CenterHorizontally = True
            .CenterVertically = True
            .CenterHeader = vbNullString
            .CenterFooter = vbNullString
        End With
    'Restore normal error handling
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE THE TITLE
'-------------------------------------------------------------------------------
    'Write the label, the product name, the subtitle and the scope
        CoverSheet.Range("C15").Value = UCase$(APP_NAME) & " " & ChrW(183) & " VERSION " & APP_VERSION
        CoverSheet.Range("C18").Value = APP_NAME
        CoverSheet.Range("C21").Value = "FRTB standardized approach: own funds requirements for market risk"
        CoverSheet.Range("C24").Value = "EU CRR3: sensitivities-based method, default risk charge and residual risk add-on"
    'Style them; ignore formatting errors
        On Error Resume Next
        With CoverSheet.Range("C15").Font
            .Size = 8
            .Bold = True
            .Color = COVER_LINK_COLOR
        End With
        With CoverSheet.Range("C18").Font
            .Size = 27
            .Bold = True
        End With
        CoverSheet.Range("C21").Font.Size = 16
        With CoverSheet.Range("C24").Font
            .Size = 10
            .Italic = True
        End With
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE THE WARNING
'-------------------------------------------------------------------------------
    'Write the warning of incomplete results, empty after a complete run (#640)
        CoverSheet.Cells(COVER_BANNER_ROW, LAYOUT_FIRST_COL).Formula = IncompleteBannerFormula()
    'Style it in red and bold; ignore formatting errors
        On Error Resume Next
        With CoverSheet.Cells(COVER_BANNER_ROW, LAYOUT_FIRST_COL).Font
            .Size = 10
            .Bold = True
            .Color = COLOR_FAIL_TEXT
        End With
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE THE STATUS
'-------------------------------------------------------------------------------
    'Build the formulas that find the values by their key
        CurrencyValue = CoverKeyValue(SH_CONTROL, "REPORTING_CCY")
        StateText = "MID('" & SH_OUT_SUMMARY & "'!$" & Chr$(64 + SUMMARY_STATE_COLUMN) & "$" & _
            CStr(OUTPUTS_STATE_ROW) & "," & CStr(Len(OUTPUTS_STATE_PREFIX) + 1) & ",40)"
        Errors = CoverKeyValue(SH_OUT_SUMMARY, "ERRORS")
        Warnings = CoverKeyValue(SH_OUT_SUMMARY, "WARNINGS")
    'Write the heading and the labels
        CoverSheet.Range("C28").Value = "STATUS"
        CoverSheet.Range("C29").Value = "Reporting currency"
        CoverSheet.Range("C30").Value = "Outputs"
        CoverSheet.Range("C31").Value = "Last run"
        CoverSheet.Range("C32").Formula = "=""Total capital requirement""&IF(LEN($U$29)=3,"" (""&$U$29&"")"","""")"
        CoverSheet.Range("C33").Value = "Errors and warnings"
        CoverSheet.Range("C34").Value = "Parameters"
    'Write the values: each formula has a text of its own when the value is missing
        CoverSheet.Range("U29").Formula = "=IFERROR(IF(LEN(" & CurrencyValue & ")=0,""Not set""," & CurrencyValue & "&""""),""Not set"")"
        CoverSheet.Range("U30").Formula = "=IF(" & StateText & "=""" & OUTPUTS_CURRENT & """,""Current: the outputs match the workbook""," & _
            "IF(" & StateText & "=""" & OUTPUTS_OUT_OF_DATE & """,""Out of date: run again"",""No run yet""))"
        CoverSheet.Range("U31").Formula = "=IFERROR(" & CoverKeyValue(SH_OUT_SUMMARY, "LAST_RUN") & "&"""",""No run yet"")"
    'The total is text, so a long figure runs into the empty cells on its right (#611)
        CoverSheet.Range("U32").Formula = "=IFERROR(FIXED(" & CoverKeyValue(SH_OUT_SUMMARY, "TOTAL") & ",0),""" & ChrW(8211) & """)"
        CoverSheet.Range("U33").Formula = "=IFERROR(" & Errors & "&IF(" & Errors & "=1,"" error, "","" errors, "")&" & _
            Warnings & "&IF(" & Warnings & "=1,"" warning"","" warnings""),""No run yet"")"
        CoverSheet.Range("U34").Formula = "=IFERROR(" & CoverKeyValue(SH_OUT_SUMMARY, "PARAMETERS") & "&"""",""No run yet"")"
    'Style the block; ignore formatting errors
        On Error Resume Next
        With CoverSheet.Range("C28").Font
            .Size = 8
            .Bold = True
            .Color = COVER_LINK_COLOR
        End With
        CoverSheet.Range("C29:C34").Font.Color = COLOR_SUBTITLE
        With CoverSheet.Range("U29:U34")
            .Font.Bold = True
            .HorizontalAlignment = -4131  'xlLeft
        End With
        On Error GoTo 0

'-------------------------------------------------------------------------------
' WRITE THE LINKS, THE NOTICE AND THE FOOTER
'-------------------------------------------------------------------------------
    'Write the heading and one link per sheet to start from, side by side
        CoverSheet.Range("C37").Value = "START HERE"
        Links = Array(SH_HOME, SH_RESULTS, SH_OUT_SUMMARY, SH_README)
        LinkColumns = Array(3, 11, 19, 29)
        For Index = LBound(Links) To UBound(Links)
            CoverSheet.Cells(38, LinkColumns(Index)).Formula = _
                "=HYPERLINK(""#'" & CStr(Links(Index)) & "'!A1"",""" & CStr(Links(Index)) & """)"
        Next Index
    'Write the notice: empty while the workbook module runs, so it shows in a file opened
    'with macros disabled. LibreOffice without a view refuses the name, which its runner
    'defines before the build (tools/lo_runner.py)
        On Error Resume Next
        ThisWorkbook.Names.Add Name:=NAME_MACROS_ENABLED, RefersTo:="=FALSE"
        On Error GoTo 0
        CoverSheet.Range("C40").Formula = "=IF(" & NAME_MACROS_ENABLED & ","""",""Macros are disabled: open the file again and click Enable Content."")"
    'Write the entity and the classification under the links, or where to set them, where the
    'sheet shows them without scrolling (#670)
        Entity = CoverKeyValue(SH_CONTROL, "ENTITY") & "&"""""
        Classification = CoverKeyValue(SH_CONTROL, "CLASSIFICATION") & "&"""""
        NoIdentity = """Entity and classification: set them in [" & TAG_IDENTITY & "] on " & SH_CONTROL & "."""
        CoverSheet.Range("C42").Formula = "=IFERROR(IF(LEN(" & Entity & "&" & Classification & ")=0," & NoIdentity & "," & _
            Entity & "&IF(AND(LEN(" & Entity & ")>0,LEN(" & Classification & ")>0),"" " & ChrW(183) & " "","""")&" & _
            Classification & ")," & NoIdentity & ")"
    'Style them; ignore formatting errors
        On Error Resume Next
        With CoverSheet.Range("C37").Font
            .Size = 8
            .Bold = True
            .Color = COVER_LINK_COLOR
        End With
        With CoverSheet.Range("C38:AC38").Font
            .Size = 10
            .Color = COVER_LINK_COLOR
            .Underline = 2  'xlUnderlineStyleSingle
        End With
        With CoverSheet.Range("C40").Font
            .Bold = True
            .Color = COLOR_WARN_TEXT
        End With
        With CoverSheet.Range("C42").Font
            .Size = 8
            .Color = COLOR_SUBTITLE
        End With
        On Error GoTo 0

'-------------------------------------------------------------------------------
' FILL THE MOSAIC
'-------------------------------------------------------------------------------
    'Fill the mosaic on the right of the text
        PaintCoverMosaic CoverSheet
    'Release the sheet
        Set CoverSheet = Nothing

End Sub

Private Sub PaintCoverMosaic(ByVal coverSheet As Object)

'
'-------------------------------------------------------------------------------
'                            PAINT THE COVER MOSAIC
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills each cell of the cover mosaic that has a fill with the color CoverMosaicFills
'   gives it.
'
' WHY THIS EXISTS
'   The mosaic has some twelve thousand cells; filling them one by one is slow, so the
'   cells that share a color are filled together, a rectangle at a time (#611).
'
' INPUTS
'   coverSheet
'     Cover sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Walks the cells row by row. From each cell not yet filled it widens a rectangle to
'   the right while the cells have its color, then lowers it while a whole row of the
'   rectangle has its color, and fills the rectangle in one call; a rectangle of white
'   cells stays without fill.
'
' ERROR POLICY
'   Best effort: a fill that fails is skipped (On Error Resume Next).
'
' DEPENDENCIES
'   CoverMosaicFills; the COVER_* constants of this module.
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
    Const PROC_NAME             As String = "M_Setup.PaintCoverMosaic"

    Dim Fills                   As Variant      'Color of each cell of the mosaic, -1 for none
    Dim Painted()               As Boolean      'True for a cell already filled
    Dim Fill                    As Long         'Color of the rectangle
    Dim RowIndex                As Long         'Row of the mosaic
    Dim ColumnIndex             As Long         'Column of the mosaic
    Dim Wide                    As Long         'Columns of the rectangle
    Dim Tall                    As Long         'Rows of the rectangle
    Dim Offset                  As Long         'Column within the rectangle
    Dim Lower                   As Long         'Row within the rectangle
    Dim SameRow                 As Boolean      'True when the next row of the rectangle has its color

'-------------------------------------------------------------------------------
' FILL THE RECTANGLES
'-------------------------------------------------------------------------------
    'Compute the colors
        Fills = CoverMosaicFills()
        ReDim Painted(0 To COVER_ROWS - 1, 0 To COVER_COLUMNS - 1)
    'Ignore formatting errors
        On Error Resume Next
    'Grow a rectangle from each cell not yet filled and fill it
        For RowIndex = 0 To COVER_ROWS - 1
            For ColumnIndex = 0 To COVER_COLUMNS - 1
                If Not Painted(RowIndex, ColumnIndex) Then
                    Fill = Fills(RowIndex, ColumnIndex)
                    Wide = 1
                    Do While ColumnIndex + Wide < COVER_COLUMNS
                        If Painted(RowIndex, ColumnIndex + Wide) Or _
                            Fills(RowIndex, ColumnIndex + Wide) <> Fill Then Exit Do
                        Wide = Wide + 1
                    Loop
                    Tall = 1
                    Do While RowIndex + Tall < COVER_ROWS
                        SameRow = True
                        For Offset = 0 To Wide - 1
                            If Painted(RowIndex + Tall, ColumnIndex + Offset) Or _
                                Fills(RowIndex + Tall, ColumnIndex + Offset) <> Fill Then
                                SameRow = False
                                Exit For
                            End If
                        Next Offset
                        If Not SameRow Then Exit Do
                        Tall = Tall + 1
                    Loop
                    For Lower = 0 To Tall - 1
                        For Offset = 0 To Wide - 1
                            Painted(RowIndex + Lower, ColumnIndex + Offset) = True
                        Next Offset
                    Next Lower
                    If Fill >= 0 Then
                        coverSheet.Range( _
                            coverSheet.Cells(COVER_FIRST_ROW + RowIndex, COVER_FIRST_COLUMN + ColumnIndex), _
                            coverSheet.Cells(COVER_FIRST_ROW + RowIndex + Tall - 1, _
                            COVER_FIRST_COLUMN + ColumnIndex + Wide - 1)).Interior.Color = Fill
                    End If
                End If
            Next ColumnIndex
        Next RowIndex
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Function CoverKeyValue(ByVal sheetName As String, ByVal key As String) As String

'
'-------------------------------------------------------------------------------
'                   RETURN THE FORMULA OF A VALUE BY ITS KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the part of a formula that reads the value of a key: the cell to the right of
'   the key, found in the key column of the sheet.
'
' INPUTS
'   sheetName
'     Sheet of the key: Control or Out_Summary
'
'   key
'     Key to find, in the key column (C)
'
' RETURNS
'   INDEX('<sheet>'!$D:$D,MATCH("<key>",'<sheet>'!$C:$C,0)), which gives #N/A when the
'   key is missing.
'
' NOTES
'   The key column is LAYOUT_FIRST_COL on both sheets, and the value column is the next.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the lookup of the key column and of the value column
        CoverKeyValue = "INDEX('" & sheetName & "'!$" & Chr$(64 + LAYOUT_FIRST_COL + 1) & ":$" & _
            Chr$(64 + LAYOUT_FIRST_COL + 1) & ",MATCH(""" & key & """,'" & sheetName & "'!$" & _
            Chr$(64 + LAYOUT_FIRST_COL) & ":$" & Chr$(64 + LAYOUT_FIRST_COL) & ",0))"

End Function

Private Function IncompleteBannerFormula() As String

'
'-------------------------------------------------------------------------------
'                  BUILD THE FORMULA OF THE INCOMPLETE WARNING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the formula that shows the warning of incomplete results on Cover and
'   Results: the warning when RESULT_STATUS on Out_Summary is INCOMPLETE, otherwise an
'   empty text.
'
' WHY THIS EXISTS
'   A rejected input row leaves its exposure out of the capital requirement, so a
'   reader must see that the results are incomplete before using them (#640). Both
'   sheets show the same text from the same formula.
'
' INPUTS
'   None
'
' RETURNS
'   =IFERROR(IF(<RESULT_STATUS>="INCOMPLETE","<sign> INCOMPLETE RESULTS - "&
'   <REJECTED_ROWS>&" input rows have been rejected. ...",""),""), where the values are
'   found by key on Out_Summary.
'
' BEHAVIOR
'   Joins the lookups of RESULT_STATUS and REJECTED_ROWS with the warning sign,
'   INCOMPLETE_LEAD and INCOMPLETE_TAIL.
'
' ERROR POLICY
'   None: the formula gives an empty text when Out_Summary has no run.
'
' DEPENDENCIES
'   CoverKeyValue; SH_OUT_SUMMARY, RESULT_INCOMPLETE, INCOMPLETE_LEAD, INCOMPLETE_TAIL
'   (CORE_Config).
'
' NOTES
'   The warning sign is ChrW(9888), so the module stays ASCII.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the test of the status and the text around the number of rejected rows
        IncompleteBannerFormula = "=IFERROR(IF(" & CoverKeyValue(SH_OUT_SUMMARY, "RESULT_STATUS") & "=""" & _
            RESULT_INCOMPLETE & """,""" & ChrW(9888) & " " & INCOMPLETE_LEAD & """&" & _
            CoverKeyValue(SH_OUT_SUMMARY, "REJECTED_ROWS") & "&""" & INCOMPLETE_TAIL & """,""""),"""")"

End Function

Private Function CoverMosaicFills() As Variant

'
'-------------------------------------------------------------------------------
'                        RETURN THE FILLS OF THE MOSAIC
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the fill of each cell of the cover mosaic, drawn from a fixed seed.
'
' WHY THIS EXISTS
'   The mosaic is the same in every build, and tools/cover_mosaic.py computes the same
'   fills for the test that compares them (#611).
'
' INPUTS
'   None
'
' RETURNS
'   An array (0 To COVER_ROWS - 1, 0 To COVER_COLUMNS - 1) of colors, -1 for a cell with no
'   fill.
'
' BEHAVIOR
'   Cuts the mosaic into tiles of COVER_TILE_ROWS by COVER_TILE_COLUMNS cells:
'     - each tile draws one number from CoverMosaicNext, tile row by tile row; its shade,
'       in thousandths, is the middle of its tile column on a scale that darkens from
'       left to right, moved by up to COVER_JITTER either way by the number
'     - each cell takes the darkness of its tile, past the first step of the ramp, times
'       a weight that fades the mosaic out at its four edges along a smooth step
'       (CoverSmooth)
'     - the darkness is rounded to the nearest of COVER_SHADES shades, spaced closer near
'       white, and the shade picks its color between the two nearest steps of the ramp;
'       the lightest shade is white, which leaves the cell without fill
'
' ERROR POLICY
'   None: integer arithmetic only, on values that are never negative.
'
' DEPENDENCIES
'   CoverMosaicNext, CoverSmooth; the COVER_* constants of this module.
'
' NOTES
'   The ramp runs from white through DCE3EA to 1F486F in eight steps. The workbook keeps
'   few colors: LibreOffice, which saves the template, merges the colors of a workbook
'   that uses more than its palette holds, those of the other sheets included. Every
'   product stays within a Long: the largest, in CoverSmooth, is below 2.5E8.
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
    Const PROC_NAME             As String = "M_Setup.CoverMosaicFills"

    Dim Ramp                    As Variant      'Steps of the ramp, as RRGGBB
    Dim Positions()             As Long         'Place of each shade on the ramp, in thousandths
    Dim Colors()                As Long         'Color of each shade, -1 for white
    Dim Fills()                 As Long         'Fill of each cell
    Dim Shades()                As Long         'Shade of each tile, in thousandths
    Dim Across                  As Long         'Tiles across the mosaic
    Dim Down                    As Long         'Tiles down the mosaic
    Dim State                   As Long         'State of the generator
    Dim TileRow                 As Long         'Row of tiles
    Dim TileColumn              As Long         'Column of tiles
    Dim Shade                   As Long         'Shade of a tile
    Dim Level                   As Long         'Shade of a cell
    Dim Position                As Long         'Place on the ramp times its steps
    Dim RampIndex               As Long         'Lower step of the ramp
    Dim Part                    As Long         'Share of the upper step, in thousandths
    Dim Channel                 As Long         'Channel being mixed
    Dim Mixed(0 To 2)           As Long         'Red, green and blue of a shade
    Dim Vertical                As Long         'Weight of the row, in thousandths
    Dim Weight                  As Long         'Weight of the cell, in thousandths
    Dim Darkness                As Long         'Darkness of the cell, in thousandths
    Dim RowIndex                As Long         'Row of the mosaic
    Dim ColumnIndex             As Long         'Column of the mosaic

'-------------------------------------------------------------------------------
' PREPARE THE SHADES
'-------------------------------------------------------------------------------
    'Place the shades on the ramp, closer together near white, and give each its color
        Ramp = Array("FFFFFF", "DCE3EA", "BCC9D5", "9CAFC0", "7D95AB", "5F7C98", "45678A", "2F5579", "1F486F")
        ReDim Positions(0 To COVER_SHADES - 1)
        ReDim Colors(0 To COVER_SHADES - 1)
        For Level = 0 To COVER_SHADES - 1
            Positions(Level) = (Level * Level * 1000) \ ((COVER_SHADES - 1) * (COVER_SHADES - 1))
            Position = Positions(Level) * UBound(Ramp)
            RampIndex = Position \ 1000
            If RampIndex > UBound(Ramp) - 1 Then RampIndex = UBound(Ramp) - 1
            Part = Position - RampIndex * 1000
            For Channel = 0 To 2
                Mixed(Channel) = (CLng("&H" & Mid$(CStr(Ramp(RampIndex)), 2 * Channel + 1, 2)) * (1000 - Part) + _
                    CLng("&H" & Mid$(CStr(Ramp(RampIndex + 1)), 2 * Channel + 1, 2)) * Part) \ 1000
            Next Channel
            Colors(Level) = RGB(Mixed(0), Mixed(1), Mixed(2))
        Next Level
        Colors(0) = -1

'-------------------------------------------------------------------------------
' DRAW THE TILES
'-------------------------------------------------------------------------------
    'Prepare the arrays and the generator
        Across = (COVER_COLUMNS + COVER_TILE_COLUMNS - 1) \ COVER_TILE_COLUMNS
        Down = (COVER_ROWS + COVER_TILE_ROWS - 1) \ COVER_TILE_ROWS
        ReDim Shades(0 To Down - 1, 0 To Across - 1)
        ReDim Fills(0 To COVER_ROWS - 1, 0 To COVER_COLUMNS - 1)
        State = COVER_SEED
    'Draw one number per tile and move the shade of its column by it
        For TileRow = 0 To Down - 1
            For TileColumn = 0 To Across - 1
                State = CoverMosaicNext(State)
                Shade = ((2 * TileColumn + 1) * 1000) \ (2 * Across) + State Mod (2 * COVER_JITTER + 1) - COVER_JITTER
                If Shade < 0 Then Shade = 0
                If Shade > 1000 Then Shade = 1000
                Shades(TileRow, TileColumn) = Shade
            Next TileColumn
        Next TileRow

'-------------------------------------------------------------------------------
' SHADE THE CELLS
'-------------------------------------------------------------------------------
    'Weigh the darkness of the tile of each cell and take the nearest shade
        For RowIndex = 0 To COVER_ROWS - 1
            Vertical = (CoverSmooth(RowIndex + 1, COVER_FADE_TOP) * _
                CoverSmooth(COVER_ROWS - RowIndex, COVER_FADE_BOTTOM)) \ 1000
            For ColumnIndex = 0 To COVER_COLUMNS - 1
                Weight = (CoverSmooth(ColumnIndex + 1, COVER_FADE_LEFT) * _
                    CoverSmooth(COVER_COLUMNS - ColumnIndex, COVER_FADE_RIGHT)) \ 1000
                Weight = (Weight * Vertical) \ 1000
                Darkness = (1000 + 7 * Shades(RowIndex \ COVER_TILE_ROWS, ColumnIndex \ COVER_TILE_COLUMNS)) \ 8
                Darkness = (Darkness * Weight) \ 1000
                Level = 0
                Do While Level < COVER_SHADES - 1
                    If 2 * Darkness < Positions(Level) + Positions(Level + 1) Then Exit Do
                    Level = Level + 1
                Loop
                Fills(RowIndex, ColumnIndex) = Colors(Level)
            Next ColumnIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the fills
        CoverMosaicFills = Fills

End Function

Private Function CoverSmooth(ByVal stepIndex As Long, ByVal steps As Long) As Long

'
'-------------------------------------------------------------------------------
'                     RETURN THE SMOOTH STEP OF THE MOSAIC
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the smooth step of stepIndex / steps, in thousandths: 0 at 0, then a curve
'   that starts and ends flat, and 1000 from steps on.
'
' INPUTS
'   stepIndex
'     Distance to the edge, in cells, from 1
'
'   steps
'     Cells over which the mosaic fades
'
' RETURNS
'   (3 * t^2 * n - 2 * t^3) * 1000 \ n^3 for t below n, 1000 otherwise.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the full weight from the last step of the fade on
        If stepIndex >= steps Then
            CoverSmooth = 1000
        Else
            CoverSmooth = ((3 * stepIndex * stepIndex * steps - 2 * stepIndex * stepIndex * stepIndex) * 1000) \ _
                (steps * steps * steps)
        End If

End Function

Private Function CoverMosaicNext(ByVal state As Long) As Long

'
'-------------------------------------------------------------------------------
'                     RETURN THE NEXT NUMBER OF THE MOSAIC
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the next state of the Park-Miller generator (multiplier 16807, modulus
'   2^31 - 1) of the cover mosaic.
'
' INPUTS
'   state
'     Current state, from 1 to 2^31 - 2
'
' RETURNS
'   The next state, from 1 to 2^31 - 2.
'
' NOTES
'   Schrage's method keeps every product within a Long: 16807 * (state Mod 127773) and
'   2836 * (state \ 127773) both stay below 2^31.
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
    Dim NextState               As Long         'Next state

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Apply Schrage's method and bring a result that is not positive back into the range
        NextState = 16807& * (state Mod 127773) - 2836& * (state \ 127773)
        If NextState <= 0 Then NextState = NextState + 2147483647
        CoverMosaicNext = NextState

End Function

'
'-------------------------------------------------------------------------------
'
'                      HOME AND THE NAVIGATION BAR (#347)
'
'-------------------------------------------------------------------------------
'

Private Sub BuildHome()

'
'-------------------------------------------------------------------------------
'                             BUILD THE HOME SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the start sheet: what the workbook does, the steps of a run and every sheet with
'   its role and a link to it.
'
' WHY THIS EXISTS
'   Home is the first sheet of the workbook and lists every sheet in navigation order.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the frame and the column widths, then three tables:
'     - "What <product> does": what it calculates, what it does not cover and its status
'     - "How to run": five steps
'     - "Sheets": one row per entry of NavEntry, with the name as a HYPERLINK formula to
'       cell A1 of the sheet
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the writes raise normally. The links are
'   best effort.
'
' DEPENDENCIES
'   ApplyFrame, SetWidths, WriteSectionHeading, PutRow, NavEntry; WriteTableHeader,
'   FormatDataRows (CORE_Sheet).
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
    Const PROC_NAME             As String = "M_Setup.BuildHome"

    Dim HomeSheet               As Object       'Home sheet
    Dim RowIndex                As Long         'Row being written
    Dim Index                   As Long         'Loop counter
    Dim FirstRow                As Long         'First data row of the Sheets table
    Dim Entry                   As Variant      'Navigation entry

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Locate the Home sheet
        Set HomeSheet = GetSheet(SH_HOME)
    'Write the frame and set the column widths
        ApplyFrame HomeSheet, "Home", "Start here: what " & APP_NAME & " does, the steps of a run and where every sheet is.", 5
        SetWidths HomeSheet, Array(26, 22, 118)

'-------------------------------------------------------------------------------
' WRITE THE TABLES
'-------------------------------------------------------------------------------
    'Write the table of what the workbook does
        RowIndex = LAYOUT_HEADER_ROW
        WriteSectionHeading HomeSheet, RowIndex, "What " & APP_NAME & " does", 3
        WriteTableHeader HomeSheet, RowIndex + 1, Array("Topic", "Kind", "Description"), COLOR_INPUT_HEADER
        RowIndex = RowIndex + 2
        PutRow HomeSheet, RowIndex, Array("Calculates", "Capital", "The own funds requirement for market risk under the alternative standardized approach of the CRR (Articles 325c-325ay): SBM, DRC and RRAO, securitizations included.")
        PutRow HomeSheet, RowIndex + 1, Array("Does not cover", "Out of scope", "Profiles other than the EU CRR3; the pricing of sensitivities and the risk weight of a tranche, which are inputs; the COREP reporting templates.")
        PutRow HomeSheet, RowIndex + 2, Array("Status", "Prototype", "Results are not validated for regulatory use. The README sheet has the input conventions.")
        FormatDataRows HomeSheet, RowIndex, RowIndex + 2, 3, 0, "", False
    'Write the table of the steps of a run
        RowIndex = RowIndex + 4
        WriteSectionHeading HomeSheet, RowIndex, "How to run", 3
        WriteTableHeader HomeSheet, RowIndex + 1, Array("Step", "Where", "What to do"), COLOR_INPUT_HEADER
        RowIndex = RowIndex + 2
        PutRow HomeSheet, RowIndex, Array("1. Check the settings", "Control", "Reporting currency and the national discretions. Cream cells are inputs; every other cell is locked, with no password.")
        PutRow HomeSheet, RowIndex + 1, Array("2. Enter the inputs", "In_* sheets", "Delta, vega and curvature sensitivities, DRC positions and RRAO notional, one row each, in the reporting currency.")
        PutRow HomeSheet, RowIndex + 2, Array("3. Run", "Control", "Click Run FRTB-ASA. The output sheets and the Log are rewritten on every run.")
        PutRow HomeSheet, RowIndex + 3, Array("4. Read the results", "Results, Log", "Results shows the capital; the Log lists every rejected row with its reason.")
        PutRow HomeSheet, RowIndex + 4, Array("Macros", "Excel", "The commands need macros enabled: open the .xlsm and click Enable Content.")
        FormatDataRows HomeSheet, RowIndex, RowIndex + 4, 3, 0, "", False
    'Write the table of the sheets
        RowIndex = RowIndex + 6
        WriteSectionHeading HomeSheet, RowIndex, "Sheets", 3
        WriteTableHeader HomeSheet, RowIndex + 1, Array("Sheet", "Role", "Contents"), COLOR_INPUT_HEADER
        FirstRow = RowIndex + 2
        For Index = 1 To NAV_COUNT
            Entry = NavEntry(Index)
            PutRow HomeSheet, FirstRow + Index - 1, Array(Entry(1), Entry(2), Entry(3))
        Next Index
        FormatDataRows HomeSheet, FirstRow, FirstRow + NAV_COUNT - 1, 3, 0, "", False
    'Give the first row of text the height README has, whatever it wraps to
        HomeSheet.Rows(LAYOUT_FIRST_DATA_ROW).RowHeight = LAYOUT_LEAD_ROW_HEIGHT

'-------------------------------------------------------------------------------
' LINK THE SHEETS
'-------------------------------------------------------------------------------
    'Turn each sheet name into a link to the sheet; ignore errors from the host
        On Error Resume Next
        For Index = 1 To NAV_COUNT
            Entry = NavEntry(Index)
            With TableCell(HomeSheet, FirstRow + Index - 1, 1)
                .Formula = "=HYPERLINK(""#'" & Entry(1) & "'!A1"",""" & Entry(1) & """)"
                .Font.Color = COLOR_INPUT_HEADER
                .Font.Underline = 2  'xlUnderlineStyleSingle
            End With
        Next Index
        On Error GoTo 0
    'Release the object reference
        Set HomeSheet = Nothing

End Sub

Private Function NavEntry(ByVal i As Long) As Variant

'
'-------------------------------------------------------------------------------
'                           RETURN A NAVIGATION ENTRY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the entry of the i-th sheet in navigation order: Array(section heading, sheet,
'   role, contents).
'
' WHY THIS EXISTS
'   Home lists the entries and the navigation bars link to them.
'
' INPUTS
'   i
'     Position of the entry, from 1 to NAV_COUNT
'
' RETURNS
'   Array(section heading, sheet name, role, contents). Any value other than 1 to 32 returns
'   the entry of the README sheet.
'
' BEHAVIOR
'   Looks the position up with a Select Case.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Sheet name constants (CORE_Config).
'
' NOTES
'   NAV_COUNT must equal the number of entries.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the entry of the position
        Select Case i
            Case 1
                NavEntry = Array("START", SH_COVER, "Start", "The first sheet: what the file is, the state of its last run and links to start from.")
            Case 2
                NavEntry = Array("START", SH_HOME, "Start", "This sheet: what the workbook does, how to run it and where every sheet is.")
            Case 3
                NavEntry = Array("INPUTS", SH_CONTROL, "Inputs", "Run settings and the buttons Run FRTB-ASA, Clear outputs and, in the development workbook, Run regression test.")
            Case 4
                NavEntry = Array("INPUTS", SH_IN_DELTA, "Inputs", "Delta sensitivities in the reporting currency, one row per risk factor and tenor.")
            Case 5
                NavEntry = Array("INPUTS", SH_IN_VEGA, "Inputs", "Vega sensitivities per option maturity, and GIRR underlying maturity.")
            Case 6
                NavEntry = Array("INPUTS", SH_IN_CURV, "Inputs", "Curvature CVR up and CVR down per risk factor.")
            Case 7
                NavEntry = Array("INPUTS", SH_IN_DRC, "Inputs", "Positions for the default risk charge: notional, market value, maturity and seniority.")
            Case 8
                NavEntry = Array("INPUTS", SH_IN_DRC_SEC, "Inputs", "Securitization positions for the default risk charge: tranche, risk weight, market value and maturity.")
            Case 9
                NavEntry = Array("INPUTS", SH_IN_RRAO, "Inputs", "Gross notional of instruments with residual risks, by category.")
            Case 10
                NavEntry = Array("CSV IMPORT", SH_IMP_DELTA, "Staging", "Records of an imported Delta CSV file, as text, before they reach In_Delta.")
            Case 11
                NavEntry = Array("CSV IMPORT", SH_IMP_VEGA, "Staging", "Records of an imported Vega CSV file, as text, before they reach In_Vega.")
            Case 12
                NavEntry = Array("CSV IMPORT", SH_IMP_CURV, "Staging", "Records of an imported Curvature CSV file, as text, before they reach In_Curvature.")
            Case 13
                NavEntry = Array("CSV IMPORT", SH_IMP_DRC, "Staging", "Records of an imported DRC CSV file, as text, before they reach In_DRC.")
            Case 14
                NavEntry = Array("CSV IMPORT", SH_IMP_DRC_SEC, "Staging", "Records of an imported DRC_SEC CSV file, as text, before they reach In_DRC_SEC.")
            Case 15
                NavEntry = Array("CSV IMPORT", SH_IMP_RRAO, "Staging", "Records of an imported RRAO CSV file, as text, before they reach In_RRAO.")
            Case 16
                NavEntry = Array("PARAMETERS", SH_P_GENERAL, "Parameters", "Correlation scenarios, vega parameters, regulatory vertices and the currencies a run accepts.")
            Case 17
                NavEntry = Array("PARAMETERS", SH_P_GIRR, "Parameters", "General interest rate risk: delta risk weights and correlations.")
            Case 18
                NavEntry = Array("PARAMETERS", SH_P_CSR, "Parameters", "Credit spread risk, non-securitization: buckets, risk weights and correlations.")
            Case 19
                NavEntry = Array("PARAMETERS", SH_P_CSR_SEC, "Parameters", "Credit spread risk, securitization: buckets, risk weights and correlations.")
            Case 20
                NavEntry = Array("PARAMETERS", SH_P_EQ, "Parameters", "Equity risk: buckets, risk weights and correlations.")
            Case 21
                NavEntry = Array("PARAMETERS", SH_P_COM, "Parameters", "Commodity risk: buckets, risk weights and correlations.")
            Case 22
                NavEntry = Array("PARAMETERS", SH_P_FX, "Parameters", "Foreign exchange risk: risk weights and specified pairs.")
            Case 23
                NavEntry = Array("PARAMETERS", SH_P_DRC, "Parameters", "Default risk charge: risk weights, LGD, maturity scaling and buckets; the securitization factors and buckets.")
            Case 24
                NavEntry = Array("PARAMETERS", SH_P_RRAO, "Parameters", "Residual risk add-on risk weights.")
            Case 25
                NavEntry = Array("OUTPUTS", SH_RESULTS, "Outputs", "Capital by risk class, component and correlation scenario, with the total.")
            Case 26
                NavEntry = Array("OUTPUTS", SH_OUT_SUMMARY, "Outputs", "Key results of the last run, read by the regression test and automation.")
            Case 27
                NavEntry = Array("OUTPUTS", SH_OUT_CLASS, "Outputs", "Capital per risk class, component and scenario.")
            Case 28
                NavEntry = Array("OUTPUTS", SH_OUT_BUCKETS, "Outputs", "Kb and Sb per bucket.")
            Case 29
                NavEntry = Array("OUTPUTS", SH_OUT_DRC, "Outputs", "Net jump-to-default per obligor, and the charge per bucket.")
            Case 30
                NavEntry = Array("OUTPUTS", SH_OUT_DRC_SEC, "Outputs", "Net jump-to-default per securitization tranche, and the charge per bucket.")
            Case 31
                NavEntry = Array("OUTPUTS", SH_LOG, "Outputs", "Every rejected input row with the reason, warnings and the run status.")
            Case 32
                NavEntry = Array("TESTS & REFERENCE", SH_TEST, "Tests", "Expected values of the sample portfolio, actual values and PASS or FAIL per item, with the area and source of each.")
            Case Else
                NavEntry = Array("TESTS & REFERENCE", SH_README, "Reference", "How to use the workbook, and the input conventions.")
        End Select

End Function

Public Sub SetNavigationVisible(ByVal shown As Boolean)

'
'-------------------------------------------------------------------------------
'                        SHOW OR HIDE THE NAVIGATION BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Shows or hides the navigation bar of every sheet, with column A where it sits.
'
' WHY THIS EXISTS
'   The ribbon's toggle calls it (#353).
'
' INPUTS
'   shown
'     True shows the bar, False hides it
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window, then for each managed sheet that exists but Cover, which has no
'   bar (#611), sets the visibility of
'   the shapes of its bar in one call, through a range of the names NavigationShapeNames
'   gives, and hides column A, or shows it again, with them; when a name is missing it sets
'   every shape whose name starts with "Nav" one by one. The buttons of a sheet move with
'   their cells (xlMove), so they follow column A.
'   The two triangles in B1 take opposite states: the one that hides the bar is shown while
'   the bar is, the one that shows it while the bar is hidden.
'   Then closes the write window and gives the Saved flag of the workbook back, so that
'   the toggle of a view is not a change that asks to be saved.
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next) while the shapes are set.
'
' DEPENDENCIES
'   BeginWrite, EndWrite, GetSheet, SheetExists (CORE_Sheet); ManagedSheets (CORE_Config);
'   NavigationShapeNames.
'
' NOTES
'   One call for the whole bar, instead of one for each of its shapes and one more to read
'   each name, is what keeps the toggle quick: a bar has about fifty shapes on each of 23
'   sheets. A shape and a column are locked on a protected sheet, hence the write window. Column A
'   is the black column the bar sits in: hidden, the sheet starts at column B and no empty
'   black strip is left. Showing it again gives back the width it had. The write window
'   holds screen updating off, so the sheets do not flicker.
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
    Const PROC_NAME             As String = "M_Setup.SetNavigationVisible"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter
    Dim ShapeIndex              As Long         'Shape being set
    Dim CurrentSheet            As Object       'Sheet being set
    Dim WasSaved                As Boolean      'The Saved flag of the workbook before the toggle

'-------------------------------------------------------------------------------
' OPEN THE WRITE WINDOW
'-------------------------------------------------------------------------------
    'Keep the Saved flag, and open the write window: a shape is locked on a protected sheet
        WasSaved = ThisWorkbook.Saved
        BeginWrite

'-------------------------------------------------------------------------------
' SET THE VISIBILITY
'-------------------------------------------------------------------------------
    'Ignore errors from the host
        On Error Resume Next
    'Set the visibility of the navigation shapes of each managed sheet and hide column A with them
        SheetNames = ManagedSheets()
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If CStr(SheetNames(Index)) <> SH_COVER And SheetExists(CStr(SheetNames(Index))) Then
                Set CurrentSheet = GetSheet(CStr(SheetNames(Index)))
                Err.Clear
                CurrentSheet.Shapes.Range(NavigationShapeNames(CurrentSheet)).Visible = shown
                If Err.Number = 0 Then
                    'The bar went in one call; the two triangles take opposite states
                    CurrentSheet.Shapes(NAV_TOGGLE_HIDE).Visible = shown
                    CurrentSheet.Shapes(NAV_TOGGLE_SHOW).Visible = Not shown
                Else
                    'A name is missing, as on a workbook built before the triangles: go shape by shape
                    Err.Clear
                    For ShapeIndex = 1 To CurrentSheet.Shapes.Count
                        If CurrentSheet.Shapes(ShapeIndex).Name = NAV_TOGGLE_SHOW Then
                            CurrentSheet.Shapes(ShapeIndex).Visible = Not shown
                        ElseIf Left$(CurrentSheet.Shapes(ShapeIndex).Name, 3) = "Nav" Then
                            CurrentSheet.Shapes(ShapeIndex).Visible = shown
                        End If
                    Next ShapeIndex
                End If
                CurrentSheet.Columns(1).Hidden = Not shown
            End If
        Next Index
    'Restore normal error handling
        On Error GoTo 0

'-------------------------------------------------------------------------------
' CLOSE THE WRITE WINDOW
'-------------------------------------------------------------------------------
    'Close the write window and give the Saved flag back
        EndWrite
        ThisWorkbook.Saved = WasSaved
    'Release the object reference
        Set CurrentSheet = Nothing

End Sub

Public Function NavigationVisible() As Boolean

'
'-------------------------------------------------------------------------------
'                           READ THE NAVIGATION STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True while the navigation bar is shown.
'
' WHY THIS EXISTS
'   Read from the marker of Home, so a saved workbook with the bar hidden opens with the
'   toggle released.
'
' INPUTS
'   None
'
' RETURNS
'   The visibility of the shape Nav_Current of Home; True when it cannot be read.
'
' BEHAVIOR
'   Starts at True, then reads the Visible property of the shape.
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ THE MARKER
'-------------------------------------------------------------------------------
    'Assume the bar is shown
        NavigationVisible = True
    'Read the visibility of the marker; keep True when it cannot be read
        On Error Resume Next
        NavigationVisible = GetSheet(SH_HOME).Shapes("Nav_Current").Visible
        On Error GoTo 0

End Function

Private Function NavigationShapeNames(ByVal ws As Object) As Variant

'
'-------------------------------------------------------------------------------
'                      NAME THE SHAPES OF A NAVIGATION BAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the names of the shapes that AddNavigationBar gives the bar of a sheet, apart
'   from the two triangles in B1.
'
' WHY THIS EXISTS
'   A range of shapes takes its visibility in one call, so SetNavigationVisible does not
'   read the name of every shape of a sheet to find the ones of the bar.
'
' INPUTS
'   ws
'     Sheet whose bar is named
'
' RETURNS
'   A Variant holding an array of String names, from index 0: a heading for each section, then for
'   each entry its shape (Nav_Current for the sheet itself, Nav_<sheet> for the others) and
'   its strip (Nav_<sheet>_Mark).
'
' BEHAVIOR
'   Walks the entries of NavEntry in order and names the shapes as AddNavigationBar does:
'   NavSection_ plus the section with its spaces replaced by underscores, when the section
'   changes, the entry, and its strip.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   NavEntry, NAV_COUNT.
'
' NOTES
'   The names must follow AddNavigationBar; a test compares the two. Shapes.Range takes an
'   array of String, and refuses an array of Variant with error 1004 (#425).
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
    Const PROC_NAME             As String = "M_Setup.NavigationShapeNames"

    Dim Names()                 As String       'Names found, from index 0
    Dim NameCount               As Long         'Names found so far
    Dim Index                   As Long         'Entry of NavEntry
    Dim Entry                   As Variant      'Navigation entry
    Dim SectionName             As String       'Section of the previous entry

'-------------------------------------------------------------------------------
' NAME THE SHAPES
'-------------------------------------------------------------------------------
    'Room for a heading, an entry and a strip for each entry
        ReDim Names(0 To 3 * NAV_COUNT - 1)
    'Name the heading where the section changes, the entry and its strip
        For Index = 1 To NAV_COUNT
            Entry = NavEntry(Index)
            If CStr(Entry(0)) <> SectionName Then
                SectionName = CStr(Entry(0))
                Names(NameCount) = "NavSection_" & Replace(SectionName, " ", "_")
                NameCount = NameCount + 1
            End If
            Names(NameCount) = IIf(CStr(Entry(1)) = ws.Name, "Nav_Current", "Nav_" & CStr(Entry(1)))
            Names(NameCount + 1) = "Nav_" & CStr(Entry(1)) & "_Mark"
            NameCount = NameCount + 2
        Next Index
    'Keep the names found
        ReDim Preserve Names(0 To NameCount - 1)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the names
        NavigationShapeNames = Names

End Function

Public Sub RemoveSheetShapes()

'
'-------------------------------------------------------------------------------
'                        REMOVE THE SHAPES OF THE SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes every shape on every sheet of the workbook but the boxes of the notes.
'
' WHY THIS EXISTS
'   For the build script, which saves a template that holds no shapes. The sheets are
'   protected for the interface only, which covers a macro but not a call from outside
'   the workbook, so the deletion runs here (#349).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window (BeginWrite), deletes the shapes of each sheet that are not the
'   box of a note, closes the window (EndWrite).
'
' ERROR POLICY
'   None: an error stops the build script, which closes the workbook.
'
' DEPENDENCIES
'   BeginWrite, EndWrite (CORE_Sheet).
'
' NOTES
'   Excel lists the box of each note among the shapes of its sheet, as msoComment (4);
'   the header notes of the input sheets belong in the template (#346).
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
    Const PROC_NAME             As String = "M_Setup.RemoveSheetShapes"
    Const MSO_COMMENT           As Long = 4         'Shape type of the box of a note

    Dim SheetItem               As Object       'Sheet being cleared
    Dim ShapeIndex              As Long         'Shape being deleted, counted down

'-------------------------------------------------------------------------------
' DELETE THE SHAPES
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Delete the shapes of each sheet, last first, and keep the boxes of the notes
        For Each SheetItem In ThisWorkbook.Worksheets
            For ShapeIndex = SheetItem.Shapes.Count To 1 Step -1
                If SheetItem.Shapes(ShapeIndex).Type <> MSO_COMMENT Then SheetItem.Shapes(ShapeIndex).Delete
            Next ShapeIndex
        Next SheetItem

'-------------------------------------------------------------------------------
' RESTORE
'-------------------------------------------------------------------------------
    'Close the write window
        EndWrite

End Sub

Public Sub AddNavigationBars()

'
'-------------------------------------------------------------------------------
'                            ADD THE NAVIGATION BARS
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the bar of links in column A of every sheet but Cover.
'
' WHY THIS EXISTS
'   The bar is made of shapes, which the template does not hold: Excel adds them at build
'   time, and a sheet shows its own entry as the marker.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens a write window and turns alerts off. Finds where the lower part of every bar
'   starts: the lowest top, in points, of the row below the first row that scrolls among
'   the managed sheets that exist, so that it starts at the same height on every sheet and
'   below the frozen rows of each (#674). Adds the bar to each managed sheet that exists,
'   except Cover, which has no bar (#611), activates the first sheet, turns alerts on and
'   closes the write window.
'
' ERROR POLICY
'   No handler: an error leaves the procedure before alerts are turned on and the write
'   window is closed.
'
' DEPENDENCIES
'   BeginWrite, EndWrite, GetSheet, SheetExists (CORE_Sheet); SetAlerts, FirstScrollingRow,
'   AddNavigationBar, ActivateFirstSheet.
'
' NOTES
'   Excel only. tools/Build-Workbook.ps1 runs it after FinishWorkbook.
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
    Const PROC_NAME             As String = "M_Setup.AddNavigationBars"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter
    Dim LowerTop                As Double       'Top of the lower part of every bar, in points
    Dim SheetTop                As Double       'Top of the row below the frozen rows of a sheet

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Open the write window
        BeginWrite
    'Turn alerts and screen updating off
        SetAlerts False

'-------------------------------------------------------------------------------
' ADD THE BARS
'-------------------------------------------------------------------------------
    'Start the lower part of every bar below the frozen rows of the sheet that freezes most
        SheetNames = ManagedSheets()
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If CStr(SheetNames(Index)) <> SH_COVER And SheetExists(CStr(SheetNames(Index))) Then
                SheetTop = GetSheet(CStr(SheetNames(Index))).Cells( _
                    FirstScrollingRow(CStr(SheetNames(Index))) + 1, 1).Top
                If SheetTop > LowerTop Then LowerTop = SheetTop
            End If
        Next Index
    'Add the bar to each managed sheet that exists, except the cover
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If CStr(SheetNames(Index)) <> SH_COVER And SheetExists(CStr(SheetNames(Index))) Then
                AddNavigationBar GetSheet(CStr(SheetNames(Index))), LowerTop
            End If
        Next Index

'-------------------------------------------------------------------------------
' RESTORE
'-------------------------------------------------------------------------------
    'Activate the first sheet; ignore a host that refuses
        On Error Resume Next
        ActivateFirstSheet
        On Error GoTo 0
    'Turn alerts and screen updating back on
        SetAlerts True
    'Close the write window
        EndWrite

End Sub

Private Sub AddNavigationBar( _
    ByVal ws As Object, _
    ByVal lowerTop As Double)
'
'-------------------------------------------------------------------------------
'                       ADD THE NAVIGATION BAR OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds to a sheet the shapes of the navigation bar: a heading for each section, an entry
'   for each sheet and a strip of the role color at the left edge of each entry, and the two
'   triangles in B1 that hide and show the bar.
'
' WHY THIS EXISTS
'   Every sheet shows the same bar; the entry of the sheet itself is the marker
'   (Nav_Current).
'
' INPUTS
'   ws
'     Sheet that receives the bar
'
'   lowerTop
'     Top of the other sections, in points: the same on every sheet, below the frozen rows
'     of each (AddNavigationBars)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Removes the bar the sheet already has. Puts START, Cover and Home at the top of column A, in
'   the rows that stay in view, then the other sections from lowerTop, so that they start at
'   the same height on every sheet and no shape crosses a freeze line (#674), in the order of
'   NavEntry. For each entry: adds a
'   section heading when the section changes, adds the entry as a rectangle with its caption and,
'   unless it is the current sheet, a hyperlink to cell A1 of that sheet, then adds the strip in its
'   color. Then formats the headings, the entries and the lines of all of them through one
'   ShapeRange each. The current sheet
'   is drawn in the title bar color with white bold text and an amber strip. Last adds two
'   triangles at the left of B1, grey, running ToggleNavigationBar: NAV_TOGGLE_HIDE points
'   left and is shown, and NAV_TOGGLE_SHOW points right and is hidden. Both follow their
'   cells (xlMove).
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next).
'
' DEPENDENCIES
'   RemoveNavigation, NavEntry, RoleColor; ManagedSheets and the palette (CORE_Config).
'
' NOTES
'   Shape names: Nav_Current, Nav_<sheet>, Nav_<sheet>_Mark, NavSection_<section>,
'   NavToggleHide and NavToggleShow. On Excel build 20729 each call on a shape can take
'   several times as long in a workbook opened from the template as in one built from
'   source; setting each property once per sheet, not once per shape, keeps the number of
'   calls down (#425). Shapes.Range takes the names as an array of String.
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
    Const PROC_NAME             As String = "M_Setup.AddNavigationBar"

    Dim Position                As Long         'Loop position, 1 to NAV_COUNT
    Dim ToggleStep              As Long         'Triangle being added: 0 hides the bar, 1 shows it
    Dim EntryNumber             As Long         'Entry of NavEntry
    Dim Entry                   As Variant      'Navigation entry
    Dim SectionName             As String       'Section heading written last
    Dim NavShape                As Object       'Heading or entry shape
    Dim StripShape              As Object       'Strip at the edge of the entry
    Dim BarLeft                 As Double       'Left edge of the shapes
    Dim BarTop                  As Double       'Top of the next shape
    Dim BarWidth                As Double       'Width of the shapes
    Dim IsCurrent               As Boolean      'True for the entry of this sheet
    Dim StripColor              As Long         'Color of the strip
    Dim HeadingNames()          As String       'Names of the section headings, from index 0
    Dim EntryNames()            As String       'Names of the entries, from index 0
    Dim BarNames()              As String       'Names of the headings, entries and strips
    Dim HeadingCount            As Long         'Headings added so far
    Dim BarCount                As Long         'Shapes of BarNames added so far

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Ignore errors from the host
        On Error Resume Next
    'Remove the bar the sheet already has
        RemoveNavigation ws
    'Show column A: a hidden column has no width to place the bar by
        ws.Columns(1).Hidden = False
    'Place the bar in column A, START with Cover and Home first, in the rows that stay in view
        BarLeft = ws.Cells(1, 1).Left + 6
        BarWidth = ws.Columns(1).Width - 12
        BarTop = ws.Cells(1, 1).Top + 5

'-------------------------------------------------------------------------------
' ADD THE ENTRIES
'-------------------------------------------------------------------------------
    'Size the lists of names for the most shapes the bar can have
        ReDim HeadingNames(0 To NAV_COUNT - 1)
        ReDim EntryNames(0 To NAV_COUNT - 1)
        ReDim BarNames(0 To 3 * NAV_COUNT - 1)
    'Add one entry per sheet, with a heading where the section changes, and note the names
        For Position = 1 To NAV_COUNT
            EntryNumber = Position
            'The other sections start at the same height on every sheet, below every frozen row
            If Position = 3 Then BarTop = lowerTop
            Entry = NavEntry(EntryNumber)
            If CStr(Entry(0)) <> SectionName Then
                SectionName = CStr(Entry(0))
                If Position > 3 Then BarTop = BarTop + 6
                Set NavShape = ws.Shapes.AddTextbox(1, BarLeft, BarTop, BarWidth, 12.75)
                NavShape.Name = "NavSection_" & Replace(SectionName, " ", "_")
                NavShape.Placement = 3  'xlFreeFloating
                NavShape.TextFrame.Characters.Text = SectionName
                HeadingNames(HeadingCount) = NavShape.Name
                HeadingCount = HeadingCount + 1
                BarNames(BarCount) = NavShape.Name
                BarCount = BarCount + 1
                BarTop = BarTop + 13
            End If
            IsCurrent = (CStr(Entry(1)) = ws.Name)
            Set NavShape = ws.Shapes.AddShape(1, BarLeft, BarTop, BarWidth, 15.75)  'msoShapeRectangle
            NavShape.Name = IIf(IsCurrent, "Nav_Current", "Nav_" & CStr(Entry(1)))
            NavShape.Placement = 3
            NavShape.TextFrame.Characters.Text = CStr(Entry(1))
            If Not IsCurrent Then
                ws.Hyperlinks.Add NavShape, "", "'" & CStr(Entry(1)) & "'!A1", "Go to " & CStr(Entry(1))
            End If
            EntryNames(Position - 1) = NavShape.Name
            BarNames(BarCount) = NavShape.Name
            BarCount = BarCount + 1
            'A strip of the sheet's role color at the entry's left edge; amber on the current sheet
            StripColor = IIf(CStr(Entry(1)) = SH_COVER Or CStr(Entry(1)) = SH_HOME Or _
                CStr(Entry(1)) = SH_README, RGB(143, 170, 220), _
                RoleColor(CStr(Entry(1))))
            Set StripShape = ws.Shapes.AddShape(1, BarLeft, BarTop, 2.25, 15.75)
            StripShape.Name = "Nav_" & CStr(Entry(1)) & "_Mark"
            StripShape.Placement = 3
            StripShape.Fill.ForeColor.RGB = IIf(IsCurrent, COLOR_BRAND_TEXT, StripColor)
            BarNames(BarCount) = StripShape.Name
            BarCount = BarCount + 1
            BarTop = BarTop + 17
        Next Position
    'Keep the names of the shapes added
        ReDim Preserve HeadingNames(0 To HeadingCount - 1)
        ReDim Preserve BarNames(0 To BarCount - 1)

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Format all the headings, then all the entries, in one call per property: each call costs
    'about as much for one shape as for all of them (#425)
        ws.Shapes.Range(BarNames).Line.Visible = 0
        With ws.Shapes.Range(HeadingNames)
            .Fill.Visible = 0
            .TextFrame2.MarginLeft = 3
            .TextFrame2.MarginTop = 0
            .TextFrame2.MarginBottom = 1.5
            .TextFrame2.VerticalAnchor = 4  'msoAnchorBottom
            .TextFrame2.TextRange.Font.Name = FONT_NAME
            .TextFrame2.TextRange.Font.Size = 7
            .TextFrame2.TextRange.Font.Bold = -1  'msoTrue
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = COLOR_BRAND_TEXT
        End With
        With ws.Shapes.Range(EntryNames)
            .Fill.ForeColor.RGB = COLOR_NAV_ENTRY
            .TextFrame2.MarginLeft = 9
            .TextFrame2.MarginTop = 0
            .TextFrame2.MarginBottom = 0
            .TextFrame2.VerticalAnchor = 3  'msoAnchorMiddle
            .TextFrame2.TextRange.ParagraphFormat.Alignment = 1  'msoAlignLeft
            .TextFrame2.TextRange.Font.Name = FONT_NAME
            .TextFrame2.TextRange.Font.Size = 9
            .TextFrame2.TextRange.Font.Bold = 0  'msoFalse
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = COLOR_NAV_TEXT
        End With
    'Draw the current sheet's entry in the title bar color with white bold text
        With ws.Shapes("Nav_Current")
            .Fill.ForeColor.RGB = COLOR_TITLE_BAR
            .TextFrame2.TextRange.Font.Bold = -1
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = COLOR_WHITE
        End With

'-------------------------------------------------------------------------------
' ADD THE TOGGLE TRIANGLES
'-------------------------------------------------------------------------------
    'Add the triangle that hides the bar (left, shown) and the one that shows it (right, hidden) at the
    'left of B1: a triangle is drawn pointing up and turned, so its box is 9 wide and 6.75 high before the turn
        For ToggleStep = 0 To 1
            Set NavShape = ws.Shapes.AddShape(7, ws.Cells(1, 2).Left + 2.625, _
                ws.Cells(1, 2).Top + ws.Rows(1).Height / 2 - 3.375, 9, 6.75)  'msoShapeIsoscelesTriangle
            NavShape.Name = IIf(ToggleStep = 0, NAV_TOGGLE_HIDE, NAV_TOGGLE_SHOW)
            NavShape.Rotation = IIf(ToggleStep = 0, 270, 90)
            NavShape.Placement = 2  'xlMove: follows column B when column A is hidden
            NavShape.Fill.ForeColor.RGB = COLOR_NAV_TEXT
            NavShape.Line.Visible = 0
            NavShape.Shadow.Visible = 0
            NavShape.OnAction = "ToggleNavigationBar"
            NavShape.AlternativeText = IIf(ToggleStep = 0, "Hide the navigation bar", "Show the navigation bar")
            NavShape.Visible = IIf(ToggleStep = 0, -1, 0)  'msoTrue, msoFalse
        Next ToggleStep
    'Restore normal error handling
        On Error GoTo 0
    'Release the object references
        Set NavShape = Nothing
        Set StripShape = Nothing

End Sub

Private Sub RemoveNavigation(ByVal ws As Object)

'
'-------------------------------------------------------------------------------
'                     REMOVE THE NAVIGATION BAR OF A SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the shapes of a sheet whose name starts with "Nav".
'
' INPUTS
'   ws
'     Sheet to clear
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.RemoveNavigation"

    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Ignore errors from the host
        On Error Resume Next
    'Delete the navigation shapes, from the last to the first
        For Index = ws.Shapes.Count To 1 Step -1
            If Left$(ws.Shapes(Index).Name, 3) = "Nav" Then ws.Shapes(Index).Delete
        Next Index
    'Restore normal error handling
        On Error GoTo 0

End Sub

'
'-------------------------------------------------------------------------------
'
'                           CONTROL AND OUTPUT SHEETS
'
'-------------------------------------------------------------------------------
'

Private Sub BuildControl()

'
'-------------------------------------------------------------------------------
'                            BUILD THE CONTROL SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the Control sheet: the frame, the table of run settings and the table of the
'   identity shown on Cover.
'
' WHY THIS EXISTS
'   The run reads its settings from the first table; the second one only feeds the cover.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the frame and the column widths, then the [SETTINGS] table with the reporting
'   currency, four national-discretion flags, the multiplier of the total requirement and
'   the two switches of treatment COM_SPOT_TENOR and OFFSHORE_CCY_MAP (#669), all with
'   their defaults and references. The Value column is the editable one and is
'   centered; repeated keys are highlighted. Below it, the [IDENTITY] table with ENTITY and
'   CLASSIFICATION, blank and editable, which Cover shows under its links (#611, #670).
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the text writes raise normally.
'
' DEPENDENCIES
'   ApplyFrame, SetWidths, PutTable, PutRow, FormatParamRows; TAG_IDENTITY (CORE_Config).
'
' NOTES
'   The discretion flags default to FALSE, OFFSHORE_CCY_MAP to TRUE, COM_SPOT_TENOR to CRR
'   and the reporting currency to EUR. A description stays
'   under about 170 characters: the Description column is 125 wide, and the acceptance
'   check of Excel fails when a text does not fit (#495). The run does not read [IDENTITY]:
'   it is not part of the fingerprint of the outputs nor of the comparison with the
'   delivered values (ParameterTableNames of CORE_Params), and the checks of the contracts
'   and of the traceability leave it out (RUN_UNREAD_TABLES of tools/traceability.py).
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
    Const PROC_NAME             As String = "M_Setup.BuildControl"

    Dim ControlSheet            As Object       'Control sheet
    Dim RowIndex                As Long         'Row being written

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Locate the Control sheet
        Set ControlSheet = GetSheet(SH_CONTROL)
    'Write the frame and set the column widths
        ApplyFrame ControlSheet, "Control", "Run settings and actions.", 6
        SetWidths ControlSheet, Array(34, 14, 125, 16)

'-------------------------------------------------------------------------------
' WRITE THE SETTINGS
'-------------------------------------------------------------------------------
    'Write the settings heading and the header row
        RowIndex = PutTable(ControlSheet, LAYOUT_HEADER_ROW, "SETTINGS", "Run settings", Array("Code", "Value", "Description", "Reference"))
    'Write the eight settings with their defaults and references
        PutRow ControlSheet, RowIndex, Array("REPORTING_CCY", "EUR", "Reporting currency; FX sensitivities are against this currency", "Article 325q(1)")
        PutRow ControlSheet, RowIndex + 1, Array("GIRR_SPECIFIED_CCY_DISCRETION", True, "TRUE, as the CRR requires: GIRR delta risk weights (tenor, inflation, XCCY basis) divided by sqrt(2) for the most liquid currencies of P_GIRR and the reporting currency", "Article 325ae(3)")
        PutRow ControlSheet, RowIndex + 2, Array("FX_SPECIFIED_PAIR_DISCRETION", True, "TRUE, as the CRR requires: FX risk weight divided by sqrt(2) for the most liquid currency pairs of P_FX", "Article 325av(4)")
        PutRow ControlSheet, RowIndex + 3, Array("FX_CURVATURE_DIVISOR", False, "TRUE: FX curvature CVRs divided by 1.5 for options that do not reference the reporting currency (In_Curvature References reporting ccy not TRUE)", "Article 325q(5)")
        PutRow ControlSheet, RowIndex + 4, Array("FX_CURVATURE_DIVISOR_ALL", False, "TRUE: all FX curvature CVRs divided by 1.5; needs supervisory approval and curvature sensitivities for all currencies, including the reporting currency", "Article 325q(6)")
        PutRow ControlSheet, RowIndex + 5, Array("MARKET_RISK_MULTIPLIER", 1, "Multiplier of the total requirement: 1, or the bank-specific multiplier of Delegated Regulation (EU) 2026/1221, calibrated every three months outside the workbook", "Article 495v")
    'Write the two switches of treatment (#669)
        PutRow ControlSheet, RowIndex + 6, Array("COM_SPOT_TENOR", COM_SPOT_CRR, "Commodity delta tenor 0. CRR: on the SPOT_VERTEX of P_COM, with a warning per row. MAR: kept at 0 as a vertex of its own, as in MAR21.13", "Article 325p(2)")
        PutRow ControlSheet, RowIndex + 7, Array("OFFSHORE_CCY_MAP", True, "TRUE: an offshore code, such as CNH, is read as the currency CURRENCY_MAP of P_General gives it. FALSE: as a currency of its own", "Article 325q(4)")
    'Format the rows: the Value column is editable and repeated keys are highlighted
        FormatParamRows ControlSheet, RowIndex, RowIndex + 7, 4, 2, 2, "", True
    'Center the Value column; ignore formatting errors
        On Error Resume Next
        ControlSheet.Range(TableCell(ControlSheet, RowIndex, 2), _
            TableCell(ControlSheet, RowIndex + 7, 2)).HorizontalAlignment = -4108
        On Error GoTo 0

    'Write the identity table, blank and editable, one row below the settings (#611)
        RowIndex = PutTable(ControlSheet, RowIndex + 9, TAG_IDENTITY, "Identity shown on Cover", Array("Code", "Value", "Description"))
        PutRow ControlSheet, RowIndex, Array("ENTITY", "", "Entity the results are for, shown on Cover; the run does not read it")
        PutRow ControlSheet, RowIndex + 1, Array("CLASSIFICATION", "", "Classification of the file, such as Internal or Confidential, shown on Cover; the run does not read it")
        FormatParamRows ControlSheet, RowIndex, RowIndex + 1, 3, 2, 2, ""
    'Release the object reference
        Set ControlSheet = Nothing

End Sub

Private Sub AddWorkbookButtons()

'
'-------------------------------------------------------------------------------
'                        ADD THE BUTTONS OF THE WORKBOOK
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes and recreates the buttons of every managed sheet that exists.
'
' BEHAVIOR
'   Calls AddButtonRow for each managed sheet that exists; AddButtonRow removes the sheet's
'   buttons first.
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
    Const PROC_NAME             As String = "M_Setup.AddWorkbookButtons"

    Dim SheetNames              As Variant      'Names of the managed sheets
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' ADD THE BUTTONS
'-------------------------------------------------------------------------------
    'Read the managed sheet names
        SheetNames = ManagedSheets()
    'Add the button row to each managed sheet that exists
        For Index = LBound(SheetNames) To UBound(SheetNames)
            If SheetExists(CStr(SheetNames(Index))) Then AddButtonRow GetSheet(CStr(SheetNames(Index)))
        Next Index

End Sub

Private Sub BuildOutputSheets()

'
'-------------------------------------------------------------------------------
'                            BUILD THE OUTPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the frame and the placeholder of the seven output sheets: Results, Out_Summary,
'   Out_RiskClass, Out_Buckets, Out_DRC, Out_DRC_SEC and Log.
'
' WHY THIS EXISTS
'   The run rewrites these sheets; until then they show a placeholder.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each sheet: writes the frame with its title and subtitle, sets the column widths and
'   writes the output placeholder. On Results, row RESULTS_BANNER_ROW, between the
'   subtitle and the table, takes the formula of IncompleteBannerFormula, in red and bold,
'   and is raised to fit it (#640). Then shows the state of the outputs as NONE (#596).
'
' ERROR POLICY
'   Formatting is best effort inside the helpers and for the warning (On Error Resume
'   Next); the text writes raise normally.
'
' DEPENDENCIES
'   ApplyFrame, SetWidths, IncompleteBannerFormula; WriteOutputPlaceholder (CORE_Sheet);
'   WriteRunFingerprint, WriteOutputsState (CORE_Output); RESULTS_BANNER_ROW,
'   COLOR_FAIL_TEXT (CORE_Config).
'
' NOTES
'   The warning is a formula on Out_Summary, so it shows after a run that rejected rows
'   and goes away when the outputs are cleared, without code of the run.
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
    Const PROC_NAME             As String = "M_Setup.BuildOutputSheets"

    Dim OutputSheet             As Object       'Output sheet being built

'-------------------------------------------------------------------------------
' BUILD RESULTS
'-------------------------------------------------------------------------------
    'Build the Results sheet
        Set OutputSheet = GetSheet(SH_RESULTS)
        ApplyFrame OutputSheet, "Results", "Capital by risk class, component and correlation scenario (CRR Article 325h), reporting currency.", 9
        SetWidths OutputSheet, Array(26, 14, 16, 16, 16)
        WriteOutputPlaceholder OutputSheet
    'Write the warning of incomplete results above the table (#640)
        OutputSheet.Cells(RESULTS_BANNER_ROW, LAYOUT_FIRST_COL).Formula = IncompleteBannerFormula()
    'Style the warning and raise its row to fit it; ignore formatting errors
        On Error Resume Next
        OutputSheet.Rows(RESULTS_BANNER_ROW).RowHeight = 15
        With OutputSheet.Cells(RESULTS_BANNER_ROW, LAYOUT_FIRST_COL).Font
            .Bold = True
            .Size = 10
            .Color = COLOR_FAIL_TEXT
        End With
        On Error GoTo 0

'-------------------------------------------------------------------------------
' BUILD OUT_SUMMARY
'-------------------------------------------------------------------------------
    'Build the Out_Summary sheet
        Set OutputSheet = GetSheet(SH_OUT_SUMMARY)
        ApplyFrame OutputSheet, "Out_Summary", "Key results of the last run, read by the regression test and automation.", 5
        SetWidths OutputSheet, Array(28, 20)
        WriteOutputPlaceholder OutputSheet

'-------------------------------------------------------------------------------
' BUILD OUT_RISKCLASS
'-------------------------------------------------------------------------------
    'Build the Out_RiskClass sheet
        Set OutputSheet = GetSheet(SH_OUT_CLASS)
        ApplyFrame OutputSheet, "Out_RiskClass", "Capital per risk class, component and scenario; Alternative Sb used = Y when the alternative Sb of CRR Article 325f(8) applied.", 9
        SetWidths OutputSheet, Array(12, 13, 11, 16, 9, 13)
        WriteOutputPlaceholder OutputSheet

'-------------------------------------------------------------------------------
' BUILD OUT_BUCKETS
'-------------------------------------------------------------------------------
    'Build the Out_Buckets sheet
        Set OutputSheet = GetSheet(SH_OUT_BUCKETS)
        ApplyFrame OutputSheet, "Out_Buckets", "Kb and Sb per bucket. Notes: ALT_SB alternative Sb, UP/DOWN selected curvature scenario, OTHER other-sector bucket.", 11
        SetWidths OutputSheet, Array(12, 13, 11, 9, 16, 16, 11, 16)
        WriteOutputPlaceholder OutputSheet

'-------------------------------------------------------------------------------
' BUILD OUT_DRC
'-------------------------------------------------------------------------------
    'Build the Out_DRC sheet
        Set OutputSheet = GetSheet(SH_OUT_DRC)
        ApplyFrame OutputSheet, "Out_DRC", "Net jump-to-default per obligor after seniority netting, and the hedge benefit ratio and charge per bucket (CRR Articles 325x, 325y).", 18
        SetWidths OutputSheet, Array(16, 9, 13, 9, 14, 14, 3, 9, 14, 14, 10, 14, 14, 14)
        WriteOutputPlaceholder OutputSheet

'-------------------------------------------------------------------------------
' BUILD OUT_DRC_SEC
'-------------------------------------------------------------------------------
    'Build the Out_DRC_SEC sheet
        Set OutputSheet = GetSheet(SH_OUT_DRC_SEC)
        ApplyFrame OutputSheet, "Out_DRC_SEC", "Net jump-to-default per securitization tranche after netting, and the hedge benefit ratio and charge per bucket, " & _
            "outside the ACTP (CRR Articles 325z, 325aa) and in the ACTP (Articles 325ab-325ad).", 22
        SetWidths OutputSheet, Array(10, 18, 10, 14, 20, 8, 14, 14, 14, 8, 3, 10, 20, 14, 14, 9, 14, 14, 14)
        WriteOutputPlaceholder OutputSheet

'-------------------------------------------------------------------------------
' BUILD LOG
'-------------------------------------------------------------------------------
    'Build the Log sheet
        Set OutputSheet = GetSheet(SH_LOG)
        ApplyFrame OutputSheet, "Log", "Every rejected input row with the reason, warnings and the run status; Row and Reference name the row and its ID, " & _
            "Code, Field and Origin the rule, the input column and the part of the run.", LAYOUT_FIRST_COL + LOG_COLUMNS
        SetWidths OutputSheet, Array(9, 24, 110, 7, 24, 28, 16, 9)
        WriteOutputPlaceholder OutputSheet

'-------------------------------------------------------------------------------
' WRITE THE STATE OF THE OUTPUTS
'-------------------------------------------------------------------------------
    'No result yet: no fingerprint, and NONE on Results and Out_Summary (#596)
        WriteRunFingerprint vbNullString
        WriteOutputsState OUTPUTS_NONE
    'Release the sheet
        Set OutputSheet = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 INPUT SHEETS
'
'-------------------------------------------------------------------------------
'

Private Sub BuildInputSheets()

'
'-------------------------------------------------------------------------------
'                            BUILD THE INPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the six input sheets: In_Delta, In_Vega, In_Curvature, In_DRC, In_DRC_SEC and
'   In_RRAO.
'
' WHY THIS EXISTS
'   Each sheet differs in its subtitle, column captions, column widths and number formats.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BuildInputSheet once per sheet with its subtitle, captions, widths and formats.
'
' ERROR POLICY
'   None of its own: an error of BuildInputSheet raises to the caller.
'
' DEPENDENCIES
'   BuildInputSheet; FMT_AMOUNT, FMT_YEARS.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' BUILD THE SHEETS
'-------------------------------------------------------------------------------
    'Build the delta input sheet
        BuildInputSheet SH_IN_DELTA, "Delta sensitivities in the reporting currency; rows with the same risk factor are netted (CRR Article 325f(5)).", _
            Array("ID", "RiskClass", "Bucket", "Qualifier", "SubType", "Tenor", "Sensitivity", "Comment"), _
            Array(10, 16, 12, 18, 13, 10, 16, 34), Array("", "", "", "", "", FMT_YEARS, FMT_AMOUNT, "")
    'Build the vega input sheet
        BuildInputSheet SH_IN_VEGA, "Vega x implied volatility per option maturity (and GIRR YIELD underlying maturity; GIRR INFLATION and XCCY: none), CRR Article 325s and MAR21.8 FAQ4.", _
            Array("ID", "RiskClass", "Bucket", "Qualifier", "SubType", "OptionMaturity", "UnderlyingMaturity", "Sensitivity", "Comment"), _
            Array(10, 16, 12, 18, 13, 18, 22, 16, 34), Array("", "", "", "", "", FMT_YEARS, FMT_YEARS, FMT_AMOUNT, "")
    'Build the curvature input sheet
        BuildInputSheet SH_IN_CURV, "Curvature risk CVR up and CVR down per risk factor, net across instruments, positive for a loss and before the FX divisor; shocks per CRR Articles 325g and 325ax(5)-(6).", _
            Array("ID", "RiskClass", "Bucket", "Qualifier", "SubType", "CVR_Up", "CVR_Down", "RefReportingCcy", "Comment"), _
            Array(10, 16, 12, 18, 13, 14, 14, 20, 34), Array("", "", "", "", "", FMT_AMOUNT, FMT_AMOUNT, "", "")
    'Build the DRC input sheet
        BuildInputSheet SH_IN_DRC, "Positions for the default risk charge: signed notional and market value, maturity in years, optional LGD override (CRR Articles 325w-325y).", _
            Array("ID", "Obligor", "Bucket", "CreditQuality", "Seniority", "Notional", "MarketValue", "Maturity", "LGD", "Comment"), _
            Array(10, 16, 12, 18, 15, 14, 18, 14, 8, 30), _
            Array("", "", "", "", "", FMT_AMOUNT, FMT_AMOUNT, FMT_YEARS, FMT_YEARS, "")
    'Build the securitization DRC input sheet
        BuildInputSheet SH_IN_DRC_SEC, "Securitization positions for the default risk charge: signed market value, maturity in years, " & _
            "risk weight of the tranche (CRR Articles 325z-325ad).", _
            Array("ID", "Portfolio", "Pool", "Tranche", "Bucket", "Product", "RiskWeight", "CreditQuality", "MarketValue", _
            "Maturity", "Cash", "Comment"), _
            Array(10, 14, 18, 12, 22, 16, 16, 18, 18, 12, 8, 30), _
            Array("", "", "", "", "", "", FMT_YEARS, "", FMT_AMOUNT, FMT_YEARS, "", "")
    'Build the RRAO input sheet
        BuildInputSheet SH_IN_RRAO, "Gross notional of instruments with residual risks, by category of P_RRAO (CRR Article 325u).", _
            Array("ID", "Category", "GrossNotional", "Comment"), Array(10, 14, 20, 50), Array("", "", FMT_AMOUNT, "")

End Sub

Private Sub BuildInputSheet( _
    ByVal sheetName As String, _
    ByVal subtitle As String, _
    ByVal headers As Variant, _
    ByVal widths As Variant, _
    ByVal formats As Variant)
'
'-------------------------------------------------------------------------------
'                             BUILD AN INPUT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds one input sheet: frame, column widths, header row, INPUT_ROWS formatted input
'   rows, number formats and an autofilter.
'
' WHY THIS EXISTS
'   The six input sheets share one layout and differ only in their subtitle, captions,
'   widths and formats.
'
' INPUTS
'   sheetName
'     Name of the input sheet
'
'   subtitle
'     Text of the subtitle row
'
'   headers
'     Array of the column captions
'
'   widths
'     Array of the column widths
'
'   formats
'     Array with the number format of each column, or an empty text for none
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the contents and the formats of the sheet (the data validation stays). Unlocks the
'   table columns down to the last row of the sheet and locks their cells above the first data
'   row again. Writes the
'   frame, widths, header row and a note on each header, formats the input rows as input cells, applies the number
'   formats and adds the autofilter. Centers the risk class and bucket columns (the second
'   and third).
'
' ERROR POLICY
'   Formatting is best effort (On Error Resume Next); the writes raise normally.
'
' DEPENDENCIES
'   ClearCells, ApplyFrame, SetWidths, InputNotes; WriteTableHeader, WriteHeaderNotes,
'   FormatDataRows, TableCell (CORE_Sheet).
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
    Const PROC_NAME             As String = "M_Setup.BuildInputSheet"

    Dim InputSheet              As Object       'Input sheet being built
    Dim ColumnCount             As Long         'Number of columns
    Dim ColumnIndex             As Long         'Column being formatted

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set InputSheet = GetSheet(sheetName)
    'Clear the contents and formats; the data validation stays
        ClearCells InputSheet
    'Count the columns from the captions
        ColumnCount = UBound(headers) - LBound(headers) + 1
    'Unlock the table columns down to the last row of the sheet, so a portfolio longer than the
    'pre-formatted rows can be typed or pasted on the protected sheet, and lock the frame and the
    'header above the first data row again (#517)
        InputSheet.Range(TableCell(InputSheet, 1, 1), TableCell(InputSheet, 1, ColumnCount)).EntireColumn.Locked = False
        InputSheet.Range(TableCell(InputSheet, 1, 1), _
            TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW - 1, ColumnCount)).Locked = True
    'Write the frame and set the column widths
        ApplyFrame InputSheet, sheetName, subtitle, LAYOUT_FIRST_COL + ColumnCount - 1
        SetWidths InputSheet, widths
    'Write the header row
        WriteTableHeader InputSheet, LAYOUT_HEADER_ROW, headers, COLOR_INPUT_HEADER
    'Explain each column in a note on its header (#346)
        WriteHeaderNotes InputSheet, LAYOUT_HEADER_ROW, InputNotes(sheetName)
    'Format the input rows as input cells
        FormatDataRows InputSheet, LAYOUT_FIRST_DATA_ROW, LAYOUT_FIRST_DATA_ROW + INPUT_ROWS - 1, ColumnCount, 0, _
            "", True

'-------------------------------------------------------------------------------
' FORMAT THE COLUMNS
'-------------------------------------------------------------------------------
    'Ignore formatting errors
        On Error Resume Next
    'Apply the number format of each column that has one
        For ColumnIndex = 1 To ColumnCount
            If formats(LBound(formats) + ColumnIndex - 1) <> vbNullString Then
                InputSheet.Range(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW, ColumnIndex), _
                    TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + INPUT_ROWS - 1, _
                    ColumnIndex)).NumberFormat = formats(LBound(formats) + ColumnIndex - 1)
            End If
        Next ColumnIndex
    'Add the autofilter to the header row
        InputSheet.Range(TableCell(InputSheet, LAYOUT_HEADER_ROW, 1), _
            TableCell(InputSheet, LAYOUT_HEADER_ROW, ColumnCount)).AutoFilter
    'Center the short codes, risk class and bucket
        InputSheet.Range(TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW, 2), _
            TableCell(InputSheet, LAYOUT_FIRST_DATA_ROW + INPUT_ROWS - 1, 3)).HorizontalAlignment = -4108
    'Restore normal error handling
        On Error GoTo 0
    'Release the object reference
        Set InputSheet = Nothing

End Sub

Private Function InputNotes(ByVal sheetName As String) As Variant

'
'-------------------------------------------------------------------------------
'                      RETURN THE NOTES OF AN INPUT SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the note of each column header of an input sheet: what the column holds and
'   which values the run accepts.
'
' WHY THIS EXISTS
'   The reference template explains each field of its input sheets in a note on the header
'   (#346); the conventions were only on the README sheet.
'
' INPUTS
'   sheetName
'     Name of the input sheet
'
' RETURNS
'   An array with one text per column, in the order of the captions of BuildInputSheets, or
'   an empty array for a sheet that is not an input sheet.
'
' BEHAVIOR
'   Builds the texts that several sheets share once, then the array of the sheet.
'
' ERROR POLICY
'   None. Nothing here raises.
'
' DEPENDENCIES
'   SH_IN_DELTA, SH_IN_VEGA, SH_IN_CURV, SH_IN_DRC, SH_IN_DRC_SEC, SH_IN_RRAO (CORE_Config).
'
' NOTES
'   The texts say what the run accepts; a change to a rule of the run changes its note.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.InputNotes"

    Dim Notes()                 As String       'Note of each column
    Dim IdNote                  As String       'Note of the ID column
    Dim RiskNote                As String       'Note of the risk class column
    Dim BucketNote              As String       'Note of the bucket column
    Dim QualifierNote           As String       'Note of the qualifier column
    Dim CommentNote             As String       'Note of the comment column

'-------------------------------------------------------------------------------
' WRITE THE SHARED NOTES
'-------------------------------------------------------------------------------
    'Write the notes that several sheets share
        IdNote = "Free label of the row; the run does not read it. The Log names a rejected row by its sheet and " & _
            "row number."
        RiskNote = "GIRR, CSR_NS (credit spread, non-securitization), CSR_SEC_NCTP (credit spread, securitization " & _
            "not in the correlation trading portfolio), CSR_SEC_CTP (securitization in the alternative correlation " & _
            "trading portfolio, ACTP), EQ, COM or FX. An ACTP position also goes to In_RRAO as OTHER (CRR Article " & _
            "325u(2)(b)(ii)); its hedges do not."
        BucketNote = "GIRR and FX: the ISO currency code, one for every variant of a currency (KRW, not KRO). CSR_NS " & _
            "1-20 (CRR Article 325ah; delta: bucket 10 as 10A, credit quality step 1, or 10B, steps 2 to " & _
            "3), CSR_SEC_NCTP 1-25 (CRR Article 325am, Table 7, with the SEC-ERBA credit quality), CSR_SEC_CTP 1-18 (CRR Article 325ak, Table 6), EQ 1-13 (CRR Article 325ap), COM 1-11 with 3A (EU ETS carbon trading) and 3B (other carbon trading) " & _
            "(CRR Article 325as; see the P_* sheets)."
        QualifierNote = "GIRR: curve name; XCCY: the currency the basis is over, EUR or USD (P_GIRR), not the " & _
            "bucket's own; INFLATION: not " & _
            "read, one risk factor per currency. CSR_NS and EQ: issuer or index. CSR_SEC_NCTP: the tranche; two " & _
            "rows with the same qualifier are the same tranche (more than 80% overlap in notional terms, CRR " & _
            "Article 325an(1)). CSR_SEC_CTP: the issuer of an underlying exposure (CRR Article 325n(3)). COM: the commodity; two " & _
            "commodities are distinct as CRR Article 325at says (for electricity, each region and each delivery period " & _
            "such as peak or off-peak). FX: the currency."
        CommentNote = "Free text; the run does not read it."

'-------------------------------------------------------------------------------
' WRITE THE NOTES OF THE SHEET
'-------------------------------------------------------------------------------
    'Write one note per column of the sheet, in the order of its captions
        Select Case sheetName
            Case SH_IN_DELTA
                ReDim Notes(1 To 8)
                Notes(1) = IdNote
                Notes(2) = RiskNote
                Notes(3) = BucketNote
                Notes(4) = QualifierNote
                Notes(5) = "GIRR: YIELD (blank means YIELD), INFLATION or XCCY. CSR_NS, CSR_SEC_NCTP and CSR_SEC_CTP: BOND (blank) or CDS. EQ: SPOT " & _
                    "(blank) or REPO. COM: delivery location, free text. FX: none."
                Notes(6) = "Years, on a regulatory vertex only: GIRR YIELD 0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30; CSR_NS " & _
                    "and both CSR_SEC classes 0.5, 1, 3, 5, 10; COM 0.25 ... 30 (0, spot, goes to 0.25). GIRR INFLATION and XCCY, EQ " & _
                    "and FX: not read. Assign other maturities to the vertices first (CRR Articles 325l(1), 325m(1), " & _
                    "325n(5), 325p(2))."
                Notes(7) = "In the reporting currency, as CRR Article 325r defines it: GIRR and the CSR classes, PV change for 1 bp /" & _
                    " 0.0001; EQ, COM and FX, PV change for a 1% relative shift / 0.01. Rows with the same risk " & _
                    "factor are netted (CRR Article 325f(5))."
                Notes(8) = CommentNote
            Case SH_IN_VEGA
                ReDim Notes(1 To 9)
                Notes(1) = IdNote
                Notes(2) = RiskNote
                Notes(3) = BucketNote
                Notes(4) = QualifierNote
                Notes(5) = "The delta sub-type of the same risk factor: GIRR YIELD (or blank), INFLATION or XCCY; CSR_NS " & _
                    "and both CSR_SEC classes BOND or CDS, merged per name or tranche; EQ SPOT or blank (REPO has no vega); COM delivery location; FX " & _
                    "none."
                Notes(6) = "Years, on a vega vertex: 0.5, 1, 3, 5 or 10."
                Notes(7) = "GIRR YIELD only: the residual maturity of the underlying, 0.5, 1, 3, 5 or 10 years. Blank on " & _
                    "every other row; GIRR INFLATION and XCCY take the option maturity only (MAR21.8 FAQ4)."
                Notes(8) = "Vega times implied volatility, in the reporting currency (CRR Article 325s). No row for an ACTP " & _
                    "tranche without an implied volatility: its delta and curvature still apply (Article 325s)."
                Notes(9) = CommentNote
            Case SH_IN_CURV
                ReDim Notes(1 To 9)
                Notes(1) = IdNote
                Notes(2) = RiskNote
                Notes(3) = BucketNote
                Notes(4) = QualifierNote
                Notes(5) = "GIRR: YIELD or blank (no curvature for INFLATION and XCCY). CSR_NS and both CSR_SEC classes: BOND or " & _
                    "CDS, merged per issuer or tranche. EQ: SPOT or blank. COM: delivery location, merged per commodity. FX: none."
                Notes(6) = "CVR up in the reporting currency: net across instruments for the risk factor, positive for a " & _
                    "loss, after the prescribed upward shock and before any FX divisor (CRR Articles 325g, 325ax(5)-(6))."
                Notes(7) = "CVR down in the reporting currency: as CVR up, for the downward shock."
                Notes(8) = "FX only: TRUE when the option references the reporting currency; the FX curvature divisor of " & _
                    "Control does not apply to that row (CRR Article 325q(5))."
                Notes(9) = CommentNote
            Case SH_IN_DRC
                ReDim Notes(1 To 10)
                Notes(1) = IdNote
                Notes(2) = "Name of the obligor; required. A short offsets a long of the same obligor when its seniority is " & _
                    "equal or lower (CRR Article 325x(1))."
                Notes(3) = "CORP, SOV or LGM (local governments and municipalities); see P_DRC."
                Notes(4) = "CQS1 to CQS6 (credit quality step), UNRATED or DEFAULTED (CRR Article 325y(1)), or ZERO_RW for an " & _
                    "exposure with a 0% risk weight under the standardized approach for credit risk (Article 325y(2)); " & _
                    "sets the risk weight."
                Notes(5) = "EQUITY, NON_SENIOR, SENIOR or COVERED; sets the rank for the offset and the LGD: 100%, 100%, " & _
                    "75%, 25% (CRR Article 325w(3) and (6))."
                Notes(6) = "Signed, in the reporting currency: positive for a long, negative for a short."
                Notes(7) = "Signed market value in the reporting currency. Jump-to-default = LGD x notional + (market value " & _
                    "- notional)."
                Notes(8) = "Years, for the maturity scaling: floor three months, cap one year. Blank counts as one year. " & _
                    "Cash equity: three months or at least one year (CRR Article 325x(4)), unless " & _
                    "EQUITY_ANY_MATURITY on P_DRC is TRUE."
                Notes(9) = "Optional override of the LGD, as a fraction, for example 0.75. Blank: the LGD of the seniority."
                Notes(10) = CommentNote
            Case SH_IN_DRC_SEC
                ReDim Notes(1 To 12)
                Notes(1) = IdNote
                Notes(2) = "NCTP, a securitization not in the alternative correlation trading portfolio (CRR Articles " & _
                    "325z, 325aa), or CTP, a position of the ACTP: a tranche, its hedges, or a non-tranched hedge such as " & _
                    "an index or a single-name CDS (Articles 325ab-325ad)."
                Notes(3) = "The securitized pool, or for the ACTP the index and its series; required. Positions offset " & _
                    "only inside one pool, tranche and product (CRR Articles 325z(2), 325ac(4))."
                Notes(4) = "The tranche, for example its attachment and detachment points; required for a tranched " & _
                    "product. Blank for a non-tranched product. Positions of one tranche net (CRR Article 325z(2))."
                Notes(5) = "NCTP: a bucket of DRC_SEC_BUCKETS on P_DRC, CORPORATE or the asset class and region, such as " & _
                    "RMBS_EUROPE (CRR Article 325aa(4)). CTP: the index, free text; every position of one index is in " & _
                    "one bucket (Article 325ad(2))."
                Notes(6) = "TRANCHED (blank) or NON_TRANCHED. A position outside the ACTP is tranched; NON_TRANCHED is " & _
                    "a hedge of the ACTP that is not tranched (CRR Articles 325ab(1), 325ad(1))."
                Notes(7) = "Tranched product: the risk weight of the tranche in the non-trading book, as a fraction, for " & _
                    "example 0.20, with a maturity of one year under the SEC-IRBA and SEC-ERBA (CRR Article 325aa(2)); " & _
                    "the default risk weight is RW_FACTOR on P_DRC (8%) times it (Articles 325aa(1), 325ad(1)(b)). " & _
                    "Blank for a non-tranched product."
                Notes(8) = "Non-tranched product of the ACTP: the credit quality of DRC_RW on P_DRC, which sets its " & _
                    "default risk weight (CRR Article 325ad(1)(a)). Blank otherwise."
                Notes(9) = "Signed market value in the reporting currency: positive for a long, negative for a short. " & _
                    "It is the jump-to-default (CRR Articles 325z(1), 325ac(2))."
                Notes(10) = "Years, for the maturity scaling: floor three months, cap one year. Blank counts as one " & _
                    "year (CRR Articles 325x, 325z(5))."
                Notes(11) = "Y for a cash position, N or blank otherwise. When every position of a tranche is cash, its " & _
                    "weighted amount is capped at its fair value (CRR Article 325aa(3)). Not read in the ACTP."
                Notes(12) = CommentNote
            Case SH_IN_RRAO
                ReDim Notes(1 To 4)
                Notes(1) = IdNote
                Notes(2) = "A category of RRAO_RW on P_RRAO: EXOTIC, an exotic underlying (1.0%), OTHER, other residual " & _
                    "risks (0.1%) (CRR Article 325u(3)), or a category with a multiplier of 0."
                Notes(3) = "Gross notional in the reporting currency (CRR Article 325u(3))."
                Notes(4) = CommentNote
            Case Else
                InputNotes = Array()
                Exit Function
        End Select

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the notes of the sheet
        InputNotes = Notes

End Function

'
'-------------------------------------------------------------------------------
'
'                                STAGING SHEETS
'
'-------------------------------------------------------------------------------
'

Private Sub BuildStagingSheets()

'
'-------------------------------------------------------------------------------
'                           BUILD THE STAGING SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the six staging sheets of the CSV import, one per input sheet: Import_Delta,
'   Import_Vega, Import_Curvature, Import_DRC, Import_DRC_SEC and Import_RRAO.
'
' WHY THIS EXISTS
'   An imported file is shown and corrected on its staging sheet before any of its rows
'   reaches an input sheet (#526).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BuildStagingSheet once per kind of file of the CSV format, in its order.
'
' ERROR POLICY
'   Raises what BuildStagingSheet raises.
'
' DEPENDENCIES
'   BuildStagingSheet; CSV_KINDS, CSV_LIST_SEPARATOR (CORE_CsvSchema).
'
' NOTES
'   The input sheets are built first: a staging sheet takes its column widths from them.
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
    Const PROC_NAME             As String = "M_Setup.BuildStagingSheets"

    Dim Kinds                   As Variant      'Kinds of file, in the order of the workbook
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' BUILD THE SHEETS
'-------------------------------------------------------------------------------
    'Build the staging sheet of each kind of file
        Kinds = Split(CSV_KINDS, CSV_LIST_SEPARATOR)
        For Index = LBound(Kinds) To UBound(Kinds)
            BuildStagingSheet CStr(Kinds(Index))
        Next Index

End Sub

Private Sub BuildStagingSheet(ByVal kind As String)

'
'-------------------------------------------------------------------------------
'                             BUILD A STAGING SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the staging sheet of one kind of file, empty: the frame, the block that tells
'   which file is staged, and the header of the table.
'
' WHY THIS EXISTS
'   The six staging sheets share one layout and differ only in the columns of their file.
'
' INPUTS
'   kind
'     Kind of file, as in CSV_KINDS
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the contents and the formats of the sheet. Sets the columns of the values to
'   text and unlocks them down to the last row of the sheet, so that a staged value is never
'   converted and can be corrected on the protected sheet; the rows above the first staged
'   row and the column of the line numbers stay locked. Writes the frame, takes the column
'   widths from the input sheet, writes the labels of the block above the table with the
'   status EMPTY and, on the fingerprint row, the label of the fingerprint of the last
'   validation (#527), and writes the header: CSV line, then the columns of the file, which
'   are those of the input sheet. Puts a note on the Status label that says what each
'   status means and which command comes next (#529). Adds the autofilter.
'
' ERROR POLICY
'   Formatting is best effort (On Error Resume Next); the writes raise normally.
'
' DEPENDENCIES
'   ClearCells, ApplyFrame; GetSheet, TableCell, WriteTableHeader, WriteHeaderNotes
'   (CORE_Sheet);
'   StagingSheetName (CORE_Staging); CsvSheetName, CsvColumnNames (CORE_CsvSchema); the
'   STAGING_* constants (CORE_Config).
'
' NOTES
'   No row is formatted here: a load formats the rows it writes.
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
    Const PROC_NAME             As String = "M_Setup.BuildStagingSheet"
    Const LINE_COLUMN_WIDTH     As Double = 13  'Width of the column of the line numbers; it also holds the labels
    Const STATUS_NOTE           As String = "EMPTY: no row; import a file. LOADED: the rows of the file loaded last. " & _
        "EDITED: changed since the load. VALID: validated without an error; Commit import can run. " & _
        "INVALID: validated with errors, listed on Log; correct them and validate again. " & _
        "OUT OF DATE: changed since the validation; validate again. " & _
        "COMMITTED: copied to the input sheet. The steps: Import, Validate staging, Commit import."

    Dim StagingSheet            As Object       'Staging sheet being built
    Dim InputSheet              As Object       'Input sheet the file fills
    Dim ColumnNames             As Variant      'Columns of the file
    Dim Headers()               As Variant      'Captions of the table: the line, then the columns
    Dim ColumnCount             As Long         'Columns of the table
    Dim ColumnIndex             As Long         'Column being set
    Dim Labels                  As Variant      'Labels of the block above the table
    Dim LabelIndex              As Long         'Label being written

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Locate the staging sheet and the input sheet of the kind
        Set StagingSheet = GetSheet(StagingSheetName(kind))
        Set InputSheet = GetSheet(CsvSheetName(kind))
    'Clear the contents and formats
        ClearCells StagingSheet
    'List the captions: the line of the file, then the columns of the file
        ColumnNames = Split(CsvColumnNames(kind), CSV_LIST_SEPARATOR)
        ColumnCount = UBound(ColumnNames) - LBound(ColumnNames) + 2
        ReDim Headers(0 To ColumnCount - 1)
        Headers(0) = "CSV line"
        For ColumnIndex = 2 To ColumnCount
            Headers(ColumnIndex - 1) = CStr(ColumnNames(LBound(ColumnNames) + ColumnIndex - 2))
        Next ColumnIndex
    'Keep the columns of the values as text; unlock the columns of the table, the line included so
    'that a whole record can be sorted, down to the last row of the sheet (#541); then lock the
    'frame, the block and the header above the first staged row again
        StagingSheet.Range(TableCell(StagingSheet, 1, 2), _
            TableCell(StagingSheet, 1, ColumnCount)).EntireColumn.NumberFormat = "@"
        StagingSheet.Range(TableCell(StagingSheet, 1, 1), _
            TableCell(StagingSheet, 1, ColumnCount)).EntireColumn.Locked = False
        StagingSheet.Range(TableCell(StagingSheet, 1, 1), _
            TableCell(StagingSheet, STAGING_FIRST_DATA_ROW - 1, ColumnCount)).Locked = True
    'Write the frame
        ApplyFrame StagingSheet, StagingSheet.Name, "Records of the " & kind & " CSV file loaded last, kept as text. " & _
            "A run does not read this sheet: its rows reach " & InputSheet.Name & " only through the import.", _
            LAYOUT_FIRST_COL + ColumnCount - 1

'-------------------------------------------------------------------------------
' WRITE THE BLOCK AND THE HEADER
'-------------------------------------------------------------------------------
    'Write the labels of the block above the table and the status of a sheet with no row
        Labels = Array("File", "Loaded", "Records", "Status", "Fingerprint")
        For LabelIndex = 0 To 4
            TableCell(StagingSheet, STAGING_FILE_ROW + LabelIndex, 1).Value = CStr(Labels(LabelIndex))
        Next LabelIndex
        TableCell(StagingSheet, STAGING_STATUS_ROW, 2).Value = STAGING_EMPTY
    'Write the label of the fingerprint of the last validation, beside the fingerprint of the load
        TableCell(StagingSheet, STAGING_MARK_ROW, STAGING_CHECK_COLUMN - 1).Value = "Validation"
    'Write the header row
        WriteTableHeader StagingSheet, STAGING_HEADER_ROW, Headers, COLOR_INPUT_HEADER
    'Say on the Status label what each status means and what comes next
        WriteHeaderNotes StagingSheet, STAGING_STATUS_ROW, Array(STATUS_NOTE)

'-------------------------------------------------------------------------------
' FORMAT
'-------------------------------------------------------------------------------
    'Ignore formatting errors
        On Error Resume Next
    'Set the widths: the column of the line numbers, then the widths of the input sheet
        StagingSheet.Columns(LAYOUT_FIRST_COL).ColumnWidth = LINE_COLUMN_WIDTH
        For ColumnIndex = 2 To ColumnCount
            StagingSheet.Columns(LAYOUT_FIRST_COL + ColumnIndex - 1).ColumnWidth = _
                InputSheet.Columns(LAYOUT_FIRST_COL + ColumnIndex - 2).ColumnWidth
        Next ColumnIndex
    'Show the labels in bold navy and the values at the left of their cells
        With StagingSheet.Range(TableCell(StagingSheet, STAGING_FILE_ROW, 1), _
            TableCell(StagingSheet, STAGING_MARK_ROW, 1))
            .Font.Bold = True
            .Font.Color = COLOR_INPUT_HEADER
        End With
        With TableCell(StagingSheet, STAGING_MARK_ROW, STAGING_CHECK_COLUMN - 1)
            .Font.Bold = True
            .Font.Color = COLOR_INPUT_HEADER
        End With
        StagingSheet.Range(TableCell(StagingSheet, STAGING_FILE_ROW, 2), _
            TableCell(StagingSheet, STAGING_MARK_ROW, 2)).HorizontalAlignment = -4131  'xlLeft
        TableCell(StagingSheet, STAGING_MARK_ROW, STAGING_CHECK_COLUMN).HorizontalAlignment = -4131  'xlLeft
    'The count of records is a number
        TableCell(StagingSheet, STAGING_RECORDS_ROW, 2).NumberFormat = "0"
    'Give the row between the block and the header the height of the spacer of the frame
        StagingSheet.Rows(STAGING_HEADER_ROW - 1).RowHeight = 9.95
    'Add the autofilter to the header row
        StagingSheet.Range(TableCell(StagingSheet, STAGING_HEADER_ROW, 1), _
            TableCell(StagingSheet, STAGING_HEADER_ROW, ColumnCount)).AutoFilter
    'Extend the print area to the header
        ExtendPrintArea StagingSheet, STAGING_HEADER_ROW, LAYOUT_FIRST_COL + ColumnCount - 1
    'Restore normal error handling
        On Error GoTo 0
    'Release the object references
        Set StagingSheet = Nothing
        Set InputSheet = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                               PARAMETER SHEETS
'
'-------------------------------------------------------------------------------
'

Private Sub WriteParameters()

'
'-------------------------------------------------------------------------------
'                          WRITE THE PARAMETER SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the default regulatory parameters to the nine P_* sheets.
'
' BEHAVIOR
'   Calls the Write procedure of each sheet in turn: General, GIRR, CSR, CSR
'   securitization, equity, commodity, FX, DRC, RRAO.
'
' DEPENDENCIES
'   WriteParamGeneral, WriteParamGirr, WriteParamCsr, WriteParamCsrSec, WriteParamEquity,
'   WriteParamCommodity, WriteParamFx, WriteParamDrc, WriteParamRrao.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE THE SHEETS
'-------------------------------------------------------------------------------
    'Write the parameter sheets one after the other
        WriteParamGeneral
        WriteParamGirr
        WriteParamCsr
        WriteParamCsrSec
        WriteParamEquity
        WriteParamCommodity
        WriteParamFx
        WriteParamDrc
        WriteParamRrao

End Sub

Private Sub WriteDeliveredParameters()

'
'-------------------------------------------------------------------------------
'                    KEEP A COPY OF THE DELIVERED PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Copies every setting and parameter table, as the run reads it, to the hidden sheet
'   Delivered, under its own tag.
'
' WHY THIS EXISTS
'   A run compares its tables with these copies and reports each difference (#534).
'   The build writes the copies from the tables it has just written, so that they
'   cannot drift from the template.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads the tables of ParameterTableNames as a run does
'     - adds the sheet Delivered after the last sheet, or clears it
'     - writes each table, in the order of ParameterTableNames, from the first row: the
'       tag in brackets, the header and the data rows, then a blank row; a text keeps its
'       type, so that a code such as 1 stays a text
'     - protects the sheet and hides it
'
' ERROR POLICY
'   Raises the error of a table that cannot be read: the template would be broken.
'
' DEPENDENCIES
'   EnsureSheet; ReadParameterTables (CORE_Input); ParameterTableNames (CORE_Params);
'   GetSheet, SheetExists, TableCell (CORE_Sheet); TABLE_FIELD_* (CORE_Util);
'   SH_DELIVERED (CORE_Config).
'
' NOTES
'   The sheet is not among ManagedSheets: the commands never write it, and it stays
'   protected and hidden.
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
    Const PROC_NAME             As String = "M_Setup.WriteDeliveredParameters"

    Dim Tables                  As Variant      'Tables as the run reads them
    Dim DeliveredSheet          As Object       'Sheet Delivered
    Dim TableIndex              As Long         'Table being copied
    Dim RowIndex                As Long         'Data row being copied
    Dim ColumnIndex             As Long         'Column being copied
    Dim TargetRow               As Long         'Row of the tag of the table
    Dim Captions                As Variant      'Captions of the header
    Dim TableData               As Variant      'Data rows of the table
    Dim CellValue               As Variant      'Value being copied
    Dim TargetCell              As Object       'Cell being written

'-------------------------------------------------------------------------------
' READ TABLES
'-------------------------------------------------------------------------------
    'Read the tables and stop on a table that cannot be read
        Tables = ReadParameterTables(ParameterTableNames())
        For TableIndex = LBound(Tables, 1) To UBound(Tables, 1)
            If Tables(TableIndex, TABLE_FIELD_ERROR) <> 0 Then
                Err.Raise Tables(TableIndex, TABLE_FIELD_ERROR), Tables(TableIndex, TABLE_FIELD_ERROR_SOURCE), _
                    Tables(TableIndex, TABLE_FIELD_ERROR_TEXT) 'The table names its own source; style-ignore: RaiseSource
            End If
        Next TableIndex

'-------------------------------------------------------------------------------
' PREPARE SHEET
'-------------------------------------------------------------------------------
    'Unprotect the sheet of an earlier build, then add it or clear it
        If SheetExists(SH_DELIVERED) Then GetSheet(SH_DELIVERED).Unprotect vbNullString
        EnsureSheet SH_DELIVERED
        Set DeliveredSheet = GetSheet(SH_DELIVERED)

'-------------------------------------------------------------------------------
' WRITE TABLES
'-------------------------------------------------------------------------------
    'Write the tag, the header and the data rows of each table, then a blank row
        TargetRow = 1
        For TableIndex = LBound(Tables, 1) To UBound(Tables, 1)
            TableCell(DeliveredSheet, TargetRow, 1).Value = "[" & Tables(TableIndex, TABLE_FIELD_TAG) & "]"
            Captions = Tables(TableIndex, TABLE_FIELD_HEADER)
            For ColumnIndex = 1 To CLng(Tables(TableIndex, TABLE_FIELD_COLUMNS))
                Set TargetCell = TableCell(DeliveredSheet, TargetRow + 1, ColumnIndex)
                TargetCell.NumberFormat = "@"
                TargetCell.Value = CStr(Captions(ColumnIndex))
            Next ColumnIndex
            TableData = Tables(TableIndex, TABLE_FIELD_DATA)
            For RowIndex = 1 To CLng(Tables(TableIndex, TABLE_FIELD_ROWS))
                For ColumnIndex = 1 To CLng(Tables(TableIndex, TABLE_FIELD_COLUMNS))
                    CellValue = TableData(RowIndex, ColumnIndex)
                    Set TargetCell = TableCell(DeliveredSheet, TargetRow + 1 + RowIndex, ColumnIndex)
                    If VarType(CellValue) = vbString Then TargetCell.NumberFormat = "@"
                    TargetCell.Value = CellValue
                Next ColumnIndex
            Next RowIndex
            TargetRow = TargetRow + CLng(Tables(TableIndex, TABLE_FIELD_ROWS)) + 3
        Next TableIndex

'-------------------------------------------------------------------------------
' PROTECT AND HIDE
'-------------------------------------------------------------------------------
    'Protect the sheet and hide it
        DeliveredSheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True
        DeliveredSheet.Visible = False
    'Release the object references
        Set DeliveredSheet = Nothing
        Set TargetCell = Nothing

End Sub

Private Function ParamSheet( _
    ByVal sheetName As String, _
    ByVal subtitle As String, _
    ByVal lastCol As Long) As Object
'
'-------------------------------------------------------------------------------
'                           PREPARE A PARAMETER SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears a parameter sheet, writes its frame and returns it.
'
' INPUTS
'   sheetName
'     Name of the parameter sheet
'
'   subtitle
'     Text of the subtitle row
'
'   lastCol
'     Last column of the brand bar and the title bar
'
' RETURNS
'   The worksheet.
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
    Const PROC_NAME             As String = "M_Setup.ParamSheet"

    Dim TargetSheet             As Object       'Parameter sheet

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set TargetSheet = GetSheet(sheetName)
    'Clear the contents and formats
        ClearCells TargetSheet
    'Write the frame
        ApplyFrame TargetSheet, sheetName, subtitle, lastCol

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the sheet
        Set ParamSheet = TargetSheet
    'Release the object reference
        Set TargetSheet = Nothing

End Function

Private Sub WriteParamGeneral()

'
'-------------------------------------------------------------------------------
'                         WRITE THE GENERAL PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_General sheet: correlation scenarios, vega parameters, vega risk
'   weights, regulatory vertices, the multiplier of the sensitivities-based method, the
'   currencies a run accepts and the map of the codes of the bank's systems.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes seven tagged tables:
'     - CORR_SCENARIOS: the high and low correlation multipliers (CRR Article 325h(2))
'     - VEGA: the option maturity correlation parameter (CRR Article 325ay(1))
'     - VEGA_RW: the vega risk weights by risk class and bucket (CRR Article 325ax(2),
'       Table 1)
'     - VERTICES: the tenors of GIRR, CSR, COM and the vega maturities (CRR Articles
'       325l(1) and 325m(1); commodity: Article 325p(2), which has no 0-year vertex; vega:
'       Articles 325l(7), 325m(2), 325o(3), 325p(3) and 325q(2))
'     - AGGREGATION: the multiplier of the sensitivities-based method (Delegated
'       Regulation (EU) 2026/1221, Article 495s(1))
'     - CURRENCIES: the currencies a GIRR or FX bucket may name, with their names: the
'       active currencies of ISO 4217 (list published on September 17, 2026), without fund
'       codes, precious metals, units of account and test codes, and BGN and HRK, which Annex
'       II of Delegated Regulation (EU) 2022/2058 still names in FX_SPECIFIED_PAIRS (#532)
'     - CURRENCY_MAP: the codes a GIRR or FX bucket may name in place of a currency, each
'       with the regulatory currency it stands for or the commodity bucket it belongs to:
'       CNH as CNY (CRR Article 325q(4)) and XAU, XAG, XPT and XPD in commodity bucket 7
'       (CRR Article 325as, Table 9) (#640)
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows; TableCell (CORE_Sheet).
'
' NOTES
'   A code that ISO 4217 does not assign is added to CURRENCY_MAP, not to CURRENCIES: a
'   row of CURRENCIES is a bucket of its own, while CRR Article 325q(4) makes the onshore
'   and offshore variants one risk factor.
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
    Const PROC_NAME             As String = "M_Setup.WriteParamGeneral"

    Dim GeneralSheet            As Object       'P_General sheet
    Dim RowIndex                As Long         'Row being written
    Dim Entries                 As String       'Currencies as code:name entries separated by semicolons
    Dim Currencies              As Variant      'Entries of the currency list
    Dim Parts                   As Variant      'Code and name of an entry
    Dim Index                   As Long         'Loop counter

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set GeneralSheet = ParamSheet(SH_P_GENERAL, "Correlation scenarios, vega parameters, regulatory vertices, aggregation and currencies. Codes in column C are read by the engine.", 7)
        SetWidths GeneralSheet, Array(22, 30, 10, 60)

'-------------------------------------------------------------------------------
' CORR_SCENARIOS
'-------------------------------------------------------------------------------
    'Write the correlation scenario multipliers
        RowIndex = PutTable(GeneralSheet, LAYOUT_HEADER_ROW, "CORR_SCENARIOS", "Correlation scenarios", Array("Code", "Value", "Reference"))
        PutRow GeneralSheet, RowIndex, Array("HIGH_MULTIPLIER", 1.25, "Article 325h(2)(b): rho_high = min(1.25 x rho, 100%)")
        PutRow GeneralSheet, RowIndex + 1, Array("LOW_MULTIPLIER", 0.75, "Article 325h(2)(c): rho_low = max(2 x rho - 100%, 75% x rho)")
        FormatParamRows GeneralSheet, RowIndex, RowIndex + 1, 3, 2, 2, "", True

'-------------------------------------------------------------------------------
' VEGA
'-------------------------------------------------------------------------------
    'Write the vega maturity correlation parameter
        RowIndex = PutTable(GeneralSheet, RowIndex + 3, "VEGA", "Vega maturity correlation", Array("Code", "Value", "Reference"))
        PutRow GeneralSheet, RowIndex, Array("ALPHA", 0.01, "Article 325ay(1): option maturity correlation parameter")
        FormatParamRows GeneralSheet, RowIndex, RowIndex, 3, 2, 2, "2", True

'-------------------------------------------------------------------------------
' VEGA_RW
'-------------------------------------------------------------------------------
    'Write the vega risk weights; the bucket * stands for every bucket without a row of its own
        RowIndex = PutTable(GeneralSheet, RowIndex + 2, "VEGA_RW", "Vega risk weights (* = every other bucket)", Array("RiskClass", "Bucket", "RW", "Reference"))
        PutRow GeneralSheet, RowIndex, Array("GIRR", "*", 1, "Article 325ax(2), Table 1")
        PutRow GeneralSheet, RowIndex + 1, Array("CSR_NS", "*", 1, "Article 325ax(2), Table 1")
        PutRow GeneralSheet, RowIndex + 2, Array("CSR_SEC_NCTP", "*", 1, "Article 325ax(2), Table 1: CSR securitizations (non-ACTP)")
        PutRow GeneralSheet, RowIndex + 3, Array("CSR_SEC_CTP", "*", 1, "Article 325ax(2), Table 1: CSR securitizations (ACTP)")
        PutRow GeneralSheet, RowIndex + 4, Array("EQ", "*", 0.7778, "Article 325ax(2): large cap and indices (buckets 1-8, 12, 13)")
        PutRow GeneralSheet, RowIndex + 5, Array("EQ", 9, 1, "Article 325ax(2): small cap and other sector")
        PutRow GeneralSheet, RowIndex + 6, Array("EQ", 10, 1, "Article 325ax(2): small cap and other sector")
        PutRow GeneralSheet, RowIndex + 7, Array("EQ", 11, 1, "Article 325ax(2): small cap and other sector")
        PutRow GeneralSheet, RowIndex + 8, Array("COM", "*", 1, "Article 325ax(2), Table 1")
        PutRow GeneralSheet, RowIndex + 9, Array("FX", "*", 1, "Article 325ax(2), Table 1")
        FormatParamRows GeneralSheet, RowIndex, RowIndex + 9, 4, 3, 3, "3"

'-------------------------------------------------------------------------------
' VERTICES
'-------------------------------------------------------------------------------
    'Write the regulatory vertices
        RowIndex = PutTable(GeneralSheet, RowIndex + 10, "VERTICES", "Regulatory vertices (years)", Array("Code", "Value", "Reference"))
        PutRow GeneralSheet, RowIndex, Array("GIRR_TENORS", "0.25,0.5,1,2,3,5,10,15,20,30", "Article 325l(1)")
        PutRow GeneralSheet, RowIndex + 1, Array("CSR_TENORS", "0.5,1,3,5,10", "Articles 325m(1), 325n(5)(a)")
        PutRow GeneralSheet, RowIndex + 2, Array("COM_TENORS", "0.25,0.5,1,2,3,5,10,15,20,30", "Article 325p(2)")
        PutRow GeneralSheet, RowIndex + 3, Array("VEGA_MATURITIES", "0.5,1,3,5,10", "Articles 325l(7), 325m(2), 325o(3), 325p(3), 325q(2)")
        FormatParamRows GeneralSheet, RowIndex, RowIndex + 3, 3, 2, 2, "", True

'-------------------------------------------------------------------------------
' AGGREGATION
'-------------------------------------------------------------------------------
    'Write the multiplier of the sensitivities-based method
        RowIndex = PutTable(GeneralSheet, RowIndex + 5, "AGGREGATION", "Aggregation", Array("Code", "Value", "Reference"))
        PutRow GeneralSheet, RowIndex, Array("SBM_MULTIPLIER", 0.9, "Article 495s(1) of Delegated Regulation (EU) 2026/1221: 0.9 until 2029-12-31, then 1")
        FormatParamRows GeneralSheet, RowIndex, RowIndex, 3, 2, 2, "", True

'-------------------------------------------------------------------------------
' CURRENCIES
'-------------------------------------------------------------------------------
    'Define the currencies with their names, in code order
        Entries = "AED:UAE Dirham;AFN:Afghani;ALL:Lek;AMD:Armenian Dram;AOA:Kwanza;ARS:Argentine Peso"
        Entries = Entries & ";AUD:Australian Dollar;AWG:Aruban Florin;AZN:Azerbaijan Manat;BAM:Convertible Mark"
        Entries = Entries & ";BBD:Barbados Dollar;BDT:Taka"
        Entries = Entries & ";BGN:Bulgarian Lev (withdrawn, named by Annex II of Delegated Regulation (EU) 2022/2058)"
        Entries = Entries & ";BHD:Bahraini Dinar;BIF:Burundi Franc;BMD:Bermudian Dollar;BND:Brunei Dollar;BOB:Boliviano"
        Entries = Entries & ";BRL:Brazilian Real;BSD:Bahamian Dollar;BTN:Ngultrum;BWP:Pula;BYN:Belarusian Ruble;BZD:Belize Dollar"
        Entries = Entries & ";CAD:Canadian Dollar;CDF:Congolese Franc;CHF:Swiss Franc;CLP:Chilean Peso;CNY:Yuan Renminbi"
        Entries = Entries & ";COP:Colombian Peso;CRC:Costa Rican Colon;CUP:Cuban Peso;CVE:Cabo Verde Escudo;CZK:Czech Koruna"
        Entries = Entries & ";DJF:Djibouti Franc;DKK:Danish Krone;DOP:Dominican Peso;DZD:Algerian Dinar;EGP:Egyptian Pound"
        Entries = Entries & ";ERN:Nakfa;ETB:Ethiopian Birr;EUR:Euro;FJD:Fiji Dollar;FKP:Falkland Islands Pound;GBP:Pound Sterling"
        Entries = Entries & ";GEL:Lari;GHS:Ghana Cedi;GIP:Gibraltar Pound;GMD:Dalasi;GNF:Guinean Franc;GTQ:Quetzal"
        Entries = Entries & ";GYD:Guyana Dollar;HKD:Hong Kong Dollar;HNL:Lempira"
        Entries = Entries & ";HRK:Kuna (withdrawn, named by Annex II of Delegated Regulation (EU) 2022/2058);HTG:Gourde;HUF:Forint"
        Entries = Entries & ";IDR:Rupiah;ILS:New Israeli Sheqel;INR:Indian Rupee;IQD:Iraqi Dinar;IRR:Iranian Rial"
        Entries = Entries & ";ISK:Iceland Krona;JMD:Jamaican Dollar;JOD:Jordanian Dinar;JPY:Yen;KES:Kenyan Shilling;KGS:Som"
        Entries = Entries & ";KHR:Riel;KMF:Comorian Franc;KPW:North Korean Won;KRW:Won;KWD:Kuwaiti Dinar;KYD:Cayman Islands Dollar"
        Entries = Entries & ";KZT:Tenge;LAK:Lao Kip;LBP:Lebanese Pound;LKR:Sri Lanka Rupee;LRD:Liberian Dollar;LSL:Loti"
        Entries = Entries & ";LYD:Libyan Dinar;MAD:Moroccan Dirham;MDL:Moldovan Leu;MGA:Malagasy Ariary;MKD:Denar;MMK:Kyat"
        Entries = Entries & ";MNT:Tugrik;MOP:Pataca;MRU:Ouguiya;MUR:Mauritius Rupee;MVR:Rufiyaa;MWK:Malawi Kwacha;MXN:Mexican Peso"
        Entries = Entries & ";MYR:Malaysian Ringgit;MZN:Mozambique Metical;NAD:Namibia Dollar;NGN:Naira;NIO:Cordoba Oro"
        Entries = Entries & ";NOK:Norwegian Krone;NPR:Nepalese Rupee;NZD:New Zealand Dollar;OMR:Rial Omani;PAB:Balboa;PEN:Sol"
        Entries = Entries & ";PGK:Kina;PHP:Philippine Peso;PKR:Pakistan Rupee;PLN:Zloty;PYG:Guarani;QAR:Qatari Rial"
        Entries = Entries & ";RON:Romanian Leu;RSD:Serbian Dinar;RUB:Russian Ruble;RWF:Rwanda Franc;SAR:Saudi Riyal"
        Entries = Entries & ";SBD:Solomon Islands Dollar;SCR:Seychelles Rupee;SDG:Sudanese Pound;SEK:Swedish Krona"
        Entries = Entries & ";SGD:Singapore Dollar;SHP:Saint Helena Pound;SLE:Leone;SOS:Somali Shilling;SRD:Surinam Dollar"
        Entries = Entries & ";SSP:South Sudanese Pound;STN:Dobra;SVC:El Salvador Colon;SYP:Syrian Pound;SZL:Lilangeni;THB:Baht"
        Entries = Entries & ";TJS:Somoni;TMT:Turkmenistan New Manat;TND:Tunisian Dinar;TOP:Pa'anga;TRY:Turkish Lira"
        Entries = Entries & ";TTD:Trinidad and Tobago Dollar;TWD:New Taiwan Dollar;TZS:Tanzanian Shilling;UAH:Hryvnia"
        Entries = Entries & ";UGX:Uganda Shilling;USD:US Dollar;UYU:Peso Uruguayo;UZS:Uzbekistan Sum;VED:Bolivar Soberano"
        Entries = Entries & ";VES:Bolivar Soberano;VND:Dong;VUV:Vatu;WST:Tala;XAF:CFA Franc BEAC;XCD:East Caribbean Dollar"
        Entries = Entries & ";XCG:Caribbean Guilder;XOF:CFA Franc BCEAO;XPF:CFP Franc;YER:Yemeni Rial;ZAR:Rand;ZMW:Zambian Kwacha"
        Entries = Entries & ";ZWG:Zimbabwe Gold"
    'Write one row per currency
        Currencies = Split(Entries, ";")
        RowIndex = PutTable(GeneralSheet, RowIndex + 2, "CURRENCIES", "Currencies a GIRR or FX bucket may name (ISO 4217, list of 2026-09-17; add another code as a row)", Array("Currency", "Name"))
        For Index = 0 To UBound(Currencies)
            Parts = Split(Currencies(Index), ":")
            TableCell(GeneralSheet, RowIndex + Index, 1).Value = Parts(0)
            TableCell(GeneralSheet, RowIndex + Index, 2).Value = Parts(1)
        Next Index
        FormatParamRows GeneralSheet, RowIndex, RowIndex + UBound(Currencies), 2, 1, 2, ""

'-------------------------------------------------------------------------------
' CURRENCY MAP
'-------------------------------------------------------------------------------
    'Write the codes of the bank's systems that stand for a currency or belong to a commodity bucket
        RowIndex = PutTable(GeneralSheet, RowIndex + UBound(Currencies) + 2, "CURRENCY_MAP", _
            "Codes a GIRR or FX bucket may name in place of a currency: a currency or a commodity bucket, never both", _
            Array("Source code", "Regulatory currency", "Commodity bucket", "Treatment"))
        PutRow GeneralSheet, RowIndex, Array("CNH", "CNY", Empty, "Offshore renminbi: one risk factor with CNY (CRR Article 325q(4))")
        PutRow GeneralSheet, RowIndex + 1, Array("XAU", Empty, 7, "Gold: commodity bucket 7 (CRR Article 325as, Table 9)")
        PutRow GeneralSheet, RowIndex + 2, Array("XAG", Empty, 7, "Silver: commodity bucket 7")
        PutRow GeneralSheet, RowIndex + 3, Array("XPT", Empty, 7, "Platinum: commodity bucket 7")
        PutRow GeneralSheet, RowIndex + 4, Array("XPD", Empty, 7, "Palladium: commodity bucket 7")
        FormatParamRows GeneralSheet, RowIndex, RowIndex + 4, 4, 1, 4, ""
    'Release the sheet
        Set GeneralSheet = Nothing

End Sub

Private Sub WriteParamGirr()

'
'-------------------------------------------------------------------------------
'                           WRITE THE GIRR PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_GIRR sheet: delta risk weights by tenor, correlations and other risk
'   weights, the currencies whose weights are divided by sqrt(2), the admitted
'   cross-currency bases and the currency pairs with a gamma of their own.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes five tagged tables:
'     - GIRR_RW: the delta risk weights for the ten tenors (CRR Article 325ae(1), Table 3)
'     - GIRR_PARAMS: THETA, the correlation floor, the correlations, the inflation and
'       cross-currency risk weights, GAMMA, the divisor sqrt(2) shown to four decimals
'       (#206) and the granularity of the inflation risk factor (Article 325l(5))
'     - GIRR_SPECIFIED_CCY: the seven most liquid currencies (Article 325ae(3); Delegated
'       Regulation (EU) 2022/2058, Annex I) and the ERM II currencies, which Article
'       325bd(5a) puts in the same sub-category (#685)
'     - GIRR_XCCY_BASES: the two admitted cross-currency bases (Article 325l(6))
'     - GIRR_GAMMA_PAIRS: the gamma between the euro and each ERM II currency with a band
'       narrower than the standard one (Article 325ag(2)), with the date of the reading
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows; TableCell (CORE_Sheet).
'
' NOTES
'   The ERM II currencies are in GIRR_SPECIFIED_CCY and GIRR_GAMMA_PAIRS here and in
'   FX_RW_PAIRS on P_FX: on December 12, 2026 the Danish krone, with the band +/-2.25%
'   (decision O8).
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WriteParamGirr"

    Dim GirrSheet               As Object       'P_GIRR sheet
    Dim RowIndex                As Long         'Row being written
    Dim Index                   As Long         'Loop counter
    Dim Tenors                  As Variant      'Tenors in years
    Dim RiskWeights             As Variant      'Delta risk weight of each tenor
    Dim Currencies              As Variant      'Specified currencies

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set GirrSheet = ParamSheet(SH_P_GIRR, "General interest rate risk: delta risk weights, correlations and currency lists.", 7)
        SetWidths GirrSheet, Array(22, 12, 26, 12)

'-------------------------------------------------------------------------------
' GIRR_RW
'-------------------------------------------------------------------------------
    'Define the tenors and their risk weights
        Tenors = Array(0.25, 0.5, 1, 2, 3, 5, 10, 15, 20, 30)
        RiskWeights = Array(0.017, 0.017, 0.016, 0.013, 0.012, 0.011, 0.011, 0.011, 0.011, 0.011)
    'Write the delta risk weights by tenor
        RowIndex = PutTable(GirrSheet, LAYOUT_HEADER_ROW, "GIRR_RW", "Delta risk weights by tenor (CRR Article 325ae(1), Table 3)", Array("Tenor", "RW"))
        For Index = 0 To 9
            PutRow GirrSheet, RowIndex + Index, Array(Tenors(Index), RiskWeights(Index))
        Next Index
        FormatParamRows GirrSheet, RowIndex, RowIndex + 9, 2, 2, 2, "2"

'-------------------------------------------------------------------------------
' GIRR_PARAMS
'-------------------------------------------------------------------------------
    'Write the correlations and the other risk weights
        RowIndex = PutTable(GirrSheet, RowIndex + 11, "GIRR_PARAMS", "Correlations and other risk weights", Array("Code", "Value", "Reference"))
        PutRow GirrSheet, RowIndex, Array("THETA", 0.03, "Article 325af(2)")
        PutRow GirrSheet, RowIndex + 1, Array("RHO_FLOOR", 0.4, "Article 325af(2)")
        PutRow GirrSheet, RowIndex + 2, Array("RHO_DIFF_CURVE", 0.999, "Article 325af(1), (3); also two inflation curves when INFLATION_RISK_FACTOR is CURVE")
        PutRow GirrSheet, RowIndex + 3, Array("RHO_INFLATION", 0.4, "Article 325af(4)")
        PutRow GirrSheet, RowIndex + 4, Array("RHO_XCCY", 0, "Article 325af(5)")
        PutRow GirrSheet, RowIndex + 5, Array("RW_INFLATION", 0.016, "Article 325ae(2)")
        PutRow GirrSheet, RowIndex + 6, Array("RW_XCCY", 0.016, "Article 325ae(2)")
        PutRow GirrSheet, RowIndex + 7, Array("GAMMA", 0.5, "Article 325ag(1)")
        PutRow GirrSheet, RowIndex + 8, Array("SPECIFIED_DIVISOR", Sqr(2), "Article 325ae(3)")
        PutRow GirrSheet, RowIndex + 9, Array("INFLATION_RISK_FACTOR", "CURRENCY", "Article 325l(5): CURRENCY, one risk factor per currency; CURVE, one per inflation curve")
        FormatParamRows GirrSheet, RowIndex, RowIndex + 9, 3, 2, 2, "KEY", True
        TableCell(GirrSheet, RowIndex + 8, 2).NumberFormat = "0.0000"  'sqrt(2), shown to four decimals (#206)

'-------------------------------------------------------------------------------
' GIRR_SPECIFIED_CCY
'-------------------------------------------------------------------------------
    'Write the most liquid currencies in the order of the annex, then the ERM II currencies
        Currencies = Array("EUR", "USD", "GBP", "JPY", "AUD", "SEK", "CAD", "DKK")
        RowIndex = PutTable(GirrSheet, RowIndex + 11, "GIRR_SPECIFIED_CCY", "Most liquid currencies and ERM II currencies (Article 325ae(3); Delegated Regulation (EU) 2022/2058, Annex I; Article 325bd(5a))", Array("Currency"))
        For Index = 0 To UBound(Currencies)
            TableCell(GirrSheet, RowIndex + Index, 1).Value = Currencies(Index)
        Next Index
        FormatParamRows GirrSheet, RowIndex, RowIndex + UBound(Currencies), 1, 1, 1, ""

'-------------------------------------------------------------------------------
' GIRR_XCCY_BASES
'-------------------------------------------------------------------------------
    'Write the currencies a cross-currency basis may be over
        Currencies = Array("EUR", "USD")
        RowIndex = PutTable(GirrSheet, RowIndex + 8, "GIRR_XCCY_BASES", "Cross-currency basis: admitted bases; without rows, every basis (Article 325l(6))", Array("Currency"))
        For Index = 0 To UBound(Currencies)
            TableCell(GirrSheet, RowIndex + Index, 1).Value = Currencies(Index)
        Next Index
        FormatParamRows GirrSheet, RowIndex, RowIndex + UBound(Currencies), 1, 1, 1, ""

'-------------------------------------------------------------------------------
' GIRR_GAMMA_PAIRS
'-------------------------------------------------------------------------------
    'Write the currency pairs with a gamma of their own: the euro and each ERM II currency with a narrower band
        RowIndex = PutTable(GirrSheet, RowIndex + 3, "GIRR_GAMMA_PAIRS", "Gamma of specific currency pairs, in place of GAMMA (Article 325ag(2))", _
            Array("CurrencyA", "CurrencyB", "Gamma", "AsOf", "Reference"))
        PutRow GirrSheet, RowIndex, Array("EUR", "DKK", 0.8, "2026-12-12", "Article 325ag(2): ERM II currency, band +/-2.25% (Article 325av(3))")
        FormatParamRows GirrSheet, RowIndex, RowIndex, 5, 1, 5, "3"
    'Release the object reference
        Set GirrSheet = Nothing

End Sub

Private Sub WriteParamCsr()

'
'-------------------------------------------------------------------------------
'                           WRITE THE CSR PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_CSR sheet: the buckets with their delta risk weights, the correlations, the
'   sector correlation matrix and the rating factor matrix.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes four tagged tables:
'     - CSR_BUCKETS: the 20 buckets of CRR Article 325ah, Table 4, with description, rating
'       group, sector group, type and risk weight; bucket 10 has one row per credit
'       quality step, 10A and 10B, because its risk weight depends on the step
'     - CSR_PARAMS: the name, tenor and basis correlations (Article 325ai)
'     - CSR_GAMMA_SECTOR: the cross-bucket sector correlation of the sector groups (Article
'       325aj, Table 5), symmetric
'     - CSR_GAMMA_RATING: the cross-bucket rating factor of the rating groups (Article
'       325aj, points (a) to (d)), symmetric
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows, WrapColumn; TableCell
'   (CORE_Sheet).
'
' NOTES
'   The bucket description column is wrapped, with the row height set for its lines.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WriteParamCsr"

    Dim CsrSheet                As Object       'P_CSR sheet
    Dim RowIndex                As Long         'Row being written
    Dim RowOffset               As Long         'Matrix row being written
    Dim ColumnOffset            As Long         'Matrix column being written
    Dim SectorGroups            As Variant      'Sector group of each matrix row and column
    Dim SectorMatrix            As Variant      'Sector correlations
    Dim RatingGroups            As Variant      'Rating group of each matrix row and column
    Dim RatingMatrix            As Variant      'Rating factors
    Dim Headers                 As Variant      'Captions of the matrix table

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set CsrSheet = ParamSheet(SH_P_CSR, "Credit spread risk, non-securitization: buckets, risk weights and correlations.", 15)
        SetWidths CsrSheet, Array(22, 40, 12, 15, 9, 9, 9, 9, 9, 9, 9, 9)

'-------------------------------------------------------------------------------
' CSR_BUCKETS
'-------------------------------------------------------------------------------
    'Write the buckets and their delta risk weights
        RowIndex = PutTable(CsrSheet, LAYOUT_HEADER_ROW, "CSR_BUCKETS", "Buckets and delta risk weights (CRR Article 325ah, Table 4)", _
            Array("Bucket", "Description", "RatingGroup", "SectorGroup", "Type", "RW"))
        PutRow CsrSheet, RowIndex, Array(1, "Central governments incl. central banks of Member States, any credit quality", "ANY", 1, "NAME", 0.005)
        PutRow CsrSheet, RowIndex + 1, Array(2, "Central governments incl. central banks of third countries, multilateral development banks, international organisations (Article 117(2), Article 118)", "CQS1_3", 1, "NAME", 0.005)
        PutRow CsrSheet, RowIndex + 2, Array(3, "Regional or local authorities, public sector entities", "CQS1_3", 3, "NAME", 0.01)
        PutRow CsrSheet, RowIndex + 3, Array(4, "Financial sector entities incl. government-established credit institutions and promotional lenders", "CQS1_3", 4, "NAME", 0.05)
        PutRow CsrSheet, RowIndex + 4, Array(5, "Basic materials, energy, industrials, agriculture, manufacturing, mining and quarrying", "CQS1_3", 5, "NAME", 0.03)
        PutRow CsrSheet, RowIndex + 5, Array(6, "Consumer goods and services, transportation and storage, administrative and support service activities", "CQS1_3", 6, "NAME", 0.03)
        PutRow CsrSheet, RowIndex + 6, Array(7, "Technology, telecommunications", "CQS1_3", 7, "NAME", 0.02)
        PutRow CsrSheet, RowIndex + 7, Array(8, "Health care, utilities, professional and technical activities", "CQS1_3", 8, "NAME", 0.015)
        PutRow CsrSheet, RowIndex + 8, Array(9, "Covered bonds issued by credit institutions established in Member States", "CQS1_3", 9, "NAME", 0.01)
        PutRow CsrSheet, RowIndex + 9, Array("10A", "Covered bonds issued by credit institutions in third countries, credit quality step 1", "CQS1_3", 9, "NAME", 0.015)
        PutRow CsrSheet, RowIndex + 10, Array("10B", "Covered bonds issued by credit institutions in third countries, credit quality steps 2 to 3", "CQS1_3", 9, "NAME", 0.025)
        PutRow CsrSheet, RowIndex + 11, Array(11, "Central governments incl. central banks of third countries, multilateral development banks, international organisations (Article 117(2), Article 118); unrated", "CQS4_6", 1, "NAME", 0.02)
        PutRow CsrSheet, RowIndex + 12, Array(12, "Regional or local authorities, public sector entities", "CQS4_6", 3, "NAME", 0.04)
        PutRow CsrSheet, RowIndex + 13, Array(13, "Financial sector entities incl. government-established credit institutions and promotional lenders, covered bonds", "CQS4_6", 4, "NAME", 0.12)
        PutRow CsrSheet, RowIndex + 14, Array(14, "Basic materials, energy, industrials, agriculture, manufacturing, mining and quarrying", "CQS4_6", 5, "NAME", 0.07)
        PutRow CsrSheet, RowIndex + 15, Array(15, "Consumer goods and services, transportation and storage, administrative and support service activities", "CQS4_6", 6, "NAME", 0.085)
        PutRow CsrSheet, RowIndex + 16, Array(16, "Technology, telecommunications", "CQS4_6", 7, "NAME", 0.055)
        PutRow CsrSheet, RowIndex + 17, Array(17, "Health care, utilities, professional and technical activities", "CQS4_6", 8, "NAME", 0.05)
        PutRow CsrSheet, RowIndex + 18, Array(18, "Other sector", "OTHER", 18, "OTHER", 0.12)
        PutRow CsrSheet, RowIndex + 19, Array(19, "Listed credit indices, majority of constituents investment grade", "IDX_IG", 19, "INDEX", 0.015)
        PutRow CsrSheet, RowIndex + 20, Array(20, "Listed credit indices, majority of constituents non-investment grade or unrated", "IDX_HY", 20, "INDEX", 0.05)
    'Format the rows as percentages where they are rates and wrap the descriptions
        FormatParamRows CsrSheet, RowIndex, RowIndex + 20, 6, 6, 6, "6"
        WrapColumn CsrSheet, RowIndex, RowIndex + 20, 2

'-------------------------------------------------------------------------------
' CSR_PARAMS
'-------------------------------------------------------------------------------
    'Write the correlations
        RowIndex = PutTable(CsrSheet, RowIndex + 22, "CSR_PARAMS", "Correlations", Array("Code", "Value", "Reference"))
        PutRow CsrSheet, RowIndex, Array("RHO_NAME", 0.35, "Article 325ai(1): buckets 1-18")
        PutRow CsrSheet, RowIndex + 1, Array("RHO_NAME_INDEX", 0.8, "Article 325ai(1): index buckets 19-20")
        PutRow CsrSheet, RowIndex + 2, Array("RHO_TENOR", 0.65, "Article 325ai(1)")
        PutRow CsrSheet, RowIndex + 3, Array("RHO_BASIS", 0.999, "Article 325ai(1): bond vs CDS curve")
        FormatParamRows CsrSheet, RowIndex, RowIndex + 3, 3, 2, 2, "KEY", True

'-------------------------------------------------------------------------------
' CSR_GAMMA_SECTOR
'-------------------------------------------------------------------------------
    'Define the sector correlation of the cross-bucket correlation (Article 325aj, Table 5), symmetric;
    'each sector group is named by its lowest bucket
        SectorGroups = Array(1, 3, 4, 5, 6, 7, 8, 9, 18, 19, 20)
        SectorMatrix = Array( _
            Array(1, 0.75, 0.1, 0.2, 0.25, 0.2, 0.15, 0.1, 0, 0.45, 0.45), _
            Array(0.75, 1, 0.05, 0.15, 0.2, 0.15, 0.1, 0.1, 0, 0.45, 0.45), _
            Array(0.1, 0.05, 1, 0.05, 0.15, 0.2, 0.05, 0.2, 0, 0.45, 0.45), _
            Array(0.2, 0.15, 0.05, 1, 0.2, 0.25, 0.05, 0.05, 0, 0.45, 0.45), _
            Array(0.25, 0.2, 0.15, 0.2, 1, 0.25, 0.05, 0.15, 0, 0.45, 0.45), _
            Array(0.2, 0.15, 0.2, 0.25, 0.25, 1, 0.05, 0.2, 0, 0.45, 0.45), _
            Array(0.15, 0.1, 0.05, 0.05, 0.05, 0.05, 1, 0.05, 0, 0.45, 0.45), _
            Array(0.1, 0.1, 0.2, 0.05, 0.15, 0.2, 0.05, 1, 0, 0.45, 0.45), _
            Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0), _
            Array(0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0, 1, 0.75), _
            Array(0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45, 0, 0.75, 1))
        Headers = Array("Group", 1, 3, 4, 5, 6, 7, 8, 9, 18, 19, 20)
    'Write the matrix table with its header
        RowIndex = PutTable(CsrSheet, RowIndex + 5, "CSR_GAMMA_SECTOR", "Cross-bucket sector correlation (Article 325aj, Table 5)", Headers)
        For RowOffset = 0 To 10
            TableCell(CsrSheet, RowIndex + RowOffset, 1).Value = SectorGroups(RowOffset)
            For ColumnOffset = 0 To 10
                TableCell(CsrSheet, RowIndex + RowOffset, _
                    ColumnOffset + 2).Value = SectorMatrix(RowOffset)(ColumnOffset)
            Next ColumnOffset
        Next RowOffset
    'Format the rows as percentages
        FormatParamRows CsrSheet, RowIndex, RowIndex + 10, 12, 2, 12, "2,3,4,5,6,7,8,9,10,11,12"

'-------------------------------------------------------------------------------
' CSR_GAMMA_RATING
'-------------------------------------------------------------------------------
    'Define the rating factor of the cross-bucket correlation (Article 325aj, points (a) to (d)),
    'symmetric: 50% between rating groups of different credit quality, 1 with the other sector.
    'Bucket 1 (ANY) counts as steps 1 to 3 against a named bucket and as neither category
    'against an index bucket (decision O3 of docs/crr3-differences.md)
        RatingGroups = Array("ANY", "CQS1_3", "CQS4_6", "OTHER", "IDX_IG", "IDX_HY")
        RatingMatrix = Array( _
            Array(1, 1, 0.5, 1, 0.5, 0.5), _
            Array(1, 1, 0.5, 1, 1, 0.5), _
            Array(0.5, 0.5, 1, 1, 0.5, 1), _
            Array(1, 1, 1, 1, 1, 1), _
            Array(0.5, 1, 0.5, 1, 1, 0.5), _
            Array(0.5, 0.5, 1, 1, 0.5, 1))
        Headers = Array("Group", "ANY", "CQS1_3", "CQS4_6", "OTHER", "IDX_IG", "IDX_HY")
    'Write the matrix table with its header
        RowIndex = PutTable(CsrSheet, RowIndex + 12, "CSR_GAMMA_RATING", "Cross-bucket rating factor (Article 325aj)", Headers)
        For RowOffset = 0 To 5
            TableCell(CsrSheet, RowIndex + RowOffset, 1).Value = RatingGroups(RowOffset)
            For ColumnOffset = 0 To 5
                TableCell(CsrSheet, RowIndex + RowOffset, _
                    ColumnOffset + 2).Value = RatingMatrix(RowOffset)(ColumnOffset)
            Next ColumnOffset
        Next RowOffset
    'Format the rows as percentages
        FormatParamRows CsrSheet, RowIndex, RowIndex + 5, 7, 2, 7, "2,3,4,5,6,7"
    'Release the object reference
        Set CsrSheet = Nothing

End Sub

Private Sub WriteParamCsrSec()

'
'-------------------------------------------------------------------------------
'                    WRITE THE CSR SECURITIZATION PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_CSR_SEC sheet: the buckets of securitization positions not included in
'   the ACTP and of those included in it, with their delta risk weights, and their
'   correlations.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes five tagged tables:
'     - CSR_SEC_NCTP_BUCKETS: the 25 buckets of CRR Article 325am(1), Table 7, with credit
'       quality, sector, type and risk weight; the risk weight is the same for every
'       tenor; bucket 25, other sector, has the type OTHER
'     - CSR_SEC_NCTP_PARAMS: the tranche, tenor and basis correlations (Article
'       325an(1)), the gamma across buckets (Article 325ao(1)) and OTHER_ADDED, TRUE: the
'       requirement of bucket 25 is added outside the square root (Article 325ao(2))
'     - CSR_SEC_CTP_BUCKETS: the 18 buckets of Article 325ak, Table 6, with rating group,
'       sector group (a group of CSR_GAMMA_SECTOR on P_CSR), type and risk weight; bucket
'       18, other sector, has the type OTHER
'     - CSR_SEC_CTP_PARAMS: the name, tenor and basis correlations (Article 325al(1))
'     - CSR_SEC_CTP_GAMMA_RATING: the rating factor across buckets (Articles 325al(2) and
'       325aj): 50% between the two credit quality categories of Table 6
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, TableCell, FormatParamRows, WrapColumn.
'
' NOTES
'   The credit quality of a non-ACTP tranche is the category it would have under SEC-ERBA
'   (Article 325am(3)). The ACTP buckets follow Table 6, not those of the
'   non-securitizations that Article 325n(2) names; docs/crr3-differences.md records the
'   reading.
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
    Const PROC_NAME             As String = "M_Setup.WriteParamCsrSec"

    Dim SecSheet                As Object       'P_CSR_SEC sheet
    Dim RowIndex                As Long         'Row being written
    Dim Sectors                 As Variant      'Sector of each of the eight sector buckets
    Dim Qualities               As Variant      'Credit quality of each group of eight buckets
    Dim Weights                 As Variant      'Risk weight of each of the 24 sector buckets
    Dim BucketIndex             As Long         'Bucket being written, 1 to 24
    Dim RowOffset               As Long         'Matrix row being written
    Dim ColumnOffset            As Long         'Matrix column being written
    Dim RatingGroups            As Variant      'Rating group of each matrix row and column
    Dim RatingMatrix            As Variant      'Rating factors
    Dim Headers                 As Variant      'Captions of the matrix table

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set SecSheet = ParamSheet(SH_P_CSR_SEC, "Credit spread risk, securitization not included and included in the ACTP: buckets, risk weights and correlations.", 7)
        SetWidths SecSheet, Array(22, 34, 22, 12, 9, 9)

'-------------------------------------------------------------------------------
' CSR_SEC_NCTP_BUCKETS
'-------------------------------------------------------------------------------
    'Define Table 7: three credit quality groups of eight sectors, then the other sector
        Sectors = Array("RMBS - Prime", "RMBS - Mid-Prime", "RMBS - Sub-Prime", "CMBS", _
            "ABS - Student loans", "ABS - Credit cards", "ABS - Auto", "CLO non-ACTP")
        Qualities = Array("Senior, CQS 1-10", "Non-senior, CQS 1-10", "CQS 11-17 and unrated")
        Weights = Array(0.009, 0.015, 0.02, 0.02, 0.008, 0.012, 0.012, 0.014, _
            0.01125, 0.01875, 0.025, 0.025, 0.01, 0.015, 0.015, 0.0175, _
            0.01575, 0.02625, 0.035, 0.035, 0.014, 0.021, 0.021, 0.0245)
    'Write the buckets and their delta risk weights
        RowIndex = PutTable(SecSheet, LAYOUT_HEADER_ROW, "CSR_SEC_NCTP_BUCKETS", _
            "Buckets and delta risk weights, non-ACTP (CRR Article 325am, Table 7)", _
            Array("Bucket", "CreditQuality", "Sector", "Type", "RW"))
        For BucketIndex = 1 To 24
            PutRow SecSheet, RowIndex + BucketIndex - 1, Array(BucketIndex, Qualities((BucketIndex - 1) \ 8), _
                Sectors((BucketIndex - 1) Mod 8), "TRANCHE", Weights(BucketIndex - 1))
        Next BucketIndex
        PutRow SecSheet, RowIndex + 24, Array(25, "Any", "Other sector", "OTHER", 0.035)
    'Format the rows as percentages where they are rates
        FormatParamRows SecSheet, RowIndex, RowIndex + 24, 5, 5, 5, "5"

'-------------------------------------------------------------------------------
' CSR_SEC_NCTP_PARAMS
'-------------------------------------------------------------------------------
    'Write the correlations and the aggregation of bucket 25
        RowIndex = PutTable(SecSheet, RowIndex + 26, "CSR_SEC_NCTP_PARAMS", "Correlations, non-ACTP", Array("Code", "Value", "Reference"))
        PutRow SecSheet, RowIndex, Array("RHO_TRANCHE", 0.4, "Article 325an(1): different tranches")
        PutRow SecSheet, RowIndex + 1, Array("RHO_TENOR", 0.8, "Article 325an(1): different vertices")
        PutRow SecSheet, RowIndex + 2, Array("RHO_BASIS", 0.999, "Article 325an(1): different curves")
        PutRow SecSheet, RowIndex + 3, Array("GAMMA", 0, "Article 325ao(1): across buckets")
        PutRow SecSheet, RowIndex + 4, Array("OTHER_ADDED", True, "Article 325ao(2): TRUE adds bucket 25 outside the square root")
        FormatParamRows SecSheet, RowIndex, RowIndex + 4, 3, 2, 2, "KEY", True

'-------------------------------------------------------------------------------
' CSR_SEC_CTP_BUCKETS
'-------------------------------------------------------------------------------
    'Write the ACTP buckets and their delta risk weights (Table 6); the sector groups are those of
    'CSR_GAMMA_SECTOR (P_CSR)
        RowIndex = PutTable(SecSheet, RowIndex + 6, "CSR_SEC_CTP_BUCKETS", _
            "Buckets and delta risk weights, ACTP (CRR Article 325ak, Table 6)", _
            Array("Bucket", "Description", "RatingGroup", "SectorGroup", "Type", "RW"))
        PutRow SecSheet, RowIndex, Array(1, "Central governments incl. central banks of Member States, any credit quality", "ANY", 1, "NAME", 0.04)
        PutRow SecSheet, RowIndex + 1, Array(2, "Central governments incl. central banks of third countries, multilateral development banks, international organisations (Article 117(2), Article 118)", "CQS1_10", 1, "NAME", 0.04)
        PutRow SecSheet, RowIndex + 2, Array(3, "Regional or local authorities, public sector entities", "CQS1_10", 3, "NAME", 0.04)
        PutRow SecSheet, RowIndex + 3, Array(4, "Financial sector entities incl. government-established credit institutions and promotional lenders", "CQS1_10", 4, "NAME", 0.08)
        PutRow SecSheet, RowIndex + 4, Array(5, "Basic materials, energy, industrials, agriculture, manufacturing, mining and quarrying", "CQS1_10", 5, "NAME", 0.05)
        PutRow SecSheet, RowIndex + 5, Array(6, "Consumer goods and services, transportation and storage, administrative and support service activities", "CQS1_10", 6, "NAME", 0.04)
        PutRow SecSheet, RowIndex + 6, Array(7, "Technology, telecommunications", "CQS1_10", 7, "NAME", 0.03)
        PutRow SecSheet, RowIndex + 7, Array(8, "Health care, utilities, professional and technical activities", "CQS1_10", 8, "NAME", 0.02)
        PutRow SecSheet, RowIndex + 8, Array(9, "Covered bonds issued by credit institutions established in Member States", "CQS1_10", 9, "NAME", 0.03)
        PutRow SecSheet, RowIndex + 9, Array(10, "Covered bonds issued by credit institutions in third countries", "CQS1_10", 9, "NAME", 0.06)
        PutRow SecSheet, RowIndex + 10, Array(11, "Central governments incl. central banks of third countries, multilateral development banks, international organisations (Article 117(2), Article 118)", "CQS11_17", 1, "NAME", 0.13)
        PutRow SecSheet, RowIndex + 11, Array(12, "Regional or local authorities, public sector entities", "CQS11_17", 3, "NAME", 0.13)
        PutRow SecSheet, RowIndex + 12, Array(13, "Financial sector entities incl. government-established credit institutions and promotional lenders, covered bonds", "CQS11_17", 4, "NAME", 0.16)
        PutRow SecSheet, RowIndex + 13, Array(14, "Basic materials, energy, industrials, agriculture, manufacturing, mining and quarrying", "CQS11_17", 5, "NAME", 0.1)
        PutRow SecSheet, RowIndex + 14, Array(15, "Consumer goods and services, transportation and storage, administrative and support service activities", "CQS11_17", 6, "NAME", 0.12)
        PutRow SecSheet, RowIndex + 15, Array(16, "Technology, telecommunications", "CQS11_17", 7, "NAME", 0.12)
        PutRow SecSheet, RowIndex + 16, Array(17, "Health care, utilities, professional and technical activities", "CQS11_17", 8, "NAME", 0.12)
        PutRow SecSheet, RowIndex + 17, Array(18, "Other sector", "OTHER", 18, "OTHER", 0.13)
    'Format the rows as percentages where they are rates and wrap the descriptions
        FormatParamRows SecSheet, RowIndex, RowIndex + 17, 6, 6, 6, "6"
        WrapColumn SecSheet, RowIndex, RowIndex + 17, 2

'-------------------------------------------------------------------------------
' CSR_SEC_CTP_PARAMS
'-------------------------------------------------------------------------------
    'Write the ACTP correlations: those of Article 325ai, with a basis correlation of its own
        RowIndex = PutTable(SecSheet, RowIndex + 19, "CSR_SEC_CTP_PARAMS", "Correlations, ACTP", Array("Code", "Value", "Reference"))
        PutRow SecSheet, RowIndex, Array("RHO_NAME", 0.35, "Article 325al(1), Article 325ai(1): different names")
        PutRow SecSheet, RowIndex + 1, Array("RHO_TENOR", 0.65, "Article 325al(1), Article 325ai(1): different vertices")
        PutRow SecSheet, RowIndex + 2, Array("RHO_BASIS", 0.99, "Article 325al(1): different curves")
        FormatParamRows SecSheet, RowIndex, RowIndex + 2, 3, 2, 2, "KEY", True

'-------------------------------------------------------------------------------
' CSR_SEC_CTP_GAMMA_RATING
'-------------------------------------------------------------------------------
    'Define the rating factor across ACTP buckets (Article 325al(2), Article 325aj, points (a) and
    '(b)), symmetric: 50% between
    'the two credit quality categories of Table 6, 1 with the other sector; bucket 1 (ANY) counts as steps 1 to 10
        RatingGroups = Array("ANY", "CQS1_10", "CQS11_17", "OTHER")
        RatingMatrix = Array( _
            Array(1, 1, 0.5, 1), _
            Array(1, 1, 0.5, 1), _
            Array(0.5, 0.5, 1, 1), _
            Array(1, 1, 1, 1))
        Headers = Array("Group", "ANY", "CQS1_10", "CQS11_17", "OTHER")
    'Write the matrix table with its header
        RowIndex = PutTable(SecSheet, RowIndex + 4, "CSR_SEC_CTP_GAMMA_RATING", "Cross-bucket rating factor, ACTP (Article 325aj)", Headers)
        For RowOffset = 0 To 3
            TableCell(SecSheet, RowIndex + RowOffset, 1).Value = RatingGroups(RowOffset)
            For ColumnOffset = 0 To 3
                TableCell(SecSheet, RowIndex + RowOffset, _
                    ColumnOffset + 2).Value = RatingMatrix(RowOffset)(ColumnOffset)
            Next ColumnOffset
        Next RowOffset
    'Format the rows as percentages
        FormatParamRows SecSheet, RowIndex, RowIndex + 3, 5, 2, 5, "2,3,4,5"
    'Release the object reference
        Set SecSheet = Nothing

End Sub

Private Sub WriteParamEquity()

'
'-------------------------------------------------------------------------------
'                          WRITE THE EQUITY PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_EQ sheet: the buckets with spot and repo risk weights, the correlations and
'   the cross-bucket correlation matrix.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes three tagged tables:
'     - EQ_BUCKETS: the 13 buckets with description, type, spot and repo risk weights and
'       name correlation (CRR Article 325ap, Table 8; Article 325aq(2))
'     - EQ_PARAMS: the spot-repo correlation (CRR Article 325aq(1))
'     - EQ_GAMMA: the cross-bucket correlation (CRR Article 325ar): 1 on the diagonal, 0
'       with bucket 11, 0.75 between two index buckets, 0.45 between an index bucket and
'       another, 0.15 otherwise
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows, WrapColumn; TableCell
'   (CORE_Sheet).
'
' NOTES
'   The bucket description column is wrapped, with the row height set for its lines.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WriteParamEquity"

    Dim EquitySheet             As Object       'P_EQ sheet
    Dim RowIndex                As Long         'Row being written
    Dim BucketRow               As Long         'Bucket of the matrix row
    Dim BucketColumn            As Long         'Bucket of the matrix column
    Dim Correlation             As Double       'Cross-bucket correlation of the pair

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set EquitySheet = ParamSheet(SH_P_EQ, "Equity risk: buckets, spot and repo risk weights, correlations.", 16)
        SetWidths EquitySheet, Array(18, 40, 12, 10, 10, 13, 9, 9, 9, 9, 9, 9, 9, 9)

'-------------------------------------------------------------------------------
' EQ_BUCKETS
'-------------------------------------------------------------------------------
    'Write the buckets with their risk weights and correlations
        RowIndex = PutTable(EquitySheet, LAYOUT_HEADER_ROW, "EQ_BUCKETS", "Buckets and delta risk weights (Article 325ap, Table 8; Article 325aq(2))", _
            Array("Bucket", "Description", "Type", "RW_SPOT", "RW_REPO", "RHO_NAME"))
        PutRow EquitySheet, RowIndex, Array(1, "Large cap, EM: consumer goods/services, transportation, admin, health care, utilities", "NAME", 0.55, 0.0055, 0.15)
        PutRow EquitySheet, RowIndex + 1, Array(2, "Large cap, EM: telecommunications, industrials", "NAME", 0.6, 0.006, 0.15)
        PutRow EquitySheet, RowIndex + 2, Array(3, "Large cap, EM: basic materials, energy, agriculture, manufacturing, mining", "NAME", 0.45, 0.0045, 0.15)
        PutRow EquitySheet, RowIndex + 3, Array(4, "Large cap, EM: financials, real estate, technology", "NAME", 0.55, 0.0055, 0.15)
        PutRow EquitySheet, RowIndex + 4, Array(5, "Large cap, AE: consumer goods/services, transportation, admin, health care, utilities", "NAME", 0.3, 0.003, 0.25)
        PutRow EquitySheet, RowIndex + 5, Array(6, "Large cap, AE: telecommunications, industrials", "NAME", 0.35, 0.0035, 0.25)
        PutRow EquitySheet, RowIndex + 6, Array(7, "Large cap, AE: basic materials, energy, agriculture, manufacturing, mining", "NAME", 0.4, 0.004, 0.25)
        PutRow EquitySheet, RowIndex + 7, Array(8, "Large cap, AE: financials, real estate, technology", "NAME", 0.5, 0.005, 0.25)
        PutRow EquitySheet, RowIndex + 8, Array(9, "Small cap, EM: all sectors", "NAME", 0.7, 0.007, 0.075)
        PutRow EquitySheet, RowIndex + 9, Array(10, "Small cap, AE: all sectors", "NAME", 0.5, 0.005, 0.125)
        PutRow EquitySheet, RowIndex + 10, Array(11, "Other sector", "OTHER", 0.7, 0.007, 0)
        PutRow EquitySheet, RowIndex + 11, Array(12, "Large cap, AE indices", "INDEX", 0.15, 0.0015, 0.8)
        PutRow EquitySheet, RowIndex + 12, Array(13, "Other indices", "INDEX", 0.25, 0.0025, 0.8)
    'Format the rows as percentages and wrap the descriptions
        FormatParamRows EquitySheet, RowIndex, RowIndex + 12, 6, 4, 6, "4,5,6"
        WrapColumn EquitySheet, RowIndex, RowIndex + 12, 2

'-------------------------------------------------------------------------------
' EQ_PARAMS
'-------------------------------------------------------------------------------
    'Write the spot-repo correlation
        RowIndex = PutTable(EquitySheet, RowIndex + 14, "EQ_PARAMS", "Correlations", Array("Code", "Value", "Reference"))
        PutRow EquitySheet, RowIndex, Array("RHO_SPOT_REPO", 0.999, "Article 325aq(1)")
        FormatParamRows EquitySheet, RowIndex, RowIndex, 3, 2, 2, "KEY", True

'-------------------------------------------------------------------------------
' EQ_GAMMA
'-------------------------------------------------------------------------------
    'Write the cross-bucket correlation matrix
        RowIndex = PutTable(EquitySheet, RowIndex + 2, "EQ_GAMMA", "Cross-bucket correlation (Article 325ar)", _
            Array("Bucket", 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13))
        For BucketRow = 1 To 13
            TableCell(EquitySheet, RowIndex + BucketRow - 1, 1).Value = BucketRow
            For BucketColumn = 1 To 13
                If BucketRow = BucketColumn Then
                    Correlation = 1
                ElseIf BucketRow = 11 Or BucketColumn = 11 Then
                    Correlation = 0
                ElseIf BucketRow >= 12 And BucketColumn >= 12 Then
                    Correlation = 0.75
                ElseIf BucketRow >= 12 Or BucketColumn >= 12 Then
                    Correlation = 0.45
                Else
                    Correlation = 0.15
                End If
                TableCell(EquitySheet, RowIndex + BucketRow - 1, BucketColumn + 1).Value = Correlation
            Next BucketColumn
        Next BucketRow
    'Format the rows as percentages
        FormatParamRows EquitySheet, RowIndex, RowIndex + 12, 14, 2, 14, "2,3,4,5,6,7,8,9,10,11,12,13,14"
    'Release the object reference
        Set EquitySheet = Nothing

End Sub

Private Sub WriteParamCommodity()

'
'-------------------------------------------------------------------------------
'                        WRITE THE COMMODITY PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_COM sheet: the buckets with risk weights, commodity correlation and
'   divisor of the tenor correlation, the correlations with the vertex of a spot
'   sensitivity, and the cross-bucket correlation matrix.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes three tagged tables:
'     - COM_BUCKETS: the 13 buckets of CRR Article 325as, Table 9 (1 to 11, with 3A for EU
'       ETS carbon trading and 3B for other carbon trading), each with description, risk
'       weight, commodity correlation (Article 325at(3), Table 10: its row 3, electricity
'       and carbon trading, serves 3, 3A and 3B) and divisor of the tenor correlation (1;
'       0.991 for 3A, Delegated Regulation (EU) 2026/1221, Article 495r)
'     - COM_PARAMS: the tenor and basis correlations (Article 325at(2)) and the vertex of
'       a sensitivity with a tenor of 0
'     - COM_GAMMA: the cross-bucket correlation (Article 325au): 1 on the diagonal, 0 with
'       bucket 11, 0.2 otherwise
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows; TableCell (CORE_Sheet).
'
' NOTES
'   Decisions O5 and O6 of docs/crr3-differences.md: buckets 3A and 3B take the
'   commodity correlation of bucket 3 and count among buckets 1 to 10 for the cross-bucket
'   correlation; a spot sensitivity goes to the shortest vertex, 0.25 years. Article 495r
'   applies until December 31, 2029.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WriteParamCommodity"

    Dim CommoditySheet          As Object       'P_COM sheet
    Dim RowIndex                As Long         'Row being written
    Dim Buckets                 As Variant      'Bucket labels, in the order of the tables
    Dim BucketRow               As Long         'Index of the bucket of the matrix row
    Dim BucketColumn            As Long         'Index of the bucket of the matrix column
    Dim Correlation             As Double       'Cross-bucket correlation of the pair

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set CommoditySheet = ParamSheet(SH_P_COM, "Commodity risk: buckets, risk weights and correlations.", 16)
        SetWidths CommoditySheet, Array(16, 45, 12, 10, 22, 9, 9, 9, 9, 9, 9, 9, 9, 9)

'-------------------------------------------------------------------------------
' COM_BUCKETS
'-------------------------------------------------------------------------------
    'Write the buckets with their risk weights and correlations
        RowIndex = PutTable(CommoditySheet, LAYOUT_HEADER_ROW, "COM_BUCKETS", _
            "Buckets, risk weights, commodity correlation and divisor of the tenor correlation (Articles 325as, 325at; " & _
            "Delegated Regulation (EU) 2026/1221, Article 495r, until 2029-12-31)", _
            Array("Bucket", "Description", "RW", "RHO_CTY", "RHO_TENOR_DIVISOR"))
        PutRow CommoditySheet, RowIndex, Array(1, "Energy - solid combustibles", 0.3, 0.55, 1)
        PutRow CommoditySheet, RowIndex + 1, Array(2, "Energy - liquid combustibles", 0.35, 0.95, 1)
        PutRow CommoditySheet, RowIndex + 2, Array(3, "Energy - electricity", 0.6, 0.4, 1)
        PutRow CommoditySheet, RowIndex + 3, Array("3A", "Energy - EU ETS carbon trading", 0.4, 0.4, 0.991)
        PutRow CommoditySheet, RowIndex + 4, Array("3B", "Energy - non-EU ETS carbon trading", 0.6, 0.4, 1)
        PutRow CommoditySheet, RowIndex + 5, Array(4, "Freight", 0.8, 0.8, 1)
        PutRow CommoditySheet, RowIndex + 6, Array(5, "Metals - non-precious", 0.4, 0.6, 1)
        PutRow CommoditySheet, RowIndex + 7, Array(6, "Gaseous combustibles", 0.45, 0.65, 1)
        PutRow CommoditySheet, RowIndex + 8, Array(7, "Precious metals (including gold)", 0.2, 0.55, 1)
        PutRow CommoditySheet, RowIndex + 9, Array(8, "Grains and oilseed", 0.35, 0.45, 1)
        PutRow CommoditySheet, RowIndex + 10, Array(9, "Livestock and dairy", 0.25, 0.15, 1)
        PutRow CommoditySheet, RowIndex + 11, Array(10, "Softs and other agricultural commodities", 0.35, 0.4, 1)
        PutRow CommoditySheet, RowIndex + 12, Array(11, "Other commodities", 0.5, 0.15, 1)
        FormatParamRows CommoditySheet, RowIndex, RowIndex + 12, 5, 3, 5, "3,4,5"

'-------------------------------------------------------------------------------
' COM_PARAMS
'-------------------------------------------------------------------------------
    'Write the tenor and basis correlations
        RowIndex = PutTable(CommoditySheet, RowIndex + 14, "COM_PARAMS", "Correlations and the vertex of a spot sensitivity", _
            Array("Code", "Value", "Reference"))
        PutRow CommoditySheet, RowIndex, Array("RHO_TENOR", 0.99, "Article 325at(2); divided by the RHO_TENOR_DIVISOR of the bucket")
        PutRow CommoditySheet, RowIndex + 1, Array("RHO_BASIS", 0.999, "Article 325at(2) (delivery location)")
        PutRow CommoditySheet, RowIndex + 2, Array("SPOT_VERTEX", 0.25, _
            "Vertex of a delta sensitivity with a tenor of 0: Article 325p(2) has no 0-year vertex; 0 keeps the tenor")
        FormatParamRows CommoditySheet, RowIndex, RowIndex + 2, 3, 2, 2, "KEY", True

'-------------------------------------------------------------------------------
' COM_GAMMA
'-------------------------------------------------------------------------------
    'Write the cross-bucket correlation matrix
        Buckets = Array(1, 2, 3, "3A", "3B", 4, 5, 6, 7, 8, 9, 10, 11)
        RowIndex = PutTable(CommoditySheet, RowIndex + 4, "COM_GAMMA", "Cross-bucket correlation (Article 325au)", _
            Array("Bucket", 1, 2, 3, "3A", "3B", 4, 5, 6, 7, 8, 9, 10, 11))
        For BucketRow = 0 To UBound(Buckets)
            TableCell(CommoditySheet, RowIndex + BucketRow, 1).Value = Buckets(BucketRow)
            For BucketColumn = 0 To UBound(Buckets)
                If BucketRow = BucketColumn Then
                    Correlation = 1
                ElseIf BucketRow = UBound(Buckets) Or BucketColumn = UBound(Buckets) Then
                    Correlation = 0
                Else
                    Correlation = 0.2
                End If
                TableCell(CommoditySheet, RowIndex + BucketRow, BucketColumn + 2).Value = Correlation
            Next BucketColumn
        Next BucketRow
    'Format the rows as percentages
        FormatParamRows CommoditySheet, RowIndex, RowIndex + UBound(Buckets), 14, 2, 14, "2,3,4,5,6,7,8,9,10,11,12,13,14"
    'Release the object reference
        Set CommoditySheet = Nothing

End Sub

Private Sub WriteParamFx()

'
'-------------------------------------------------------------------------------
'                            WRITE THE FX PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_FX sheet: the risk weight and correlation parameters, the currency pairs
'   with a risk weight of their own and the most liquid currency pairs.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes three tagged tables:
'     - FX_PARAMS: the risk weight, GAMMA, the specified-pair divisor sqrt(2) shown to four
'       decimals (#206), the curvature divisor 1.5 and whether first-order crosses count as
'       listed pairs
'     - FX_RW_PAIRS: the risk weight of the euro against each ERM II currency (CRR Article
'       325av(2) and (3)), with the date of the reading; the pairs permitted under Article
'       325av(5) go here too, with the method DIVISOR and the value 2
'     - FX_SPECIFIED_PAIRS: the 202 most liquid currency pairs (Article 325av(4); Delegated
'       Regulation (EU) 2022/2058, Annex II), last because it is the longest
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows; TableCell (CORE_Sheet).
'
' NOTES
'   The pairs are held by first currency, in the order of the annex, so that the list can
'   be read against it.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WriteParamFx"

    Dim FxSheet                 As Object       'P_FX sheet
    Dim RowIndex                As Long         'Row being written
    Dim Index                   As Long         'Loop counter
    Dim PairGroups              As Variant      'Most liquid pairs: a first currency, a slash and its second currencies
    Dim GroupParts              As Variant      'First currency and second currencies of a group
    Dim SecondCurrencies        As Variant      'Second currencies of a group
    Dim SecondIndex             As Long         'Second currency being written
    Dim PairCount               As Long         'Pairs written

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set FxSheet = ParamSheet(SH_P_FX, "Foreign exchange risk: risk weights, correlation and most liquid currency pairs.", 7)
        SetWidths FxSheet, Array(22, 12, 40, 12)

'-------------------------------------------------------------------------------
' FX_PARAMS
'-------------------------------------------------------------------------------
    'Write the risk weight, correlation and divisors
        RowIndex = PutTable(FxSheet, LAYOUT_HEADER_ROW, "FX_PARAMS", "Risk weight and correlation", Array("Code", "Value", "Reference"))
        PutRow FxSheet, RowIndex, Array("RW", 0.15, "Article 325av(1)")
        PutRow FxSheet, RowIndex + 1, Array("GAMMA", 0.6, "Article 325aw")
        PutRow FxSheet, RowIndex + 2, Array("SPECIFIED_DIVISOR", Sqr(2), "Article 325av(4)")
        PutRow FxSheet, RowIndex + 3, Array("CURVATURE_DIVISOR", 1.5, "Article 325q(5) and (6)")
        PutRow FxSheet, RowIndex + 4, Array("FIRST_ORDER_CROSSES", False, "FALSE: listed pairs only (Article 325av(4)); TRUE: also a cross of two currencies each listed against USD")
        FormatParamRows FxSheet, RowIndex, RowIndex + 4, 3, 2, 2, "KEY", True
        TableCell(FxSheet, RowIndex + 2, 2).NumberFormat = "0.0000"  'sqrt(2), shown to four decimals (#206)

'-------------------------------------------------------------------------------
' FX_RW_PAIRS
'-------------------------------------------------------------------------------
    'Write the currency pairs with a risk weight of their own: the euro against each ERM II currency
        RowIndex = PutTable(FxSheet, RowIndex + 6, "FX_RW_PAIRS", "Risk weight of specific currency pairs: method RW gives it, DIVISOR divides RW (Article 325av(2), (3), (5))", _
            Array("Pair", "Method", "Value", "AsOf", "Reference"))
        PutRow FxSheet, RowIndex, Array("EUR/DKK", "RW", 0.0225, "2026-12-12", "Article 325av(3): ERM II currency, band +/-2.25%")
        FormatParamRows FxSheet, RowIndex, RowIndex, 5, 1, 5, "3"

'-------------------------------------------------------------------------------
' FX_SPECIFIED_PAIRS
'-------------------------------------------------------------------------------
    'Define the most liquid currency pairs by first currency, in the order of the annex
        PairGroups = Array( _
            "EUR/USD JPY GBP CHF CAD MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL AUD", _
            "USD/JPY GBP AUD CAD CHF MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL DKK BGN HRK", _
            "JPY/GBP CAD CHF MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL DKK AUD BGN HRK", _
            "GBP/AUD CAD CHF MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL DKK BGN HRK", _
            "AUD/CAD CHF MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL", _
            "CAD/CHF MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL", _
            "CHF/MXN CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL DKK BGN HRK", _
            "MXN/CNY NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL", _
            "CNY/NZD RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL", _
            "NZD/RUB HKD SGD TRY KRW SEK ZAR INR NOK BRL", _
            "RUB/HKD SGD TRY KRW SEK ZAR INR NOK BRL", _
            "HKD/SGD TRY KRW SEK ZAR INR NOK BRL", _
            "SGD/TRY KRW SEK ZAR INR NOK BRL", _
            "TRY/KRW SEK ZAR INR NOK BRL", _
            "KRW/SEK ZAR INR NOK BRL", _
            "SEK/ZAR INR NOK BRL", _
            "ZAR/INR NOK BRL", _
            "INR/NOK BRL", _
            "NOK/BRL")
    'Write one row per pair
        RowIndex = PutTable(FxSheet, RowIndex + 2, "FX_SPECIFIED_PAIRS", "Most liquid currency pairs (Article 325av(4); Delegated Regulation (EU) 2022/2058, Annex II)", Array("Pair"))
        PairCount = 0
        For Index = 0 To UBound(PairGroups)
            GroupParts = Split(PairGroups(Index), "/")
            SecondCurrencies = Split(GroupParts(1), " ")
            For SecondIndex = 0 To UBound(SecondCurrencies)
                TableCell(FxSheet, RowIndex + PairCount, 1).Value = GroupParts(0) & "/" & SecondCurrencies(SecondIndex)
                PairCount = PairCount + 1
            Next SecondIndex
        Next Index
        FormatParamRows FxSheet, RowIndex, RowIndex + PairCount - 1, 1, 1, 1, ""
    'Release the object reference
        Set FxSheet = Nothing

End Sub

Private Sub WriteParamDrc()

'
'-------------------------------------------------------------------------------
'                           WRITE THE DRC PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_DRC sheet: risk weights by credit quality, seniority rank and LGD, maturity
'   scaling and buckets, and the factors and buckets of the securitizations.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes six tagged tables:
'     - DRC_RW: the risk weights by credit quality (CRR Article 325y(1), Table 2), and
'       the 0% weight of Article 325y(2) as the credit quality ZERO_RW
'     - DRC_SENIORITY: the rank and LGD of each seniority (CRR Articles 325w(3), 325w(6)
'       and 325x(1))
'     - DRC_PARAMS: the minimum and maximum maturity in years (CRR Article 325x(2) and
'       (3)), and EQUITY_ANY_MATURITY, FALSE: the maturity a cash equity may take
'       (CRR Article 325x(4); Delegated Regulation (EU) 2026/1221, Article 495q(a))
'     - DRC_BUCKETS: the three buckets, CORP, SOV and LGM (CRR Article 325y(3))
'     - DRC_SEC_PARAMS: RW_FACTOR, the 8% of the non-trading book risk weight of a
'       securitization (CRR Article 325aa(1)), and ACTP_NEGATIVE_FACTOR, the 0.5 that
'       weighs a negative bucket of the ACTP (Article 325ad(4))
'     - DRC_SEC_BUCKETS: the 45 buckets of the securitizations not in the ACTP, one for
'       corporates and one per region for each of the 11 asset classes (Article 325aa(4))
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows.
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
    Const PROC_NAME             As String = "M_Setup.WriteParamDrc"

    Dim DrcSheet                As Object       'P_DRC sheet
    Dim RowIndex                As Long         'Row being written
    Dim AssetClasses            As Variant      'Code and name of the 11 asset classes
    Dim Regions                 As Variant      'Code and name of the four regions
    Dim ClassIndex              As Long         'Asset class being written
    Dim RegionIndex             As Long         'Region being written
    Dim BucketRow               As Long         'Row of the bucket being written

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set DrcSheet = ParamSheet(SH_P_DRC, "Default risk charge: risk weights, LGD, maturity scaling and buckets; the factors and buckets of the securitizations.", 7)
        SetWidths DrcSheet, Array(22, 12, 40, 40)  'room for the 11 pt headers (#351) and the longest key

'-------------------------------------------------------------------------------
' DRC_RW
'-------------------------------------------------------------------------------
    'Write the risk weights by credit quality
        RowIndex = PutTable(DrcSheet, LAYOUT_HEADER_ROW, "DRC_RW", "Risk weights by credit quality (Article 325y(1) and (2))", Array("CreditQuality", "RW", "Reference"))
        PutRow DrcSheet, RowIndex, Array("CQS1", 0.005, "Article 325y(1) Table 2: credit quality step 1")
        PutRow DrcSheet, RowIndex + 1, Array("CQS2", 0.03, "Article 325y(1) Table 2: credit quality step 2")
        PutRow DrcSheet, RowIndex + 2, Array("CQS3", 0.06, "Article 325y(1) Table 2: credit quality step 3")
        PutRow DrcSheet, RowIndex + 3, Array("CQS4", 0.15, "Article 325y(1) Table 2: credit quality step 4")
        PutRow DrcSheet, RowIndex + 4, Array("CQS5", 0.3, "Article 325y(1) Table 2: credit quality step 5")
        PutRow DrcSheet, RowIndex + 5, Array("CQS6", 0.5, "Article 325y(1) Table 2: credit quality step 6")
        PutRow DrcSheet, RowIndex + 6, Array("UNRATED", 0.15, "Article 325y(1) Table 2: unrated")
        PutRow DrcSheet, RowIndex + 7, Array("DEFAULTED", 1, "Article 325y(1) Table 2: defaulted")
        PutRow DrcSheet, RowIndex + 8, Array("ZERO_RW", 0, "Article 325y(2): 0% under the standardized approach for credit risk")
        FormatParamRows DrcSheet, RowIndex, RowIndex + 8, 3, 2, 2, "2"

'-------------------------------------------------------------------------------
' DRC_SENIORITY
'-------------------------------------------------------------------------------
    'Rank: 1 = most junior. A short may offset a long of the same or a more senior rank
        RowIndex = PutTable(DrcSheet, RowIndex + 10, "DRC_SENIORITY", "Seniority rank and LGD (Articles 325w and 325x(1))", Array("Seniority", "Rank", "LGD", "Reference"))
        PutRow DrcSheet, RowIndex, Array("EQUITY", 1, 1, "Article 325w(6)")
        PutRow DrcSheet, RowIndex + 1, Array("NON_SENIOR", 2, 1, "Article 325w(3)(a)")
        PutRow DrcSheet, RowIndex + 2, Array("SENIOR", 3, 0.75, "Article 325w(3)(b)")
        PutRow DrcSheet, RowIndex + 3, Array("COVERED", 4, 0.25, "Article 325w(3)(c)")
        FormatParamRows DrcSheet, RowIndex, RowIndex + 3, 4, 2, 3, "3"

'-------------------------------------------------------------------------------
' DRC_PARAMS
'-------------------------------------------------------------------------------
    'Write the maturity scaling parameters
        RowIndex = PutTable(DrcSheet, RowIndex + 5, "DRC_PARAMS", "Maturity scaling (years)", Array("Code", "Value", "Reference"))
        PutRow DrcSheet, RowIndex, Array("MIN_MATURITY", 0.25, "Article 325x(3): floor of three months")
        PutRow DrcSheet, RowIndex + 1, Array("MAX_MATURITY", 1, "Article 325x(2) and (3): one year")
        PutRow DrcSheet, RowIndex + 2, Array("EQUITY_ANY_MATURITY", False, "FALSE: cash equity at three months or one year (Article 325x(4)); TRUE: any maturity (Article 495q(a) of Delegated Regulation (EU) 2026/1221, to end 2029)")
        FormatParamRows DrcSheet, RowIndex, RowIndex + 2, 3, 2, 2, "", True

'-------------------------------------------------------------------------------
' DRC_BUCKETS
'-------------------------------------------------------------------------------
    'Write the buckets
        RowIndex = PutTable(DrcSheet, RowIndex + 4, "DRC_BUCKETS", "Buckets (Article 325y(3))", Array("Bucket", "Description"))
        PutRow DrcSheet, RowIndex, Array("CORP", "Corporates")
        PutRow DrcSheet, RowIndex + 1, Array("SOV", "Sovereigns")
        PutRow DrcSheet, RowIndex + 2, Array("LGM", "Local governments and municipalities")
        FormatParamRows DrcSheet, RowIndex, RowIndex + 2, 2, 2, 2, ""

'-------------------------------------------------------------------------------
' DRC_SEC_PARAMS
'-------------------------------------------------------------------------------
    'Write the factors of the securitizations
        RowIndex = PutTable(DrcSheet, RowIndex + 4, "DRC_SEC_PARAMS", "Securitizations (Articles 325aa and 325ad)", Array("Code", "Value", "Reference"))
        PutRow DrcSheet, RowIndex, Array("RW_FACTOR", 0.08, "Article 325aa(1): 8% of the non-trading book risk weight of the tranche")
        PutRow DrcSheet, RowIndex + 1, Array("ACTP_NEGATIVE_FACTOR", 0.5, "Article 325ad(4): weight of a negative bucket requirement of the ACTP")
        FormatParamRows DrcSheet, RowIndex, RowIndex + 1, 3, 2, 2, "2", True

'-------------------------------------------------------------------------------
' DRC_SEC_BUCKETS
'-------------------------------------------------------------------------------
    'Write the corporate bucket, then one bucket per asset class and region (Article 325aa(4))
        RowIndex = PutTable(DrcSheet, RowIndex + 4, "DRC_SEC_BUCKETS", "Buckets of the securitizations not in the ACTP (Article 325aa(4))", Array("Bucket", "AssetClass", "Region"))
        PutRow DrcSheet, RowIndex, Array("CORPORATE", "All corporates", "Any region")
        AssetClasses = Array("ABCP", "ABCP", "AUTO", "Auto loans/leases", "RMBS", "Residential mortgage-backed securities", _
            "CREDIT_CARDS", "Credit cards", "CMBS", "Commercial mortgage-backed securities", "CLO", "Collateralized loan obligations", _
            "CDO_SQUARED", "CDO-squared", "SME", "Small and medium-sized enterprises", "STUDENT_LOANS", "Student loans", _
            "OTHER_RETAIL", "Other retail", "OTHER_WHOLESALE", "Other wholesale")
        Regions = Array("ASIA", "Asia", "EUROPE", "Europe", "NORTH_AMERICA", "North America", "REST_OF_WORLD", "Rest of the world")
        BucketRow = RowIndex
        For ClassIndex = 0 To UBound(AssetClasses) - 1 Step 2
            For RegionIndex = 0 To UBound(Regions) - 1 Step 2
                BucketRow = BucketRow + 1
                PutRow DrcSheet, BucketRow, Array(AssetClasses(ClassIndex) & "_" & Regions(RegionIndex), _
                    AssetClasses(ClassIndex + 1), Regions(RegionIndex + 1))
            Next RegionIndex
        Next ClassIndex
        FormatParamRows DrcSheet, RowIndex, BucketRow, 3, 2, 3, ""
    'Release the object reference
        Set DrcSheet = Nothing

End Sub

Private Sub WriteParamRrao()

'
'-------------------------------------------------------------------------------
'                           WRITE THE RRAO PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the P_RRAO sheet: the residual risk add-on risk weights and multipliers.
'
' WHY THIS EXISTS
'   The engine reads these tagged tables from the sheet; the defaults are written here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes one tagged table, RRAO_RW: the risk weight and the multiplier of each category.
'   EXOTIC and OTHER carry the weights of CRR Article 325u(3) and a multiplier of 1. The
'   other categories carry a multiplier of 0: the three instrument types of Article 495p
'   of Delegated Regulation (EU) 2026/1221, until December 31, 2029, and the hedges of
'   CRR Article 325u(4a), which need permission, until December 31, 2032.
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the cell writes raise normally.
'
' DEPENDENCIES
'   ParamSheet, SetWidths, PutTable, PutRow, FormatParamRows.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Setup.WriteParamRrao"

    Dim RraoSheet               As Object       'P_RRAO sheet
    Dim RowIndex                As Long         'Row being written

'-------------------------------------------------------------------------------
' WRITE THE TABLE
'-------------------------------------------------------------------------------
    'Write the frame of the sheet and set the column widths
        Set RraoSheet = ParamSheet(SH_P_RRAO, "Residual risk add-on risk weights and multipliers.", 6)
        SetWidths RraoSheet, Array(16, 10, 12, 60)
    'Write the risk weights and the multipliers
        RowIndex = PutTable(RraoSheet, LAYOUT_HEADER_ROW, "RRAO_RW", "Risk weights and multipliers (Article 325u)", Array("Category", "RW", "Multiplier", "Reference"))
        PutRow RraoSheet, RowIndex, Array("EXOTIC", 0.01, 1, "Article 325u(3)(a): exotic underlying")
        PutRow RraoSheet, RowIndex + 1, Array("OTHER", 0.001, 1, "Article 325u(3)(b): other residual risks")
        PutRow RraoSheet, RowIndex + 2, Array("REALIZED_VOL", 0.01, 0, "Article 495p(a) of Delegated Regulation (EU) 2026/1221: future realized volatility, to end 2029")
        PutRow RraoSheet, RowIndex + 3, Array("BERMUDAN", 0.001, 0, "Article 495p(b): option exercisable on a finite set of dates, to end 2029")
        PutRow RraoSheet, RowIndex + 4, Array("CMS_SPREAD", 0.001, 0, "Article 495p(c): option on two CMS rates in one currency, to end 2029")
        PutRow RraoSheet, RowIndex + 5, Array("EXOTIC_HEDGE", 0.01, 0, "Article 325u(4a): hedge of an exotic position, with permission, to end 2032")
        PutRow RraoSheet, RowIndex + 6, Array("OTHER_HEDGE", 0.001, 0, "Article 325u(4a): hedge of another residual risk, with permission, to end 2032")
        FormatParamRows RraoSheet, RowIndex, RowIndex + 6, 4, 2, 3, "2"
    'Release the object reference
        Set RraoSheet = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'          SYNTHETIC SAMPLE PORTFOLIO (AMOUNTS IN REPORTING CURRENCY)
'
'-------------------------------------------------------------------------------
'

Private Sub WriteSampleData()

'
'-------------------------------------------------------------------------------
'                          WRITE THE SAMPLE PORTFOLIO
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the synthetic sample portfolio to the six input sheets.
'
' BEHAVIOR
'   Calls the Write procedure of each input sheet in turn: delta, vega, curvature, DRC,
'   RRAO.
'
' DEPENDENCIES
'   WriteSampleDelta, WriteSampleVega, WriteSampleCurvature, WriteSampleDrc,
'   WriteSampleDrcSec, WriteSampleRrao.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE THE SAMPLES
'-------------------------------------------------------------------------------
    'Write the samples of each input sheet in turn
        WriteSampleDelta
        WriteSampleVega
        WriteSampleCurvature
        WriteSampleDrc
        WriteSampleDrcSec
        WriteSampleRrao

End Sub

Private Sub WriteSampleDelta()

'
'-------------------------------------------------------------------------------
'                            WRITE THE DELTA SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the 48 delta sensitivity records D001 to D048 to In_Delta.
'
' WHY THIS EXISTS
'   The regression test compares the engine results on the sample portfolio with its
'   expected values.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes one record per call of PutSample: GIRR, CSR_NS, EQ, COM, FX, CSR_SEC_NCTP and
'   CSR_SEC_CTP sensitivities in the reporting currency.
'
' ERROR POLICY
'   The writes raise normally.
'
' DEPENDENCIES
'   PutSample; GetSheet (CORE_Sheet).
'
' NOTES
'   The comment column of each record says what it represents, for example the record that
'   nets with D008.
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
    Const PROC_NAME             As String = "M_Setup.WriteSampleDelta"

    Dim DeltaSheet              As Object       'In_Delta sheet

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set DeltaSheet = GetSheet(SH_IN_DELTA)
    'Write the delta records
        PutSample DeltaSheet, 1, Array("D001", "GIRR", "EUR", "ESTR", "YIELD", 1, 5000000, "Swap book")
        PutSample DeltaSheet, 2, Array("D002", "GIRR", "EUR", "ESTR", "YIELD", 5, -12000000, "Swap book")
        PutSample DeltaSheet, 3, Array("D003", "GIRR", "EUR", "ESTR", "YIELD", 10, 8000000, "Swap book")
        PutSample DeltaSheet, 4, Array("D004", "GIRR", "EUR", "EURIBOR6M", "YIELD", 5, 3000000, "Basis swaps")
        PutSample DeltaSheet, 5, Array("D005", "GIRR", "EUR", "EURIBOR6M", "YIELD", 10, -1500000, "Basis swaps")
        PutSample DeltaSheet, 6, Array("D006", "GIRR", "EUR", "HICP", "INFLATION", "", 400000, "Inflation swaps")
        PutSample DeltaSheet, 7, Array("D007", "GIRR", "USD", "SOFR", "YIELD", 2, -4000000, "UST hedge")
        PutSample DeltaSheet, 8, Array("D008", "GIRR", "USD", "SOFR", "YIELD", 10, 2000000, "UST hedge")
        PutSample DeltaSheet, 9, Array("D009", "GIRR", "USD", "SOFR", "YIELD", 10, 500000, "Netted with D008")
        PutSample DeltaSheet, 10, Array("D010", "GIRR", "USD", "EUR", "XCCY", "", 1000000, "Cross-currency swaps, basis over EUR")
        PutSample DeltaSheet, 11, Array("D011", "CSR_NS", 1, "ITALY", "BOND", 5, 3000000, "BTP")
        PutSample DeltaSheet, 12, Array("D012", "CSR_NS", 1, "SPAIN", "BOND", 5, 3000000, "Bono")
        PutSample DeltaSheet, 13, Array("D013", "CSR_NS", 1, "ITALY", "CDS", 5, 500000, "Sovereign CDS protection sold")
        PutSample DeltaSheet, 14, Array("D014", "CSR_NS", 3, "REGION_X", "BOND", 3, -2000000, "Regional bond short")
        PutSample DeltaSheet, 15, Array("D015", "CSR_NS", 3, "REGION_Y", "BOND", 5, -1800000, "Regional bond short")
        PutSample DeltaSheet, 16, Array("D016", "CSR_NS", 4, "BANK_A", "BOND", 3, 1500000, "Senior bond")
        PutSample DeltaSheet, 17, Array("D017", "CSR_NS", 4, "BANK_A", "CDS", 3, -1400000, "CDS hedge")
        PutSample DeltaSheet, 18, Array("D018", "CSR_NS", 13, "BANK_Z", "BOND", 1, 100000, "HY financial")
        PutSample DeltaSheet, 19, Array("D019", "CSR_NS", 18, "MISC_CO", "BOND", 5, 200000, "Other sector")
        PutSample DeltaSheet, 20, Array("D020", "CSR_NS", 18, "MISC_CO2", "BOND", 5, -150000, "Other sector")
        PutSample DeltaSheet, 21, Array("D021", "CSR_NS", 19, "ITRAXX_MAIN", "CDS", 5, -800000, "Index protection")
        PutSample DeltaSheet, 22, Array("D022", "EQ", 8, "BANK_A", "SPOT", "", 2000000, "Shares")
        PutSample DeltaSheet, 23, Array("D023", "EQ", 8, "BANK_B", "SPOT", "", -1200000, "Short shares")
        PutSample DeltaSheet, 24, Array("D024", "EQ", 8, "BANK_A", "REPO", "", 50000, "Securities lending")
        PutSample DeltaSheet, 25, Array("D025", "EQ", 5, "CONSUMER_X", "SPOT", "", 900000, "Shares")
        PutSample DeltaSheet, 26, Array("D026", "EQ", 12, "EUROSTOXX50", "SPOT", "", -1500000, "Index future short")
        PutSample DeltaSheet, 27, Array("D027", "EQ", 11, "OTHER_EQ", "SPOT", "", 100000, "Other sector")
        PutSample DeltaSheet, 28, Array("D028", "COM", 2, "BRENT", "ROTTERDAM", 0.5, 800000, "Futures")
        PutSample DeltaSheet, 29, Array("D029", "COM", 2, "BRENT", "ROTTERDAM", 1, -500000, "Futures")
        PutSample DeltaSheet, 30, Array("D030", "COM", 2, "WTI", "CUSHING", 1, 300000, "Futures")
        PutSample DeltaSheet, 31, Array("D031", "COM", 7, "GOLD", "LONDON", 0.25, 1000000, "Spot gold, at the shortest vertex")
        PutSample DeltaSheet, 32, Array("D032", "COM", 3, "POWER_DE", "EEX", 0.25, 200000, "Power forward")
        PutSample DeltaSheet, 33, Array("D033", "FX", "USD", "USD", "", "", 3000000, "USD exposure")
        PutSample DeltaSheet, 34, Array("D034", "FX", "GBP", "GBP", "", "", -1500000, "GBP exposure")
        PutSample DeltaSheet, 35, Array("D035", "FX", "JPY", "JPY", "", "", 800000, "JPY exposure")
        PutSample DeltaSheet, 36, Array("D036", "FX", "CHF", "CHF", "", "", -400000, "CHF exposure")
        PutSample DeltaSheet, 37, Array("D037", "CSR_SEC_NCTP", 1, "RMBS_A1", "BOND", 5, 400000, "Senior prime RMBS tranche")
        PutSample DeltaSheet, 38, Array("D038", "CSR_SEC_NCTP", 1, "RMBS_A1", "CDS", 3, -150000, "Protection on the same tranche")
        PutSample DeltaSheet, 39, Array("D039", "CSR_SEC_NCTP", 1, "RMBS_B2", "BOND", 5, 250000, "Another senior prime RMBS tranche")
        PutSample DeltaSheet, 40, Array("D040", "CSR_SEC_NCTP", 16, "CLO_M", "BOND", 3, -120000, "Non-senior CLO tranche short")
        PutSample DeltaSheet, 41, Array("D041", "CSR_SEC_NCTP", 25, "OTHER_T1", "BOND", 5, 90000, "Other sector, added outside the root")
        PutSample DeltaSheet, 42, Array("D042", "CSR_SEC_NCTP", 25, "OTHER_T2", "BOND", 1, -60000, "Other sector, added outside the root")
        PutSample DeltaSheet, 43, Array("D043", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 5, 300000, "ACTP: an underlying issuer of a correlation tranche")
        PutSample DeltaSheet, 44, Array("D044", "CSR_SEC_CTP", 4, "BANK_X", "CDS", 5, -200000, "Same issuer and vertex, CDS curve")
        PutSample DeltaSheet, 45, Array("D045", "CSR_SEC_CTP", 4, "BANK_Y", "BOND", 3, 150000, "Another issuer of the bucket")
        PutSample DeltaSheet, 46, Array("D046", "CSR_SEC_CTP", 14, "MINER_Z", "CDS", 5, -100000, "Credit quality step 11 to 17")
        PutSample DeltaSheet, 47, Array("D047", "CSR_SEC_CTP", 18, "OTHER_U", "BOND", 5, 50000, "Other sector of the ACTP")
        PutSample DeltaSheet, 48, Array("D048", "CSR_SEC_CTP", 18, "OTHER_V", "BOND", 1, -30000, "Other sector of the ACTP")
    'Release the object reference
        Set DeltaSheet = Nothing

End Sub

Private Sub WriteSampleVega()

'
'-------------------------------------------------------------------------------
'                            WRITE THE VEGA SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the 12 vega sensitivity records V001 to V012 to In_Vega.
'
' WHY THIS EXISTS
'   The regression test compares the engine results on the sample portfolio with its
'   expected values.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Locates In_Vega and writes the records one row each.
'
' ERROR POLICY
'   The writes raise normally.
'
' DEPENDENCIES
'   PutSample; GetSheet (CORE_Sheet); SH_IN_VEGA (CORE_Config).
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
    Const PROC_NAME             As String = "M_Setup.WriteSampleVega"

    Dim VegaSheet               As Object       'In_Vega sheet

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set VegaSheet = GetSheet(SH_IN_VEGA)
    'Write the vega records
        PutSample VegaSheet, 1, Array("V001", "GIRR", "EUR", "", "", 1, 5, 400000, "Swaptions")
        PutSample VegaSheet, 2, Array("V002", "GIRR", "EUR", "", "", 5, 10, -250000, "Swaptions")
        PutSample VegaSheet, 3, Array("V003", "GIRR", "USD", "", "", 3, 10, 200000, "Swaptions")
        PutSample VegaSheet, 4, Array("V004", "CSR_NS", 1, "ITALY", "BOND", 1, "", 60000, "Bond options")
        PutSample VegaSheet, 5, Array("V005", "EQ", 8, "BANK_A", "", 0.5, "", 300000, "Single-stock options")
        PutSample VegaSheet, 6, Array("V006", "EQ", 8, "BANK_A", "", 1, "", -100000, "Single-stock options")
        PutSample VegaSheet, 7, Array("V007", "EQ", 12, "EUROSTOXX50", "", 1, "", -500000, "Index options")
        PutSample VegaSheet, 8, Array("V008", "COM", 2, "BRENT", "ROTTERDAM", 1, "", 120000, "Oil options")
        PutSample VegaSheet, 9, Array("V009", "FX", "USD", "USD", "", 1, "", 150000, "FX options")
        PutSample VegaSheet, 10, Array("V010", "FX", "GBP", "GBP", "", 0.5, "", -80000, "FX options")
        PutSample VegaSheet, 11, Array("V011", "CSR_SEC_NCTP", 1, "RMBS_A1", "BOND", 1, "", 40000, "Options on a securitization tranche")
        PutSample VegaSheet, 12, Array("V012", "CSR_SEC_CTP", 4, "BANK_X", "BOND", 1, "", 30000, "Options on a correlation tranche, by underlying issuer")
    'Release the object reference
        Set VegaSheet = Nothing

End Sub

Private Sub WriteSampleCurvature()

'
'-------------------------------------------------------------------------------
'                          WRITE THE CURVATURE SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the 12 curvature records C001 to C012 to In_Curvature.
'
' WHY THIS EXISTS
'   The regression test compares the engine results on the sample portfolio with its
'   expected values.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Locates In_Curvature and writes the records one row each.
'
' ERROR POLICY
'   The writes raise normally.
'
' DEPENDENCIES
'   PutSample; GetSheet (CORE_Sheet); SH_IN_CURV (CORE_Config).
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
    Const PROC_NAME             As String = "M_Setup.WriteSampleCurvature"

    Dim CurvatureSheet          As Object       'In_Curvature sheet

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set CurvatureSheet = GetSheet(SH_IN_CURV)
    'Write the curvature records
        PutSample CurvatureSheet, 1, Array("C001", "GIRR", "EUR", "", "", -50000, 30000, "", "Swaptions")
        PutSample CurvatureSheet, 2, Array("C002", "GIRR", "USD", "", "", 10000, -20000, "", "Swaptions")
        PutSample CurvatureSheet, 3, Array("C003", "CSR_NS", 1, "ITALY", "BOND", -15000, 5000, "", "Bond options")
        PutSample CurvatureSheet, 4, Array("C004", "EQ", 8, "BANK_A", "", -80000, 40000, "", "Single-stock options")
        PutSample CurvatureSheet, 5, Array("C005", "EQ", 8, "BANK_B", "", 20000, -60000, "", "Single-stock options")
        PutSample CurvatureSheet, 6, Array("C006", "EQ", 12, "EUROSTOXX50", "", 30000, -10000, "", "Index options")
        PutSample CurvatureSheet, 7, Array("C007", "COM", 2, "BRENT", "ROTTERDAM", -25000, 10000, "", "Oil options")
        PutSample CurvatureSheet, 8, Array("C008", "FX", "USD", "USD", "", -40000, -35000, True, "USD/EUR options")
        PutSample CurvatureSheet, 9, Array("C009", "FX", "GBP", "GBP", "", 15000, 12000, "", "GBP/USD options")
        PutSample CurvatureSheet, 10, Array("C010", "CSR_SEC_NCTP", 1, "RMBS_A1", "BOND", -9000, 4000, "", "Options on a securitization tranche")
        PutSample CurvatureSheet, 11, Array("C011", "CSR_SEC_NCTP", 25, "OTHER_T1", "", 3000, -2000, "", "Other sector, added outside the root")
        PutSample CurvatureSheet, 12, Array("C012", "CSR_SEC_CTP", 4, "BANK_X", "BOND", -6000, 2500, "", "Options on a correlation tranche, by underlying issuer")
    'Release the object reference
        Set CurvatureSheet = Nothing

End Sub

Private Sub WriteSampleDrc()

'
'-------------------------------------------------------------------------------
'                             WRITE THE DRC SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the ten default risk positions J001 to J010 to In_DRC.
'
' WHY THIS EXISTS
'   The regression test compares the engine results on the sample portfolio with its
'   expected values.
'
' ERROR POLICY
'   The writes raise normally.
'
' NOTES
'   The two sovereigns, J001 and J002, are central governments of Member States in their
'   domestic currency: 0% under the standardized approach for credit risk (CRR Article
'   114(4)), so their credit quality is ZERO_RW, the 0% of Article 325y(2) (#497).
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
    Const PROC_NAME             As String = "M_Setup.WriteSampleDrc"

    Dim DrcSheet                As Object       'In_DRC sheet

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set DrcSheet = GetSheet(SH_IN_DRC)
    'Write the DRC positions
        PutSample DrcSheet, 1, Array("J001", "ITALY", "SOV", "ZERO_RW", "SENIOR", 10000000, 9800000, 5, "", "BTP long")
        PutSample DrcSheet, 2, Array("J002", "GERMANY", "SOV", "ZERO_RW", "SENIOR", -5000000, -5100000, 10, "", "Bund short")
        PutSample DrcSheet, 3, Array("J003", "BANK_A", "CORP", "CQS2", "SENIOR", 4000000, 4050000, 3, "", "Senior bond")
        PutSample DrcSheet, 4, Array("J004", "BANK_A", "CORP", "CQS2", "EQUITY", 2000000, 2000000, 1, "", "Shares")
        PutSample DrcSheet, 5, Array("J005", "BANK_A", "CORP", "CQS2", "SENIOR", -3000000, -3020000, 0.5, "", "Short senior bond")
        PutSample DrcSheet, 6, Array("J006", "BANK_B", "CORP", "CQS3", "NON_SENIOR", -1500000, -1450000, 2, "", "Short subordinated")
        PutSample DrcSheet, 7, Array("J007", "CONSUMER_X", "CORP", "CQS4", "SENIOR", 1000000, 950000, 0.1, "", "Short-dated bond")
        PutSample DrcSheet, 8, Array("J008", "REGION_X", "LGM", "CQS1", "SENIOR", 2000000, 2010000, 4, "", "Regional bond")
        PutSample DrcSheet, 9, Array("J009", "MISC_CO", "CORP", "UNRATED", "SENIOR", 500000, 480000, 2, "", "Unrated bond")
        PutSample DrcSheet, 10, Array("J010", "BANK_Z", "CORP", "CQS6", "COVERED", 800000, 700000, 1.5, "", "Covered bond")
    'Release the object reference
        Set DrcSheet = Nothing

End Sub

Private Sub WriteSampleDrcSec()

'
'-------------------------------------------------------------------------------
'                     WRITE THE SECURITIZATION DRC SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the ten securitization positions S001 to S010 to In_DRC_SEC.
'
' WHY THIS EXISTS
'   The regression test compares the engine results on the sample portfolio with its
'   expected values (#540).
'
' ERROR POLICY
'   The writes raise normally.
'
' NOTES
'   Outside the ACTP: two positions of one tranche that net across maturities, a
'   short of another pool in the same bucket, and two more buckets, one with the
'   highest weight of 100%. In the ACTP: a tranche and its index on iTraxx, and on
'   CDX a tranche short with a smaller index long, whose bucket charge is negative.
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
    Const PROC_NAME             As String = "M_Setup.WriteSampleDrcSec"

    Dim SecSheet                As Object       'In_DRC_SEC sheet

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set SecSheet = GetSheet(SH_IN_DRC_SEC)
    'Write the securitization positions
        PutSample SecSheet, 1, Array("S001", "NCTP", "POOL_RMBS_A", "A", "RMBS_EUROPE", "TRANCHED", 0.2, "", 5000000, 5, "Y", "Senior RMBS tranche")
        PutSample SecSheet, 2, Array("S002", "NCTP", "POOL_RMBS_A", "A", "RMBS_EUROPE", "TRANCHED", 0.2, "", -2000000, 0.5, "N", "Short of the same tranche")
        PutSample SecSheet, 3, Array("S003", "NCTP", "POOL_RMBS_B", "A", "RMBS_EUROPE", "", 0.2, "", -1000000, 3, "", "Short of another pool")
        PutSample SecSheet, 4, Array("S004", "NCTP", "POOL_CLO_C", "B", "CLO_NORTH_AMERICA", "TRANCHED", 1, "", 1500000, 4, "Y", "Mezzanine CLO tranche")
        PutSample SecSheet, 5, Array("S005", "NCTP", "POOL_CMBS_D", "E", "CMBS_EUROPE", "TRANCHED", 12.5, "", 100000, 2, "Y", "Equity CMBS tranche")
        PutSample SecSheet, 6, Array("S006", "CTP", "ITRAXX_EU_S40", "3-6%", "ITRAXX_EU", "TRANCHED", 0.6, "", 3000000, 5, "", "Index tranche")
        PutSample SecSheet, 7, Array("S007", "CTP", "ITRAXX_EU_S40", "3-6%", "ITRAXX_EU", "TRANCHED", 0.6, "", -1000000, 3, "", "Short of the same tranche")
        PutSample SecSheet, 8, Array("S008", "CTP", "ITRAXX_EU_S40", "", "ITRAXX_EU", "NON_TRANCHED", "", "CQS3", -4000000, 5, "", "Index hedge")
        PutSample SecSheet, 9, Array("S009", "CTP", "CDX_IG_S41", "7-15%", "CDX_IG", "TRANCHED", 0.3, "", -2000000, 5, "", "Short index tranche")
        PutSample SecSheet, 10, Array("S010", "CTP", "CDX_IG_S41", "", "CDX_IG", "NON_TRANCHED", "", "CQS2", 300000, 5, "", "Index long")
    'Release the object reference
        Set SecSheet = Nothing

End Sub

Private Sub WriteSampleRrao()

'
'-------------------------------------------------------------------------------
'                            WRITE THE RRAO SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the three residual risk records R001 to R003 to In_RRAO.
'
' WHY THIS EXISTS
'   The regression test compares the engine results on the sample portfolio with its
'   expected values.
'
' ERROR POLICY
'   The writes raise normally.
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
    Const PROC_NAME             As String = "M_Setup.WriteSampleRrao"

    Dim RraoSheet               As Object       'In_RRAO sheet

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Locate the sheet
        Set RraoSheet = GetSheet(SH_IN_RRAO)
    'Write the RRAO records
        PutSample RraoSheet, 1, Array("R001", "EXOTIC", 5000000, "Weather derivative")
        PutSample RraoSheet, 2, Array("R002", "OTHER", 20000000, "Correlation basket option")
        PutSample RraoSheet, 3, Array("R003", "OTHER", 7500000, "Behavioral prepayment option")
    'Release the object reference
        Set RraoSheet = Nothing

End Sub

'
'-------------------------------------------------------------------------------
'
'                       REGRESSION TEST EXPECTED RESULTS
'
'-------------------------------------------------------------------------------
'

Private Sub WriteExpectedResults()

'
'-------------------------------------------------------------------------------
'                       WRITE THE EXPECTED RESULTS SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the Test_Expected sheet: the frame and the table of expected values of the sample
'   portfolio.
'
' WHY THIS EXISTS
'   The regression test compares the actual results of a run with these values.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the sheet, writes the frame, the column widths and the [EXPECTED] table heading,
'   writes the rows with WriteExpectedRows, formats them and shows the Expected, Actual and
'   AbsDiff columns with two decimals.
'
' ERROR POLICY
'   Formatting is best effort inside the helpers; the writes raise normally.
'
' DEPENDENCIES
'   ApplyFrame, SetWidths, PutTable, WriteExpectedRows; FormatDataRows, TableCell
'   (CORE_Sheet).
'
' NOTES
'   The expected values are for the default parameters and settings.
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
    Const PROC_NAME             As String = "M_Setup.WriteExpectedResults"

    Dim TestSheet               As Object       'Test_Expected sheet
    Dim RowIndex                As Long         'First data row
    Dim ItemCount               As Long         'Number of expected values written

'-------------------------------------------------------------------------------
' WRITE THE FRAME
'-------------------------------------------------------------------------------
    'Locate the sheet and clear it
        Set TestSheet = GetSheet(SH_TEST)
        TestSheet.Cells.Clear
    'Write the frame and set the column widths
        ApplyFrame TestSheet, "Test_Expected", "Expected results of the sample portfolio with default parameters and settings. " & _
            "Press Run FRTB-ASA, then Run regression test in the development workbook; in the production workbook, compare the outputs with these values by eye. " & _
            "Agreement with the reference does not prove the reading of the regulation.", 12
        SetWidths TestSheet, Array(28, 18, 18, 12, 10, 24, 62, 54, 70)

'-------------------------------------------------------------------------------
' WRITE THE TABLE
'-------------------------------------------------------------------------------
    'Write the table heading and header row
        RowIndex = PutTable(TestSheet, LAYOUT_HEADER_ROW, "EXPECTED", "Expected values", _
            Array("Item", "Expected", "Actual", "AbsDiff", "Status", "Area", "Description", "Source", "Source status"))
    'Write the expected values and keep their count
        ItemCount = WriteExpectedRows(TestSheet, RowIndex)
    'Format the rows and show the numbers with two decimals
        FormatDataRows TestSheet, RowIndex, RowIndex + ItemCount - 1, 9, 0, "", False
        TestSheet.Range(TableCell(TestSheet, RowIndex, 2), _
            TableCell(TestSheet, RowIndex + ItemCount - 1, 4)).NumberFormat = "#,##0.00"
    'Release the object reference
        Set TestSheet = Nothing

End Sub

Private Function WriteExpectedRows(ByVal ws As Object, ByVal r As Long) As Long

'
'-------------------------------------------------------------------------------
'                           WRITE THE EXPECTED VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one row per expected value of the sample portfolio into the table of
'   Test_Expected.
'
' WHY THIS EXISTS
'   The regression test needs the values of an independent reference implementation for each
'   result item.
'
' INPUTS
'   ws
'     Test_Expected sheet
'
'   r
'     First data row
'
' RETURNS
'   The number of rows written.
'
' BEHAVIOR
'   Writes each row with PutRow: item name, expected value, three empty cells (actual value,
'   difference and status), area, description, source and source status.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   PutRow.
'
' NOTES
'   The rows between the generated markers are rewritten by tools/update_expected.py from
'   the reference implementation under tests/; do not edit them by hand.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE THE ROWS
'-------------------------------------------------------------------------------
    'Write one row per expected value and return their count; the lines between the markers are
    'generated by tools/update_expected.py
    ' BEGIN GENERATED EXPECTED VALUES
        PutRow ws, r + 0, Array("SBM_LOW", 3048780.972849, Empty, Empty, Empty, "SBM", "Sum over risk classes of delta, vega and curvature, low scenario", "CRR Article 325h(3); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 1, Array("SBM_MEDIUM", 2946619.07331, Empty, Empty, Empty, "SBM", "Sum over risk classes of delta, vega and curvature, medium scenario", "CRR Article 325h(3); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 2, Array("SBM_HIGH", 2835768.067802, Empty, Empty, Empty, "SBM", "Sum over risk classes of delta, vega and curvature, high scenario", "CRR Article 325h(3); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 3, Array("SBM", 3048780.972849, Empty, Empty, Empty, "SBM", "The largest of the three scenario totals", "CRR Article 325h(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 4, Array("SBM_AFTER_MULTIPLIER", 2743902.875564, Empty, Empty, Empty, "SBM", "SBM times the multiplier of the sensitivities-based method", "Delegated Regulation (EU) 2026/1221, Article 495s(1); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 5, Array("DRC_NONSEC", 188542.535446, Empty, Empty, Empty, "DRC", "Default risk capital of non-securitizations, sum of the buckets", "CRR Articles 325w-325y; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 6, Array("DRC_SEC_NCTP", 271200, Empty, Empty, Empty, "DRC", "Default risk capital of securitizations not in the ACTP, sum of the buckets", "CRR Articles 325z, 325aa; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 7, Array("DRC_SEC_CTP", 27343.373494, Empty, Empty, Empty, "DRC", "Default risk capital of the ACTP, with half of a negative bucket", "CRR Articles 325ab-325ad; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 8, Array("DRC", 487085.90894, Empty, Empty, Empty, "DRC", "The three default risk charges added, with no diversification", "CRR Articles 325v(2), 325ab(1); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 9, Array("RRAO_BEFORE_MULTIPLIER", 77500, Empty, Empty, Empty, "RRAO", "Gross notional times the risk weight of the category", "CRR Article 325u; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 10, Array("RRAO", 77500, Empty, Empty, Empty, "RRAO", "Gross notional times the risk weight and the multiplier of the category", "CRR Article 325u; Delegated Regulation (EU) 2026/1221, Article 495p; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 11, Array("TOTAL_BEFORE_MULTIPLIER", 3308488.784504, Empty, Empty, Empty, "Total", "SBM after its multiplier plus the three DRC charges plus RRAO", "CRR Article 325c(2); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 12, Array("TOTAL", 3308488.784504, Empty, Empty, Empty, "Total", "The total times the multiplier of the total requirement", "CRR Article 325c(2); Delegated Regulation (EU) 2026/1221, Article 495v; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 13, Array("GIRR|DELTA|LOW", 42725.869131, Empty, Empty, Empty, "SBM | GIRR | Delta", "Delta capital of GIRR, low scenario", "CRR Articles 325l, 325ae-325ag; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 14, Array("GIRR|DELTA|MEDIUM", 40291.106982, Empty, Empty, Empty, "SBM | GIRR | Delta", "Delta capital of GIRR, medium scenario", "CRR Articles 325l, 325ae-325ag; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 15, Array("GIRR|DELTA|HIGH", 37699.425867, Empty, Empty, Empty, "SBM | GIRR | Delta", "Delta capital of GIRR, high scenario", "CRR Articles 325l, 325ae-325ag; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 16, Array("GIRR|VEGA|LOW", 323277.327073, Empty, Empty, Empty, "SBM | GIRR | Vega", "Vega capital of GIRR, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 17, Array("GIRR|VEGA|MEDIUM", 319771.9736, Empty, Empty, Empty, "SBM | GIRR | Vega", "Vega capital of GIRR, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 18, Array("GIRR|VEGA|HIGH", 316227.766017, Empty, Empty, Empty, "SBM | GIRR | Vega", "Vega capital of GIRR, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 19, Array("GIRR|CURVATURE|LOW", 33354.16016, Empty, Empty, Empty, "SBM | GIRR | Curvature", "Curvature capital of GIRR, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 20, Array("GIRR|CURVATURE|MEDIUM", 33911.649916, Empty, Empty, Empty, "SBM | GIRR | Curvature", "Curvature capital of GIRR, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 21, Array("GIRR|CURVATURE|HIGH", 34460.12188, Empty, Empty, Empty, "SBM | GIRR | Curvature", "Curvature capital of GIRR, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 22, Array("CSR_NS|DELTA|LOW", 48772.10076, Empty, Empty, Empty, "SBM | CSR_NS | Delta", "Delta capital of CSR non-securitization, low scenario", "CRR Articles 325ah-325aj; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 23, Array("CSR_NS|DELTA|MEDIUM", 45205.074383, Empty, Empty, Empty, "SBM | CSR_NS | Delta", "Delta capital of CSR non-securitization, medium scenario", "CRR Articles 325ah-325aj; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 24, Array("CSR_NS|DELTA|HIGH", 41331.340258, Empty, Empty, Empty, "SBM | CSR_NS | Delta", "Delta capital of CSR non-securitization, high scenario", "CRR Articles 325ah-325aj; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 25, Array("CSR_NS|VEGA|LOW", 60000, Empty, Empty, Empty, "SBM | CSR_NS | Vega", "Vega capital of CSR non-securitization, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 26, Array("CSR_NS|VEGA|MEDIUM", 60000, Empty, Empty, Empty, "SBM | CSR_NS | Vega", "Vega capital of CSR non-securitization, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 27, Array("CSR_NS|VEGA|HIGH", 60000, Empty, Empty, Empty, "SBM | CSR_NS | Vega", "Vega capital of CSR non-securitization, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 28, Array("CSR_NS|CURVATURE|LOW", 5000, Empty, Empty, Empty, "SBM | CSR_NS | Curvature", "Curvature capital of CSR non-securitization, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 29, Array("CSR_NS|CURVATURE|MEDIUM", 5000, Empty, Empty, Empty, "SBM | CSR_NS | Curvature", "Curvature capital of CSR non-securitization, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 30, Array("CSR_NS|CURVATURE|HIGH", 5000, Empty, Empty, Empty, "SBM | CSR_NS | Curvature", "Curvature capital of CSR non-securitization, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 31, Array("CSR_SEC_NCTP|DELTA|LOW", 9922.503612, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Delta", "Delta capital of CSR securitization not in the ACTP, low scenario", "CRR Articles 325am-325ao; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 32, Array("CSR_SEC_NCTP|DELTA|MEDIUM", 9835.272075, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Delta", "Delta capital of CSR securitization not in the ACTP, medium scenario", "CRR Articles 325am-325ao; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 33, Array("CSR_SEC_NCTP|DELTA|HIGH", 9746.348519, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Delta", "Delta capital of CSR securitization not in the ACTP, high scenario", "CRR Articles 325am-325ao; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 34, Array("CSR_SEC_NCTP|VEGA|LOW", 40000, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Vega", "Vega capital of CSR securitization not in the ACTP, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 35, Array("CSR_SEC_NCTP|VEGA|MEDIUM", 40000, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Vega", "Vega capital of CSR securitization not in the ACTP, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 36, Array("CSR_SEC_NCTP|VEGA|HIGH", 40000, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Vega", "Vega capital of CSR securitization not in the ACTP, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 37, Array("CSR_SEC_NCTP|CURVATURE|LOW", 7000, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Curvature", "Curvature capital of CSR securitization not in the ACTP, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 38, Array("CSR_SEC_NCTP|CURVATURE|MEDIUM", 7000, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Curvature", "Curvature capital of CSR securitization not in the ACTP, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 39, Array("CSR_SEC_NCTP|CURVATURE|HIGH", 7000, Empty, Empty, Empty, "SBM | CSR_SEC_NCTP | Curvature", "Curvature capital of CSR securitization not in the ACTP, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 40, Array("CSR_SEC_CTP|DELTA|LOW", 21387.734803, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Delta", "Delta capital of CSR securitization in the ACTP, low scenario", "CRR Articles 325ak-325al; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 41, Array("CSR_SEC_CTP|DELTA|MEDIUM", 21410.128444, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Delta", "Delta capital of CSR securitization in the ACTP, medium scenario", "CRR Articles 325ak-325al; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 42, Array("CSR_SEC_CTP|DELTA|HIGH", 21432.498688, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Delta", "Delta capital of CSR securitization in the ACTP, high scenario", "CRR Articles 325ak-325al; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 43, Array("CSR_SEC_CTP|VEGA|LOW", 30000, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Vega", "Vega capital of CSR securitization in the ACTP, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 44, Array("CSR_SEC_CTP|VEGA|MEDIUM", 30000, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Vega", "Vega capital of CSR securitization in the ACTP, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 45, Array("CSR_SEC_CTP|VEGA|HIGH", 30000, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Vega", "Vega capital of CSR securitization in the ACTP, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 46, Array("CSR_SEC_CTP|CURVATURE|LOW", 2500, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Curvature", "Curvature capital of CSR securitization in the ACTP, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 47, Array("CSR_SEC_CTP|CURVATURE|MEDIUM", 2500, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Curvature", "Curvature capital of CSR securitization in the ACTP, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 48, Array("CSR_SEC_CTP|CURVATURE|HIGH", 2500, Empty, Empty, Empty, "SBM | CSR_SEC_CTP | Curvature", "Curvature capital of CSR securitization in the ACTP, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 49, Array("EQ|DELTA|LOW", 1089214.780243, Empty, Empty, Empty, "SBM | EQ | Delta", "Delta capital of equity, low scenario", "CRR Articles 325o, 325ap-325ar; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 50, Array("EQ|DELTA|MEDIUM", 1041894.554406, Empty, Empty, Empty, "SBM | EQ | Delta", "Delta capital of equity, medium scenario", "CRR Articles 325o, 325ap-325ar; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 51, Array("EQ|DELTA|HIGH", 992320.355278, Empty, Empty, Empty, "SBM | EQ | Delta", "Delta capital of equity, high scenario", "CRR Articles 325o, 325ap-325ar; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 52, Array("EQ|VEGA|LOW", 367870.638323, Empty, Empty, Empty, "SBM | EQ | Vega", "Vega capital of equity, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 53, Array("EQ|VEGA|MEDIUM", 348361.51168, Empty, Empty, Empty, "SBM | EQ | Vega", "Vega capital of equity, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 54, Array("EQ|VEGA|HIGH", 327692.964679, Empty, Empty, Empty, "SBM | EQ | Vega", "Vega capital of equity, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 55, Array("EQ|CURVATURE|LOW", 45746.584572, Empty, Empty, Empty, "SBM | EQ | Curvature", "Curvature capital of equity, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 56, Array("EQ|CURVATURE|MEDIUM", 44237.992721, Empty, Empty, Empty, "SBM | EQ | Curvature", "Curvature capital of equity, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 57, Array("EQ|CURVATURE|HIGH", 42676.105727, Empty, Empty, Empty, "SBM | EQ | Curvature", "Curvature capital of equity, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 58, Array("COM|DELTA|LOW", 352784.668318, Empty, Empty, Empty, "SBM | COM | Delta", "Delta capital of commodity, low scenario", "CRR Articles 325p, 325as-325au; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 59, Array("COM|DELTA|MEDIUM", 366440.324064, Empty, Empty, Empty, "SBM | COM | Delta", "Delta capital of commodity, medium scenario", "CRR Articles 325p, 325as-325au; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 60, Array("COM|DELTA|HIGH", 379605.057922, Empty, Empty, Empty, "SBM | COM | Delta", "Delta capital of commodity, high scenario", "CRR Articles 325p, 325as-325au; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 61, Array("COM|VEGA|LOW", 120000, Empty, Empty, Empty, "SBM | COM | Vega", "Vega capital of commodity, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 62, Array("COM|VEGA|MEDIUM", 120000, Empty, Empty, Empty, "SBM | COM | Vega", "Vega capital of commodity, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 63, Array("COM|VEGA|HIGH", 120000, Empty, Empty, Empty, "SBM | COM | Vega", "Vega capital of commodity, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 64, Array("COM|CURVATURE|LOW", 10000, Empty, Empty, Empty, "SBM | COM | Curvature", "Curvature capital of commodity, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 65, Array("COM|CURVATURE|MEDIUM", 10000, Empty, Empty, Empty, "SBM | COM | Curvature", "Curvature capital of commodity, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 66, Array("COM|CURVATURE|HIGH", 10000, Empty, Empty, Empty, "SBM | COM | Curvature", "Curvature capital of commodity, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 67, Array("FX|DELTA|LOW", 304688.365383, Empty, Empty, Empty, "SBM | FX | Delta", "Delta capital of FX, low scenario", "CRR Articles 325q, 325av-325aw; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 68, Array("FX|DELTA|MEDIUM", 280343.539251, Empty, Empty, Empty, "SBM | FX | Delta", "Delta capital of FX, medium scenario", "CRR Articles 325q, 325av-325aw; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 69, Array("FX|DELTA|HIGH", 253673.017879, Empty, Empty, Empty, "SBM | FX | Delta", "Delta capital of FX, high scenario", "CRR Articles 325q, 325av-325aw; independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 70, Array("FX|VEGA|LOW", 134536.240471, Empty, Empty, Empty, "SBM | FX | Vega", "Vega capital of FX, low scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 71, Array("FX|VEGA|MEDIUM", 120415.945788, Empty, Empty, Empty, "SBM | FX | Vega", "Vega capital of FX, medium scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 72, Array("FX|VEGA|HIGH", 104403.065089, Empty, Empty, Empty, "SBM | FX | Vega", "Vega capital of FX, high scenario", "CRR Articles 325f, 325ax(2), 325ay(1)-(4); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 73, Array("FX|CURVATURE|LOW", 0, Empty, Empty, Empty, "SBM | FX | Curvature", "Curvature capital of FX, low scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 74, Array("FX|CURVATURE|MEDIUM", 0, Empty, Empty, Empty, "SBM | FX | Curvature", "Curvature capital of FX, medium scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        PutRow ws, r + 75, Array("FX|CURVATURE|HIGH", 0, Empty, Empty, Empty, "SBM | FX | Curvature", "Curvature capital of FX, high scenario", "CRR Articles 325g, 325ax(4)-(6), 325ay(5); independent reference", "Parameters checked against the CRR text; reading not independently reviewed (#29)")
        WriteExpectedRows = 76
    ' END GENERATED EXPECTED VALUES

End Function
