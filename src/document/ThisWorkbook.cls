Option Explicit

'------------------------------------------------------------------------------
' The code of the workbook module (ThisWorkbook). The build and the
' synchronization write this file into it; the export comparison checks it (#596).
' The three handlers of the cover open the workbook on Cover and keep its notice
' about disabled macros in every saved file only (#611).
'------------------------------------------------------------------------------

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    'Show whether the outputs still match the workbook when a sheet that shows it is shown
        M_Main.OutputSheetShown Sh.Name
End Sub

Private Sub Workbook_Open()
    'Open on the cover and hide its notice: macros are enabled
        M_Main.WorkbookOpened
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    'Show the notice of the cover in the file written, for a reader without macros
        M_Main.WorkbookSaving
End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    'Hide the notice again in the workbook that stays open
        M_Main.WorkbookSaved Success
End Sub
