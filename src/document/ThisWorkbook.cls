Option Explicit

'------------------------------------------------------------------------------
' The code of the workbook module (ThisWorkbook). The build and the
' synchronization write this file into it; the export comparison checks it (#596).
'------------------------------------------------------------------------------

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    'Show whether the outputs still match the workbook when an output sheet is shown
        M_Main.OutputSheetShown Sh.Name
End Sub
