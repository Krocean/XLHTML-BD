' XLHTML-BD: the events of Excel that can move a page on the sheet (another sheet, another window, a new
' window size) and those that tell of changed cells are passed on to modXlHtml.

Option Explicit

Public WithEvents App As Application

Private Sub App_SheetActivate(ByVal Sh As Object)
    XhEvent "sheet"
End Sub

Private Sub App_WorkbookActivate(ByVal Wb As Workbook)
    XhEvent "book"
End Sub

Private Sub App_WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
    XhEvent "window"
End Sub

Private Sub App_WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
    XhEvent "resize"
End Sub

Private Sub App_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    XhEvent "select"
    XhSelect Sh, Target
End Sub

Private Sub App_WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)
    If Wb Is ThisWorkbook Then XhBeforeSave
End Sub

Private Sub App_WorkbookBeforePrint(ByVal Wb As Workbook, Cancel As Boolean)
    If Wb Is ThisWorkbook Then XhBeforePrint
End Sub

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    XhChanged Sh, Target
End Sub

Private Sub App_SheetCalculate(ByVal Sh As Object)
    XhChanged Sh, Nothing
End Sub

Private Sub App_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    If Wb Is ThisWorkbook Then XhClosing
End Sub
