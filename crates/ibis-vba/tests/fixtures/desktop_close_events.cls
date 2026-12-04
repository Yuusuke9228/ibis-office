Private ClosingAttempt As Integer
Private Sub Workbook_Open()
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "Only choice"
    ThisWorkbook.Worksheets(1).Range("B3").Value2 = "drag source"
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Target.Address = "$A$2" Then
        Sh.Range("C1").Value2 = Target.Value2
    End If
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ClosingAttempt = ClosingAttempt + 1
    If ClosingAttempt = 1 Then
        ThisWorkbook.Worksheets(1).Range("A1").Value2 = "before/cancel"
        Cancel = True
    End If
End Sub
Private Sub Workbook_Deactivate()
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = ThisWorkbook.Worksheets(1).Range("A1").Value2 & "/deactivate"
    ThisWorkbook.Worksheets(1).Range("B1").Value2 = ClosingAttempt
End Sub
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    If Target.Address = "$B$6" Then
        Sh.Range("D1").Value2 = Sh.Range("D1").Value2 + 1
    End If
End Sub
