Private ClosingAttempt As Integer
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
