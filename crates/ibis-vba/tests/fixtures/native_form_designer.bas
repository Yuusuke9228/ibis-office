Attribute VB_Name = "NativeFormDesigner"
Option Explicit

' Run in a disposable Excel workbook. Record a denied VBProject request without
' changing Excel security settings or touching other open workbooks.
Public Sub BuildNativeDesignerFixture()
    Dim book As Workbook, form As Object, layout As Object, frame As Object
    Dim page As Object, control As Object, destination As String
    destination = ThisWorkbook.Path & Application.PathSeparator & "ExcelDesignerFixture.xlsm"
    If Len(Dir$(destination)) <> 0 Then Exit Sub
    On Error GoTo Failed
    Set book = Workbooks.Add(xlWBATWorksheet)
    Set form = book.VBProject.VBComponents.Add(3)
    Set layout = form.Designer
    Set control = layout.Controls.Add("Forms.Label.1", "Label1")
    Set control = layout.Controls.Add("Forms.TextBox.1", "TextBox1")
    Set control = layout.Controls.Add("Forms.CommandButton.1", "CommandButton1")
    Set control = layout.Controls.Add("Forms.CheckBox.1", "CheckBox1")
    Set control = layout.Controls.Add("Forms.Image.1", "Image1")
    Set control = layout.Controls.Add("Forms.TabStrip.1", "TabStrip1")
    Set page = layout.Controls.Add("Forms.MultiPage.1", "MultiPage1")
    Set form = book.VBProject.VBComponents.Add(3)
    Set frame = form.Designer.Controls.Add("Forms.Frame.1", "Frame1")
    Set control = frame.Controls.Add("Forms.CommandButton.1", "CommandButton1")
    book.SaveAs destination, xlOpenXMLWorkbookMacroEnabled
    book.Close False
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = "saved"
    Exit Sub
Failed:
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = CStr(Err.Number) & " " & Err.Description
    If Not book Is Nothing Then book.Close False
End Sub
