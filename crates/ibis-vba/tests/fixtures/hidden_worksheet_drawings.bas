Attribute VB_Name = "HiddenWorksheetDrawingsProbe"
Option Explicit

' Import into a disposable macro-enabled workbook containing at least one other worksheet.
Public Sub SetUpHiddenWorksheetDrawings()
    Dim fixture As Worksheet
    Dim box As Shape
    Set fixture = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(1))
    fixture.Name = "HiddenDrawingProbe"
    Set box = fixture.Shapes.AddShape(msoShapeRectangle, 12, 19, 38, 44)
    box.Name = "OriginalBox"
    box.AlternativeText = "Drawing before hide"
    fixture.Visible = xlSheetVeryHidden

    Debug.Print "After hide", fixture.Visible, fixture.Shapes.Count
    On Error Resume Next
    box.Left = 35
    box.Rotation = 20
    box.LockAspectRatio = msoTrue
    box.Width = 76
    Debug.Print "Update hidden shape", Err.Number
    Err.Clear
    Set box = fixture.Shapes.AddShape(msoShapeRectangle, 4, 5, 6, 7)
    Debug.Print "Add hidden shape", Err.Number
    If Err.Number = 0 Then box.Name = "AddedWhileHidden"
    On Error GoTo 0
    InspectHiddenWorksheetDrawings
End Sub

' Run after saving, closing, and reopening the disposable workbook.
Public Sub InspectHiddenWorksheetDrawings()
    Dim fixture As Worksheet
    Dim box As Shape
    Set fixture = ThisWorkbook.Worksheets("HiddenDrawingProbe")
    Debug.Print "Visibility and shape count", fixture.Visible, fixture.Shapes.Count
    For Each box In fixture.Shapes
        Debug.Print box.Name, box.Left, box.Top, box.Width, box.Height, box.Rotation
        Debug.Print "AlternativeText", box.AlternativeText, "Aspect lock", box.LockAspectRatio
    Next
End Sub
