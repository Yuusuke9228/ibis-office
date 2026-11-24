Attribute VB_Name = "WorksheetRangeParityProbe"
Option Explicit

Public Sub WorksheetRangeParity()
    Dim sheet As Worksheet, sample As Range
    Set sheet = ThisWorkbook.Worksheets(1)
    Set sample = sheet.Range(Cell2:="C3", Cell1:=sheet.Cells(2, 2))
    Debug.Print "endpoints", sample.Address, sheet.Range(Cell1:="D4").Address
    Debug.Print "item", sample.Item(RowIndex:=3).Address, sample.Item(ColumnIndex:="C", RowIndex:=2).Address
    Debug.Print "default", sample(4).Address
    Debug.Print "first-area", sheet.Range("B2:C3,K9").Item(5).Address
    Debug.Print "axis", sample.Rows.Item(3).Address, sample.Columns.Item("B").Address
    Debug.Print "r1c1", sample.Address(ReferenceStyle:=xlR1C1)

    On Error Resume Next
    Debug.Print sample.Rows.Item(1, 1).Address
    Debug.Print "axis-error", Err.Number
    Err.Clear
    Debug.Print sheet.Range("XFD1048576").Item(2).Address
    Debug.Print "boundary-error", Err.Number
    On Error GoTo 0
End Sub
