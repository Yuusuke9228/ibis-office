Attribute VB_Name = "WorksheetSpecialCellsParityProbe"
Option Explicit

Public Sub WorksheetSpecialCellsParity()
    Dim sample As Range, hit As Range
    Set sample = Range("A1:D3")
    Range("A1:B2").Value2 = 7
    Range("C1").Value2 = "constant"
    Range("C2").Value2 = True
    Range("C3").Formula = "=1/0"
    Range("D1").Formula = "=2*3"
    Range("D3").Value2 = 99

    Set hit = sample.SpecialCells(Value:=xlNumbers, Type:=xlCellTypeConstants)
    Debug.Print "constants", hit.Address, hit.Areas.Count
    Debug.Print "text-logical", sample.SpecialCells(xlCellTypeConstants, xlTextValues + xlLogical).Address
    Debug.Print "formula-error", sample.SpecialCells(xlCellTypeFormulas, xlErrors).Address
    Debug.Print "blanks", sample.SpecialCells(xlCellTypeBlanks).Address
    Debug.Print "last", ActiveSheet.Cells.SpecialCells(xlCellTypeLastCell).Address
    Debug.Print "used", ActiveSheet.UsedRange.Address
    Debug.Print "relative", sample.Cells(2, 3).Address

    On Error Resume Next
    Set hit = sample.SpecialCells(xlCellTypeFormulas, xlLogical)
    Debug.Print "no match", Err.Number
End Sub
