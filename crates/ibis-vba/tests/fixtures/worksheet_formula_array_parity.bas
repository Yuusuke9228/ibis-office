Attribute VB_Name = "FormulaArrayParityProbe"
Option Explicit

Public Sub ProbeFormulaArray()
    Range("D1").Value2 = 5
    Range("E1:F2").FormulaArray = "=D1+ROW(E1:F2)*10+COLUMN(E1:F2)"
    Range("H1").Formula = "=F2+1"
    Range("A1").Value2 = "Initial corners"
    Range("B1").Value2 = Range("E1").Value2 & "," & Range("F2").Value2
    Range("D1").Value2 = 10
    Range("A2").Value2 = "Updated follower and dependent"
    Range("B2").Value2 = Range("F2").Value2 & "," & Range("H1").Value2
    Range("A3").Value2 = "CurrentArray"
    Range("B3").Value2 = Range("F2").CurrentArray.Address
    Range("E4:F5").FormulaArray = "=3"
    Range("A4").Value2 = "Broadcast scalar"
    Range("B4").Value2 = Range("F5").Value2
    Range("E6:H6").FormulaArray = "={1,2,3}"
    Range("A5").Value2 = "Beyond source width"
    Range("B5").Value2 = IsError(Range("H6").Value2)
    Range("A6").Value2 = "Partial clear error"
    On Error Resume Next
    Range("F2").ClearContents
    Range("B6").Value2 = Err.Number
    On Error GoTo 0
    Range("E1:F2").ClearContents
    Range("A7").Value2 = "HasArray after whole clear"
    Range("B7").Value2 = Range("F2").HasArray
End Sub
