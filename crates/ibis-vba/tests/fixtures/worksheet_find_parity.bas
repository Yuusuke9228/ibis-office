Attribute VB_Name = "WorksheetFindParityProbe"
Option Explicit

Public Sub WorksheetFindParity()
    Dim area As Range, hit As Range
    Range("A1").Value2 = "alpha"
    Range("B1").Value2 = "Alpha"
    Range("A2").Value2 = "Alpha"
    Range("B2").Formula = "=""Alpha"""
    Range("C2").Value2 = "star*"
    Set area = Range("A1:C2")

    Set hit = area.Find(What:="Alpha", LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, MatchCase:=True)
    Debug.Print "first", hit.Address
    Set hit = area.FindNext(After:=hit)
    Debug.Print "next", hit.Address
    Set hit = area.FindPrevious(After:=hit)
    Debug.Print "previous", hit.Address

    Set hit = area.Find("Alpha", LookIn:=xlFormulas, SearchOrder:=xlByColumns, MatchCase:=True)
    Debug.Print "columns", hit.Address
    Set hit = area.Find("Alpha", After:=Range("A2"), MatchCase:=True)
    Debug.Print "saved", hit.Address
    Set hit = area.Find("star~*", LookAt:=xlWhole, SearchDirection:=xlPrevious)
    Debug.Print "escaped", hit.Address
    Set hit = area.Find("=""Al?ha""", LookIn:=xlFormulas, LookAt:=xlWhole)
    Debug.Print "formula", hit.Address
    Set hit = area.Find("no such cell")
    Debug.Print "missing", hit Is Nothing
End Sub
