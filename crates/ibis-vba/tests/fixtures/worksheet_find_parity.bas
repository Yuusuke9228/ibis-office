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

Public Sub WorksheetFindWidthParity()
    Dim area As Range, hit As Range
    Range("D1") = "A"
    Range("D2") = ChrW(&HFF21&)
    Set area = Range("D1:D2")
    Set hit = area.Find("A", After:=Range("D1"), LookIn:=xlValues, LookAt:=xlWhole, MatchByte:=True)
    Debug.Print "match-width", hit.Address
    Set hit = area.Find("A", After:=Range("D1"))
    Debug.Print "saved-width", hit.Address
    Set hit = area.Find("A", After:=Range("D1"), MatchByte:=False)
    Debug.Print "ignore-width", hit.Address
    Set hit = area.FindNext(After:=hit)
    Debug.Print "continue-width", hit.Address

    Range("D3") = ChrW(&HFF76&) & ChrW(&HFF9E&)
    Set hit = Range("D3").Find(ChrW(&H30AC&), LookIn:=xlValues, LookAt:=xlWhole, MatchByte:=False)
    Debug.Print "voiced-kana", hit.Address

    Range("D4") = ChrW(&HFF0A&)
    Range("D5") = "other"
    Set hit = Range("D4:D5").Find(ChrW(&HFF0A&), After:=Range("D4"), LookIn:=xlValues, LookAt:=xlWhole)
    Debug.Print "fullwidth-literal", hit.Address

    Range("D6") = ChrW(&H2460&)
    Set hit = Range("D6").Find("1", LookIn:=xlValues, LookAt:=xlWhole, MatchByte:=False)
    Debug.Print "circled-number", hit Is Nothing
End Sub
