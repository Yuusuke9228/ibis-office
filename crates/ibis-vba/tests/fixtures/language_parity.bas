Attribute VB_Name = "LanguageParityProbe"
Option Explicit
Option Compare Text

Private Const BaseValue As Long = 20

Private Enum ProbeMode
    ModeOne = 1
    ModeThree = 3
End Enum

Public Sub LanguageParity()
    Dim values() As Long, fixed As String * 4, issue As Variant
    values = TypedValues(ModeThree)
    Debug.Print "array", VarType(values), LBound(values), UBound(values), values(-1), values(0)
    Debug.Print "paramarray", CountArguments(), CountArguments(1, "x", False)
    fixed = "AB"
    Mid$(fixed, 2, 1) = "Z"
    Debug.Print "fixed", "[" & fixed & "]", Len(fixed), NextCounter(), NextCounter()
    issue = CVErr(2042)
    Debug.Print "variant-error", VarType(issue), IsError(issue), CLng(issue)
    Debug.Print "logic", True Eqv False, Left$("Excel", 3), "A" Like "[a-z]", InStr(1, "AbC", "BC")
    Debug.Print "time", VarType(TimeSerial(36, 0, 0)), CDbl(TimeSerial(36, 0, 0))
    Debug.Print "unicode", AscW(Left$(ChrW(&HD83D&) & ChrW(&HDE00&), 1))
    On 2 GoSub branchOne, branchTwo
    Debug.Print "iif", IIf(False, "first", "second")
    On 1 GoTo finished, branchOne
    Exit Sub
branchOne:
    Debug.Print "unexpected branch"
    Return
branchTwo:
    Debug.Print "gosub", 2
    Return
finished:
    Debug.Print "goto", 1
End Sub

Private Function TypedValues(ByVal offset As Long) As Long()
    Dim items() As Long
    ReDim items(-1 To 0)
    items(-1) = BaseValue
    items(0) = BaseValue + offset
    TypedValues = items
End Function

Private Function CountArguments(ParamArray values() As Variant) As Long
    CountArguments = UBound(values) - LBound(values) + 1
End Function

Private Function NextCounter() As Long
    Static count As Long
    count = count + 1
    NextCounter = count
End Function
