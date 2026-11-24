Attribute VB_Name = "FixedPointProbe"
Option Explicit

Public Sub FixedPointParity()
    Dim cash As Currency
    Dim dec As Variant
    cash = CCur(1.25)
    dec = CDec(2)
    Debug.Print TypeName(cash + dec), cash + dec, TypeName(cash * dec), cash * dec
    Debug.Print TypeName(dec / cash), dec / cash, TypeName(cash / dec), cash / dec
    Debug.Print TypeName(dec / 4), dec / 4, TypeName(dec / 4#), dec / 4#
    Debug.Print TypeName(dec / CSng(4)), TypeName(dec / "4")
    Debug.Print TypeName(cash * 2#), TypeName(cash + 2#)
    On Error Resume Next
    Debug.Print 0 / 0
    Debug.Print Err.Number
    Err.Clear
    Debug.Print CDbl(0) / Empty
    Debug.Print Err.Number
    Err.Clear
    Debug.Print CDec(0) / 0
    Debug.Print Err.Number
    Err.Clear
    Debug.Print CDec(0) / CCur(0)
    Debug.Print Err.Number
End Sub
