Attribute VB_Name = "VbaCompatNative"
Option Explicit
Option Compare Binary

Sub CompatNative()
    Dim v As Long
    v = 10
    Call Bump(amount:=2, target:=v)
    Bump target:=v
    Range("D1").Value = CStr(v) & "|" & CStr("A2-XYZ" Like "[A-Z]#-?*")
    Range("A1:A2").Value = 1.25
    Range("A1:A2").NumberFormat = "0.000"
    Range("D2").Value = Range("A1").Text & "|" & Range("A1:A2").NumberFormat
    Range("A2").NumberFormat = "0.0"
    Range("B1").Formula = "=A1*2"
    Range("D3").Value = CStr(IsNull(Range("A1:A2").NumberFormat)) & "|" & Range("B1").Formula & "|" & CStr(Range("B1").Value2)
    On Error Resume Next
    Dim result As Variant, code As Long
    result = Range("A1:A2").Text
    code = Err.Number
    Err.Clear
    Range("D5").Value = CStr(code) & "|" & CStr(IsNull(result))
    Err.Raise Description:="custom", Number:=vbObjectError + 513, Source:="Probe"
    Dim info As String
    info = CStr(Err.Number) & "|" & Err.Source & "|" & Err.Description
    Err.Clear
    Range("D4").Value = info
End Sub

Private Sub Bump(target As Long, Optional ByVal amount As Long = 3)
    target = target + amount
End Sub
