Attribute VB_Name = "ExcelParitySuite"
Option Explicit

Private scalarValue As Long

' Import the companion .bas modules into a disposable workbook.
' Call one case at a time from the Immediate window.
Public Sub RunExcelParity(ByVal caseName As String)
    Debug.Print "begin", caseName
    Select Case LCase$(caseName)
        Case "collection"
            CollectionParityProbe.CollectionParity
        Case "language"
            LanguageParityProbe.LanguageParity
        Case "error-line"
            ErrorLineProbe.ErrorLineParity
        Case "byref"
            ByRefArrayElementProbe.ArrayElementRefs
        Case "scalar-byval-and-week"
            ProbeScalarAndWeek
        Case "arrays"
            WorksheetArrayParityProbe.WorksheetArrayParity
        Case "value-text"
            WorksheetValueTextProbe.VerifyVbaValueStrings
        Case "array-value-text"
            WorksheetValueTextProbe.VerifyVbaArrayValueStrings
        Case "dates"
            WorksheetDatesParityProbe.WorksheetDatesParity
        Case "fixed-point"
            FixedPointProbe.FixedPointParity
        Case "floating-assignment"
            FixedPointProbe.FloatingAssignmentParity
        Case "finance"
            FinancialParityProbe.FinancialParity
        Case "finance-errors"
            FinancialParityProbe.FinancialEdges
        Case "hijri"
            HijriParityProbe.HijriParity
        Case "range"
            WorksheetRangeParityProbe.WorksheetRangeParity
        Case "range-end"
            WorksheetRangeParityProbe.WorksheetRangeEndParity
        Case "range-sort"
            WorksheetRangeParityProbe.WorksheetRangeSortParity
        Case "union"
            WorksheetUnionParityProbe.WorksheetUnionParity
            Debug.Print Range("A2").Value2, Range("B2").Value2, Range("C2").Value2, Range("D2").Value2
        Case "find"
            WorksheetFindParityProbe.WorksheetFindParity
        Case "find-width"
            WorksheetFindParityProbe.WorksheetFindWidthParity
        Case "selection"
            ProbeSelection
        Case "worksheet-structure"
            WorksheetStructureProbe.WorksheetStructureParity
        Case "range-calculation"
            WorksheetCalculateRangeProbe.WorksheetCalculateRangeParity
        Case "calculation"
            WorksheetEventsParityProbe.PrepareCalculationParity
            WorksheetEventsParityProbe.WorksheetCalculationParity
        Case Else
            Err.Raise 5, "ExcelParitySuite", "Unknown comparison case: " & caseName
    End Select
    Debug.Print "end", caseName
End Sub

Private Sub ProbeScalarAndWeek()
    scalarValue = 7
    PrintScalar scalarValue, ChangeScalar()
    scalarValue = 8
    PrintScalar copy:=scalarValue, later:=ChangeScalar()
    scalarValue = 9
    PrintScalar later:=ChangeScalar(), copy:=scalarValue
    scalarValue = 10
    PrintScalarRef target:=scalarValue, later:=ChangeScalar()
    Debug.Print scalarValue

    Dim d As Date, offset As Long
    For offset = 0 To 4
        d = DateAdd("d", offset, #12/28/2003#)
        Debug.Print DatePart("ww", d, vbMonday, vbFirstFourDays), Format$(d, "ww", vbMonday, vbFirstFourDays)
    Next offset
    Debug.Print DatePart("ww", #12/29/1851#, vbMonday, vbFirstFourDays), DatePart("ww", #12/29/1856#, vbMonday, vbFirstFourDays)
End Sub

Private Sub PrintScalar(ByVal copy As Long, ByVal later As Long)
    Debug.Print copy, later, scalarValue
End Sub

Private Sub PrintScalarRef(ByRef target As Long, ByVal later As Long)
    PrintScalar target, later
    target = target + 1
End Sub

Private Function ChangeScalar() As Long
    scalarValue = 42
    ChangeScalar = 99
End Function

Private Sub ProbeSelection()
    Dim previousEvents As Boolean
    previousEvents = Application.EnableEvents
    On Error GoTo RestoreEvents
    Application.EnableEvents = False
    Range("A10").Select
    Range("A1:A3").ClearContents
    Application.EnableEvents = True
    Union(Range("B3"), Range("D5")).Select
    Debug.Print "selection", Range("A1").Value2, Range("A2").Value2, Range("A3").Value2
    Range("F8").Select
    Debug.Print "selection-single", Range("A1").Value2, Application.EnableEvents
    Range("F9").Select
    Debug.Print "selection-suppressed", Range("A1").Value2
RestoreEvents:
    Application.EnableEvents = previousEvents
    If Err.Number <> 0 Then Debug.Print "event error", Err.Number, Err.Description
End Sub
