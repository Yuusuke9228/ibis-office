Attribute VB_Name = "WorkbookChartApiParity"
Option Explicit

Public Sub ProbeWorkbookChartApi()
    If Range("H1").Value2 = "Complete" Then Exit Sub

    Range("A1").Value2 = 2
    Range("A2").Value2 = 16
    Range("A3").Value2 = 64
    Dim frame As ChartObject, plot As Chart, part As Object
    Set frame = ActiveSheet.ChartObjects.Add(12, 160, 300, 200)
    Set plot = frame.Chart
    plot.ChartType = xlColumnClustered
    plot.SetSourceData Source:=Range("A1:A3")
    plot.HasLegend = True
    plot.HasTitle = True
    plot.ChartTitle.Text = "Revenue"

    Set part = plot.Evaluate("Legend")
    Range("H2").Value2 = (part Is plot.Legend)
    Set part = plot.[Plot Area]
    Range("H3").Value2 = (part Is plot.PlotArea)
    Set part = plot.[Series 1]
    Range("H4").Value2 = (part Is plot.SeriesCollection(1))

    plot.Legend.Font.Name = "Arial"
    plot.Legend.Font.Size = 13
    plot.ChartTitle.Font.Bold = True
    Range("H5").Value2 = plot.[Legend].Font.Name
    Range("H6").Value2 = plot.Legend.Font.Size
    Range("H7").Value2 = plot.ChartTitle.Font.Bold

    plot.HasAxis(xlValue, xlPrimary) = False
    Range("H8").Value2 = plot.HasAxis(xlValue, xlPrimary)
    Range("H9").Value2 = plot.HasAxis(xlCategory, xlPrimary)
    plot.HasAxis(xlValue, xlPrimary) = True
    Range("H10").Value2 = plot.HasAxis(xlValue, xlPrimary)

    Application.StatusBar = "Parity check"
    Range("H11").Value2 = Application.StatusBar
    Application.StatusBar = False
    Range("H12").Value2 = Application.StatusBar
    Range("H1").Value2 = "Complete"
End Sub
