# SPDX-License-Identifier: AGPL-3.0-only
# Save an independent Japanese Excel 5.0 example. Requires a Japanese ANSI code page.
param([Parameter(Mandatory=$true)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
$path = [IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $path) { throw 'Use a new output path.' }
$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add(-4167)
    try {
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = '売上'
        $book.Worksheets.Add([Type]::Missing, $sheet).Name = 'Sheet２'
        $sheet.Columns.Item(1).ColumnWidth = 18
        $sheet.Range('A1').Value2 = '品名'
        $sheet.Range('A1:D1').Font.Bold = $true
        $sheet.Range('A1:D1').Interior.Color = 0xCCFFFF
        $sheet.Range('A2').Value2 = 'りんご'
        $sheet.Range('A3').Value2 = 'みかん'
        $sheet.Range('A4').Value2 = '合計'
        $sheet.Range('B2').Value2 = 3.0
        $sheet.Range('B3').Value2 = 10.0
        $sheet.Range('C2').Value2 = 120.5
        $sheet.Range('C3').Value2 = 45.0
        $sheet.Range('D2').Formula = '=B2*C2'
        $sheet.Range('D3').Formula = '=B3*C3'
        $sheet.Range('D4').Formula = '=SUM(D2:D3)'
        $sheet.Range('C2:D4').NumberFormat = '#,##0.00'
        $sheet.Range('D4').Font.Color = 255
        $sheet.Range('A1:D4').Borders.Weight = 2
        $sheet.Range('A5').Value2 = 'りんごとみかん'
        $sheet.Range('A6').Value2 = '右寄せ'
        $sheet.Range('A6').HorizontalAlignment = -4152
        $sheet.Range('A7').Value2 = '折り返して表示する長い文字列'
        $sheet.Range('A7').WrapText = $true
        $sheet.Range('A8').Value2 = 45000.0
        $sheet.Range('A8').NumberFormat = 'yyyy/mm/dd'
        $sheet.Calculate()
        if ($sheet.Range('D4').Value2 -ne 811.5) { throw 'Unexpected total' }
        $book.SaveAs($path, 39)
    } finally { $book.Close($false) }
} finally { $excel.Quit() }
