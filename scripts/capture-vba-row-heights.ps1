# SPDX-License-Identifier: AGPL-3.0-only
# Generate independent row-fit measurements in a disposable Windows Excel instance.
param([Parameter(Mandatory=$true)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if (Test-Path -LiteralPath $OutputPath) { throw 'Choose a new output path' }
# Record the device resolution together with the point values.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public class ExcelWindow {
    [DllImport("user32.dll")]
    public static extern uint GetDpiForWindow(IntPtr hwnd);
}
'@
$excel = New-Object -ComObject Excel.Application
if ($excel.Visible -or $excel.Workbooks.Count) { throw 'Expected a private empty Excel instance' }
try {
    $book = $excel.Workbooks.Add(-4167)
    try {
        $excel.ScreenUpdating = $false
        $sheet = $book.Worksheets.Item(1)
        $sheet.Columns.Item(1).ColumnWidth = 24
        $excel.ActiveWindow.Zoom = 100
        $px = [ExcelWindow]::GetDpiForWindow([IntPtr]$excel.Hwnd)
        if ($px -le 0) { throw 'Excel window resolution unavailable' }
        Write-Output "Screen pixels per inch: $px"
        $samples = @('A','012345','Excel','2026-12-21','WWW iii','Report 01','あ','アイ','カタカナ','あいうえお','東京','売上計画')
        $angles = @(0,1,-1,15,-15,30,-30,45,-45,60,-60,90,-90,-4166)
        $fonts = @('Meiryo UI','メイリオ','Calibri','Arial','Segoe UI','游ゴシック','游明朝','ＭＳ Ｐゴシック')
        $lines = [Collections.Generic.List[string]]::new()
        $lines.Add("# Excel $($excel.Version) build $($excel.Build), AutoFit, ColumnWidth 24, $px dpi")
        $lines.Add("font`tsize`tangle`twrap`ttext`theight_pt")
        $values = [object[,]]::new($samples.Count,1)
        for ($i=0; $i -lt $samples.Count; $i++) { $values[$i,0] = $samples[$i] }
        $cells = $sheet.Range("A1:A$($samples.Count)")
        $cells.NumberFormat = '@'
        $cells.Value2 = $values
        foreach ($font in $fonts) {
            $cells.Font.Name = $font
            foreach ($size in 11,12,14,16) {
                $cells.EntireRow.Font.Name = $font
                $cells.EntireRow.Font.Size = $size
                $cells.Font.Size = $size
                foreach ($angle in $angles) {
                    $cells.Orientation = $angle
                    foreach ($wrap in 0,1) {
                        $cells.WrapText = [bool]$wrap
                        $null = $cells.EntireRow.AutoFit()
                        for ($i=0; $i -lt $samples.Count; $i++) {
                            $cell = $cells.Item($i+1,1)
                            $height = $cell.Height
                            if ($height -le 0 -or $cell.Value2 -cne $samples[$i]) { throw "Invalid measurement at $i" }
                            $lines.Add("$font`t$size`t$angle`t$wrap`t$($samples[$i])`t$height")
                        }
                    }
                }
            }
        }
        $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($lines -join "`n") + "`n")
        $output = [IO.File]::Open($OutputPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
        try { $output.Write($bytes, 0, $bytes.Length) } finally { $output.Dispose() }
        Write-Output "$($lines.Count-2) rows"
    } finally { $book.Close($false) }
} finally {
    if ($excel.Workbooks.Count -eq 0) { $excel.Quit() }
}
