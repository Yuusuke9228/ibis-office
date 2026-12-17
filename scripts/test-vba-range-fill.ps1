# SPDX-License-Identifier: AGPL-3.0-only

# Native counterpart to vba_added_workbook_fill_uses_its_own_cells_and_validates_all_areas_first
# and vba_range_fill_combines_only_aligned_areas_and_leaves_gaps_intact.
$ErrorActionPreference = 'Stop'

function Assert-FillValue($actual, $expected, $label) {
    if (-not [object]::Equals($actual, $expected)) {
        throw "$label expected [$expected], got [$actual]"
    }
    Write-Output "$label = $actual"
}

$excel = New-Object -ComObject Excel.Application
if ($excel.Visible -or $excel.Workbooks.Count -ne 0) {
    throw 'Expected a private empty Excel instance'
}
try {
    $excel.DisplayAlerts = $false
    $caller = $excel.Workbooks.Add(-4167)
    try {
        $now = [DateTime]::Now
        Assert-FillValue ($excel.Wait($now.AddDays(-1))) $true 'wait yesterday'
        Assert-FillValue ($excel.Wait($now)) $true 'wait now'
        $origin = $caller.Worksheets.Item(1)
        $origin.Range('A1').Value2 = 999
        $book = $excel.Workbooks.Add(-4167)
        try {
            $sheet = $book.Worksheets.Item(1)
            $caller.Activate()
            $sheet.Range('A1').Value2 = 21
            $sheet.Range('B1').Formula = '=A1*2'
            $sheet.Range('B1').NumberFormat = '0.00'
            Assert-FillValue ($sheet.Range('A1:B3').FillDown()) $true 'FillDown'
            Assert-FillValue $sheet.Range('B3').Formula '=A3*2' 'relative reference'
            Assert-FillValue $sheet.Range('B3').Value2 ([double]42) 'recalculation'
            Assert-FillValue $sheet.Range('B3').NumberFormat '0.00' 'format'
            Assert-FillValue ($sheet.Range('A3:C3').FillRight()) $true 'FillRight'
            Assert-FillValue ($sheet.Range('C1:C3').FillUp()) $true 'FillUp'
            Assert-FillValue ($sheet.Range('B1:C1').FillLeft()) $true 'FillLeft'
            Assert-FillValue $origin.Range('A1').Value2 ([double]999) 'caller'
            $failure = 0
            try { $null = $sheet.Range('C1,A3:A4').FillDown() }
            catch { $failure = $_.Exception.HResult }
            Assert-FillValue $failure (-2146827284) 'leading boundary'
            Assert-FillValue $sheet.Range('A4').Value2 $null 'no partial write'
            Assert-FillValue ($sheet.Range('A3:A4,C1').FillDown()) $true 'trailing boundary'
            Assert-FillValue $sheet.Range('A4').Value2 ([double]21) 'trailing result'
            $null = $sheet.Range('A1:F6').ClearContents()
            $sheet.Range('A3').Value2 = 3
            $sheet.Range('A4').Value2 = 4
            $sheet.Range('A5').Value2 = 5
            $null = $sheet.Range('A5,A3').FillDown()
            Assert-FillValue $sheet.Range('A4').Value2 ([double]4) 'vertical gap'
            Assert-FillValue $sheet.Range('A5').Value2 ([double]3) 'reverse address order'
            $sheet.Range('A6').Value2 = 6
            $null = $sheet.Range('A3:A4,A6').FillUp()
            Assert-FillValue $sheet.Range('A3').Value2 ([double]6) 'shared lower edge'
            $sheet.Range('A3').Formula = '=A2+1'
            $null = $sheet.Range('D3,A3').FillRight()
            Assert-FillValue $sheet.Range('D3').Formula '=D2+1' 'horizontal reference'
            $sheet.Range('F3').Value2 = 7
            $null = $sheet.Range('C3:D3,F3').FillLeft()
            Assert-FillValue $sheet.Range('C3').Value2 ([double]7) 'shared right edge'
            Assert-FillValue $sheet.Range('E3').Value2 $null 'horizontal gap'
            $null = $sheet.Range('A3,A5,C2').FillDown()
            Assert-FillValue $sheet.Range('A5').Value2 ([double]3) 'unaligned areas'
            # Range.Replace must apply to the range owner even with the caller active.
            $null = $sheet.Range('A1:F6').ClearContents()
            $origin.Range('A1').Value2 = 'alpha'
            $sheet.Range('A1').Value2 = 'Alpha text'
            $sheet.Range('A2').Value2 = 'ALPHA'
            $sheet.Range('C1').Formula = '=1+2'
            $items = $sheet.Range('A1:A2,C1')
            $excel.ReplaceFormat.Font.Bold = $true
            Assert-FillValue ($items.Replace('alpha','new',2,1,$false,$false,$false,$true)) $true 'Replace'
            Assert-FillValue $sheet.Range('A1').Value2 'new text' 'partial replacement'
            Assert-FillValue $sheet.Range('A2').Value2 'new' 'case-insensitive replacement'
            Assert-FillValue $sheet.Range('A2').Font.Bold $true 'replacement style'
            Assert-FillValue $origin.Range('A1').Value2 'alpha' 'caller after replacement'
            Assert-FillValue ($items.Replace('1+2','3+4')) $true 'formula replacement'
            Assert-FillValue $sheet.Range('C1').Value2 ([double]7) 'recalculated replacement'
            # Cross-workbook Range.Sort must reject a foreign key without moving cells.
            $origin.Range('A1').Value2 = 'untouched'
            $sheet.Range('A1').Value2 = 'header'
            $sheet.Range('A2').Value2 = 9
            $sheet.Range('A3').Value2 = 3
            $sheet.Range('B2').Value2 = 'nine'
            $sheet.Range('B3').Value2 = 'three'
            $items = $sheet.Range('A1:B3')
            $missing = [Type]::Missing
            $code = 0
            try {
                $null = $items.Sort($origin.Range('A1'),1,$missing,$missing,$missing,$missing,$missing,1)
            } catch {
                $code = $_.Exception.HResult -band 65535
            }
            Assert-FillValue $code 1004 'foreign key error'
            Assert-FillValue $sheet.Range('A2').Value2 ([double]9) 'failed sort preserves order'
            Assert-FillValue ($items.Sort($sheet.Range('A2'),1,$missing,$missing,$missing,$missing,$missing,1)) $true 'Sort'
            Assert-FillValue $sheet.Range('A1').Value2 'header' 'preserved header'
            Assert-FillValue $sheet.Range('A2').Value2 ([double]3) 'ascending order'
            Assert-FillValue $sheet.Range('B2').Value2 'three' 'adjacent column moved'
            Assert-FillValue $origin.Range('A1').Value2 'untouched' 'caller after sort'
            $null = $sheet.Range('A1:F6').ClearContents()
            $sheet.Range('B2').Value2 = 'Key'
            $sheet.Range('C2').Value2 = 'Price'
            $sheet.Range('B3').Value2 = 'Key'
            $sheet.Range('B4').Value2 = 'KEY'
            $sheet.Range('B5').Value2 = 'Next'
            $sheet.Range('C3').Value2 = 5
            $sheet.Range('C4').Value2 = 6
            $sheet.Range('C5').Value2 = 7
            $items = $sheet.Range('B2:C5')
            $code = 0
            try {
                $null = $items.RemoveDuplicates(3,1)
            } catch {
                $code = $_.Exception.HResult -band 65535
            }
            Assert-FillValue $code 1004 'invalid column index'
            Assert-FillValue $sheet.Range('C4').Value2 ([double]6) 'invalid index preserves data'
            $null = $items.RemoveDuplicates(1,1)
            Assert-FillValue $sheet.Range('C2').Value2 'Price' 'duplicate header preserved'
            Assert-FillValue $sheet.Range('C3').Value2 ([double]5) 'duplicate first match'
            Assert-FillValue $sheet.Range('C4').Value2 ([double]7) 'duplicate compaction'
            Assert-FillValue $sheet.Range('C5').Value2 $null 'duplicate tail cleared'

            $null = $sheet.Range('A1:F6').ClearContents()
            $sheet.Range('A1').Value2 = 10
            $sheet.Range('B1').Value2 = 20
            $null = $sheet.Range('A1').Insert(-4161)
            Assert-FillValue $sheet.Range('A1').Value2 $null 'inserted cell'
            Assert-FillValue $sheet.Range('B1').Value2 ([double]10) 'right shift'
            Assert-FillValue $sheet.Range('C1').Value2 ([double]20) 'right shift tail'
            $null = $sheet.Range('A1').Delete(-4159)
            $null = $sheet.Range('A1').EntireRow.Insert()
            Assert-FillValue $sheet.Range('A1').Value2 $null 'inserted row'
            Assert-FillValue $sheet.Range('A2').Value2 ([double]10) 'row shift'
            $null = $sheet.Range('A1').EntireRow.Delete()
            $null = $sheet.Range('A1').EntireColumn.Insert()
            Assert-FillValue $sheet.Range('B1').Value2 ([double]10) 'column shift'
            Assert-FillValue $sheet.Range('C1').Value2 ([double]20) 'column shift tail'
            $null = $sheet.Range('A1').EntireColumn.Delete()
            Assert-FillValue $sheet.Range('A1').Value2 ([double]10) 'first restored'
            Assert-FillValue $sheet.Range('B1').Value2 ([double]20) 'second restored'
            Assert-FillValue $origin.Range('A1').Value2 'untouched' 'caller after shifts'

            # Create the consumer before the intermediate and source books.
            $middle = $excel.Workbooks.Add(-4167)
            try {
                $source = $excel.Workbooks.Add(-4167)
                try {
                    $x = $source.Worksheets.Item(1)
                    $y = $middle.Worksheets.Item(1)
                    $relative = $x.Range('C3:D4,F7')
                    Assert-FillValue ($relative.Range('C3,E5').Address()) '$E$5,$G$7' 'relative union'
                    Assert-FillValue ($relative.Range('A1', $x.Range('E5')).Address()) '$C$3:$G$7' 'relative mixed endpoints'
                    Assert-FillValue ($relative.Range('A1', 'B2').Address()) '$C$3:$D$4' 'relative rectangle'
                    $relative.Range('B2').Value2 = 42
                    Assert-FillValue $x.Range('D4').Value2 ([double]42) 'relative destination'
                    $x.Range('D4').ClearContents() | Out-Null
                    $x.Range('N4').Formula2 = '=SEQUENCE(2,2)'
                    Assert-FillValue ($x.Range('N4#').Address()) '$N$4:$O$5' 'external spill'
                    Assert-FillValue ($x.Range('M3').Range('N4#').Address()) '$Z$6:$AA$7' 'resolve spill before offset'
                    Assert-FillValue ($x.Range('M3').Range('N4#:O5').Address()) '$Z$6:$AA$7' 'relative spill endpoint'
                    foreach ($addr in @('B2#', 'N4:O5#')) {
                        $number = 0
                        try { $null = $x.Range('M3').Range($addr) }
                        catch [System.Runtime.InteropServices.COMException] { $number = $_.Exception.HResult -band 65535 }
                        Assert-FillValue $number 1004 "invalid relative spill $addr"
                    }
                    $x.Range('N4').ClearContents() | Out-Null
                    $origin.Range('A1').Value2 = 2
                    $x.Range('A1').Value2 = 7
                    $y.Range('A1').Formula = ('=[' + $source.Name + ']' + $x.Name + '!A1*2')
                    $sheet.Range('A1').Formula = ('=[' + $middle.Name + ']' + $y.Name + '!A1+1')
                    $sheet.Range('B1').Formula = '=A1*3'
                    Assert-FillValue $y.Range('A1').Value2 ([double]14) 'middle workbook'
                    Assert-FillValue $sheet.Range('A1').Value2 ([double]15) 'linked destination'
                    Assert-FillValue $sheet.Range('B1').Value2 ([double]45) 'local dependent'
                    $x.Range('C1').Formula = ('=[' + $book.Name + ']' + $sheet.Name + '!B1+2')
                    Assert-FillValue $x.Range('C1').Value2 ([double]47) 'return link without a cell cycle'
                    $x.Range('A1').Value2 = 4
                    Assert-FillValue $y.Range('A1').Value2 ([double]8) 'updated middle workbook'
                    Assert-FillValue $sheet.Range('B1').Value2 ([double]27) 'updated destination'
                    $x.Range('A1').Formula = ('=[' + $caller.Name + ']' + $origin.Name + '!A1+1')
                    $caller.Activate()
                    $origin.Range('A1').Value2 = 10
                    Assert-FillValue $sheet.Range('B1').Value2 ([double]69) 'automatic across four books'
                    Assert-FillValue $x.Range('C1').Value2 ([double]71) 'automatic return link'
                    $excel.CalculateFull()
                    Assert-FillValue $x.Range('C1').Value2 ([double]71) 'recalculated return link'
                    Assert-FillValue $x.Range('A1').Value2 ([double]11) 'source after full calculation'
                    Assert-FillValue $sheet.Range('B1').Value2 ([double]69) 'full across four books'
                    $sheet.Range('H1').Value2 = 2
                    $x.Range('B1').Formula2 = ('=SEQUENCE([' + $sheet.Parent.Name + ']' + $sheet.Name + '!H1)')
                    $sheet.Range('I1').Formula = ('=[' + $source.Name + ']' + $x.Name + '!B3+10')
                    Assert-FillValue $sheet.Range('I1').Value2 ([double]10) 'empty spill tail'
                    $sheet.Range('H1').Value2 = 3
                    Assert-FillValue $sheet.Range('I1').Value2 ([double]13) 'expanded spill tail'
                    $sheet.Range('H1').Value2 = 1
                    Assert-FillValue $sheet.Range('I1').Value2 ([double]10) 'cleared spill tail'
                    $excel.Iteration = $true
                    $excel.MaxIterations = 100
                    $excel.MaxChange = 0.00000001
                    $sheet.Range('K1').Formula = ('=([' + $source.Name + ']' + $x.Name + '!K1+8)/2')
                    $x.Range('K1').Formula = ('=([' + $sheet.Parent.Name + ']' + $sheet.Name + '!K1+2)/2')
                    Assert-FillValue ([math]::Round($sheet.Range('K1').Value2, 6)) ([double]6) 'circular consumer'
                    Assert-FillValue ([math]::Round($x.Range('K1').Value2, 6)) ([double]4) 'circular source'
                    $x.Range('K1').ClearContents() | Out-Null
                    $sheet.Range('K1').ClearContents() | Out-Null
                    $sheet.Range('K1').Formula2 = ('=SEQUENCE(2,1,([' + $source.Name + ']' + $x.Name + '!K1+6)/2,1)')
                    $x.Range('K1').Formula = ('=([' + $sheet.Parent.Name + ']' + $sheet.Name + '!K2+2)/2')
                    $excel.Calculate()
                    Assert-FillValue ([math]::Round($sheet.Range('K1').Value2, 6)) ([double]5) 'iterative spill anchor'
                    Assert-FillValue ([math]::Round($sheet.Range('K2').Value2, 6)) ([double]6) 'iterative spill tail'
                    Assert-FillValue ([math]::Round($x.Range('K1').Value2, 6)) ([double]4) 'iterative spill consumer'

                } finally {
                    $source.Close($false)
                }
            } finally {
                $middle.Close($false)
            }
        } finally {
            $book.Close($false)
        }
    } finally {
        $caller.Close($false)
    }
} finally {
    if ($excel.Workbooks.Count -eq 0) { $excel.Quit() }
}
