# SPDX-License-Identifier: AGPL-3.0-only
# Run prepare-editing-captures.py first. Output stays under target for review.
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path "$PSScriptRoot\..\target\excel-fixtures").Path
$cases = Get-Content -Raw "$root\cases.json" | ConvertFrom-Json
$excel = New-Object -ComObject Excel.Application
if ($excel.Visible -or $excel.Workbooks.Count -ne 0) {
    throw 'Expected a private empty Excel instance'
}
$books = @{}
try {
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    foreach ($v in 1,2) {
        $book = $excel.Workbooks.Open("$root\v$v.xlsx", 0, $true)
        $books[$v] = $book
        $probe = $book.Worksheets.Item(1).Range('A1')
        $probe.Formula2 = '=LEN(UNICHAR(128512))'
        if ($probe.Value2 -ne (3-$v)) { throw "Unexpected compatibility $v -> $($probe.Text)" }
        "Excel $($excel.Version) build $($excel.Build) version $v length $($probe.Text)"
    }
    # Probe invalid week selectors before valid selectors can populate
    # Excel's calculation cache. Preserve the original row numbers.
    foreach ($group in ($cases.PSObject.Properties | Sort-Object { $_.Name -ne 'week-return-types' })) {
        $key = $group.Name
        $pair = $key -match '^(dynamic|compatibility|unique|week|day)'
        $lines = @("formula" + $(if ($key -eq 'compatibility-toggle') {"`ttype"}) + "`tresult" + $(if ($pair) {"`tchanged"}))
        $indices = 1..$group.Value.Count
        if ($key -eq "week-return-types") { [array]::Reverse($indices) }
        foreach ($row in $indices) {
            $formula = $group.Value[$row-1]
            $fields = @($formula)
            if ($key -eq 'compatibility-toggle') {
                $fields += $(if ($formula -match '^(MID|REPLACE)') {'T'} else {'N'})
            }
            foreach ($i in 1..(1 + [int]$pair)) {
                $version = if ($key -like "compatibility-*") { $i } else { 1 }
                $sheet = $books[$version].Worksheets.Item(1)
                if ($key -ne "week-return-types") { $sheet.Range('A1:L32').ClearContents() | Out-Null }
                $sheet.Range('A1:L32').ColumnWidth = 24
                $cell = $sheet.Range('E5')
                if ($key -eq "week-return-types") { $cell = $sheet.Range("A$row") }
                switch -Regex ($key) {
                    '^dynamic' {
                        $sheet.Range('A1').Value2 = [double]$(if ($key -eq 'dynamic-reference') {4-$i} else {2*$i-1})
                        $sheet.Range('B2').Formula2 = '=SEQUENCE(A1)'
                    }
                    '^day' {
                        $sheet.Range('B1').Formula2 = "=DATE($(2018+$i),1,1)"
                        $sheet.Range('C1').Formula2 = "=DATE($(2019+$i),1,1)"
                    }
                    '^week' { $sheet.Range('B1').Formula2 = "=DATE(2021,1,$(3*$i-2))" }
                    '^unique' {
                        $sheet.Range('A1:C3').Formula2 = '=IF(ROW()=2,2,1)*IF(COLUMN()=2,10,1)'
                        if ($i -eq 2) { $sheet.Range('C3').Value2 = 3 }
                    }
                    '^map' { $sheet.Range('J10').Value2 = 5 }
                    '^isomitted' { $sheet.Range('A2').Value2 = 7 }
                }
                $cell.ClearContents() | Out-Null
                $cell.Formula2 = "=$formula"
                $excel.CalculateFull()
                $area = $cell
                if ($cell.HasSpill) { $area = $cell.SpillingToRange }
                $rows = foreach ($r in 1..$area.Rows.Count) {
                    $values = foreach ($c in 1..$area.Columns.Count) {
                        $sheet.Cells.Item([int]($cell.Row+$r-1),[int]($cell.Column+$c-1)).Text
                    }
                    $values -join ','
                }
                $fields += ($rows -join ';')
            }
            $lines += $fields -join "`t"
        }
        if ($key -eq "week-return-types") { [array]::Reverse($lines, 1, $lines.Count-1) }
        [IO.File]::WriteAllLines("$root\xlsx-$key.tsv", [string[]]$lines, [Text.UTF8Encoding]::new($false))
        "$key $($lines.Count - 1)"
    }
} finally {
    foreach ($book in $books.Values) { $book.Close($false) }
    $excel.Quit()
}
