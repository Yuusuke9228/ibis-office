# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory=$true)][string]$Directory)
$ErrorActionPreference='Stop'
$base=(Resolve-Path -LiteralPath $Directory).ProviderPath
$x=New-Object -ComObject Excel.Application
if ($x.Visible -or $x.Workbooks.Count) {throw 'Expected isolated Excel'}
$b=$null
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    $b=$x.Workbooks.Open((Join-Path $base 'shift-table.xlsx'),0,$true)
    $s=$b.Worksheets.Item(1)
    $t=$s.ListObjects.Item('SalesTable')
    if ($t.Range.Address() -ne '$D$4:$E$6' -or $t.AutoFilter.Range.Address() -ne '$D$4:$E$6' -or $s.Range('H2').Value2 -ne 25) {
        throw 'Shifted table, filter or structured reference mismatch'
    }
    $b.Close($false)
    $b=$null
    $b=$x.Workbooks.Open((Join-Path $base 'shift-pivot.xlsx'),0,$true)
    $s=$b.Worksheets.Item(1)
    $x.CalculateUntilAsyncQueriesDone()
    $p=$s.PivotTables().Item('Totals')
    if ($p.TableRange2.Address() -ne '$K$1:$L$4' -or $s.Range('L4').Value2 -ne 9) {
        throw 'Pivot location or total mismatch'
    }
    $b.Close($false)
    $b=$null
    $b=$x.Workbooks.Open((Join-Path $base 'query252.xlsx'),0,$true)
    $x.CalculateUntilAsyncQueriesDone()
    $q=$b.Queries.Item(1)
    if ($q.Name -cne 'ByTeam' -or $b.Queries.Count -ne 1 -or $q.Formula -notmatch 'SalesTable' -or $q.Formula -notmatch 'Table\.FirstN') {
        throw 'Missing query or unexpected M expression'
    }
    'PASS Excel '+$x.Version+' build '+$x.Build+' table, pivot and ByTeam'
} finally {
    if ($b) {$b.Close($false)}
    if (!$x.Workbooks.Count) {$x.Quit()}
}
