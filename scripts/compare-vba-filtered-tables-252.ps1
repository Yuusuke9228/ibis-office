# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory)][string]$Directory, [switch]$Prepare)
$ErrorActionPreference='Stop'
function Snapshot($s) {
    $s.Calculate()
    $t=$s.ListObjects.Item(1)
    $t.Range.Address()
    $t.AutoFilter.Range.Address()
    $s.Range('H2').Formula
    $s.Range('H2').Value2
    foreach($c in $s.Range('C3:E7').Cells){ [string]$c.Value2 }
    foreach($row in 4..7){ $s.Rows.Item($row).Hidden }
    foreach($f in $t.AutoFilter.Filters){ $f.On; if($f.On){$f.Criteria1; if($f.Operator -in @(1,2)){$f.Operator; $f.Criteria2}} }
}
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    foreach($kind in @('plain','filter')){
        $source=Join-Path $Directory "sales267$kind.xlsx"
        if($Prepare){
            if(Test-Path -LiteralPath $source){throw 'Use an empty output directory with tableSource252.xlsx'}
            $b=$x.Workbooks.Open((Join-Path $Directory 'tableSource252.xlsx'),0,$true)
            $t=$b.Worksheets.Item(1).ListObjects.Item(1)
            $t.ShowTotals=$true
            $t.ListColumns.Item(2).TotalsCalculation=1
            if($kind -eq 'filter'){$t.Range.AutoFilter(1,'North') | Out-Null}
            $b.SaveAs($source,51)
            $b.Close($false)
            $b=$null
            continue
        }
        if($kind -eq 'plain'){
            $b=$x.Workbooks.Open($source,0,$true)
            $s=$b.Worksheets.Item(1)
            $s.Range('C3:D6').AutoFilter(1,'North') | Out-Null
            $rejected=$false
            try { $s.Range('D3:D6').Insert(-4161) | Out-Null }
            catch { if(($_.Exception.HResult -band 65535) -ne 1004){throw}; $rejected=$true }
            if(!$rejected){throw 'Expected 1004 on a fresh filter'}
            $expected=Snapshot $s
            $b.Close($false)
            $b=$null
            $b=$x.Workbooks.Open((Join-Path $Directory 'live-filter.xlsx'),0,$true)
            $actual=Snapshot ($b.Worksheets.Item(1))
            if(($expected -join '|') -cne ($actual -join '|')){
                $expected -join '|'
                $actual -join '|'
                throw 'Mismatch on freshly filtered table'
            }
            $b.Close($false)
            $b=$null
            'PASS fresh filter and 1004'
            $b=$x.Workbooks.Open($source,0,$true)
            $s=$b.Worksheets.Item(1)
            $s.Range('C3:D6').AutoFilter(1,'N*') | Out-Null
            $s.Range('C3:D6').AutoFilter(2,'>=10',1,'<20') | Out-Null
            $expected=Snapshot $s
            $b.Close($false)
            $b=$null
            $b=$x.Workbooks.Open((Join-Path $Directory 'multi-filter.xlsx'),0,$true)
            $actual=Snapshot ($b.Worksheets.Item(1))
            if(($expected -join '|') -cne ($actual -join '|')){
                $expected -join '|'
                $actual -join '|'
                throw 'Mismatch on two filters'
            }
            $b.Close($false)
            $b=$null
            'PASS multiple filters'
        }
        foreach($op in @('drop','ref','insert','down','up')){
            $b=$x.Workbooks.Open($source,0,$true)
            $s=$b.Worksheets.Item(1)
            $reject=$kind -eq 'filter' -and $op -in @('up','down')
            try {
                switch ($op) {
                    'drop' {$s.Range('C4').Delete(-4159) | Out-Null}
                    'ref' {$s.Range('D4').Delete(-4159) | Out-Null}
                    'insert' {$s.Range('D3:D6').Insert(-4161) | Out-Null}
                    'down' {$s.Range('C4:D4').Insert(-4121) | Out-Null}
                    'up' {$s.Range('C4:D4').Delete(-4162) | Out-Null}
                }
            } catch {
                if(!$reject -or ($_.Exception.HResult -band 65535) -ne 1004){throw}
                $b.Close($false)
                $b=$null
                "PASS $kind $op 1004"
                continue
            }
            if($reject){throw "Expected 1004 for $kind $op"}
            $expected=Snapshot $s
            $b.Close($false)
            $b=$null
            $b=$x.Workbooks.Open((Join-Path $Directory "totals-$kind-$op.xlsx"),0,$true)
            $actual=Snapshot ($b.Worksheets.Item(1))
            if(($expected -join '|') -cne ($actual -join '|')){
                $expected -join '|'
                $actual -join '|'
                throw "Mismatch $kind $op"
            }
            "PASS $kind $op"
            $b.Close($false)
            $b=$null
        }
    }
    "PASS Excel "+$x.Version+" build "+$x.Build
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
