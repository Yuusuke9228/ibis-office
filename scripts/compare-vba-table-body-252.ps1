# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory=$true)][string]$Directory)
$base=(Resolve-Path -LiteralPath $Directory -ErrorAction Stop).ProviderPath+'\'
$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    foreach($op in @('insert','delete','empty','col-insert','col-delete','col-error')){
        $b=$x.Workbooks.Open(($base+'tableSource252.xlsx'),0,$true)
        $s=$b.Worksheets.Item(1)
        switch ($op) {
            'insert' { $s.Range('C4:D4').Insert(-4121) | Out-Null }
            'empty' { $s.Range('C4:D5').Delete(-4162) | Out-Null }
            'delete' { $s.Range('C4').Delete(-4162) | Out-Null }
            'col-insert' { $s.Range('D3:D5').Insert(-4161) | Out-Null }
            'col-delete' { $s.Range('C4').Delete(-4159) | Out-Null }
            'col-error' { $s.Range('D4').Delete(-4159) | Out-Null }
        }
        $formula=$s.Range('H2').Formula
        $expected=$s.ListObjects.Item(1).Range.Address()
        $total=$s.Range('H2').Value2
        $values=foreach($c in $s.Range('C3:E6').Cells){[string]$c.Value2}
        $b.Close($false)
        $b=$null
        $file=if($op.StartsWith('col-')){$op}else{'body-'+$op}
        $b=$x.Workbooks.Open(($base+$file+'.xlsx'),0,$true)
        $s=$b.Worksheets.Item(1)
        $s.Calculate()
        $t=$s.ListObjects.Item(1)
        $actual=foreach($c in $s.Range('C3:E6').Cells){[string]$c.Value2}
        $op
        $t.Range.Address()
        $s.Range('H2').Value2
        if ($s.Range('H2').Formula -ne $formula -or $t.Range.Address() -ne $expected -or $t.AutoFilter.Range.Address() -ne $expected -or $s.Range('H2').Value2 -ne $total -or ($actual -join '|') -cne ($values -join '|')){throw 'Table mismatch'}
        $b.Close($false)
        $b=$null
    }
    'PASS Excel '+$x.Version+' build '+$x.Build
} finally {
    if ($b) {$b.Close($false)}
    if (!$x.Workbooks.Count) {$x.Quit()}
}
