# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory)][string]$Directory)
$ErrorActionPreference='Stop'
function Snapshot($s) {
    $p=$s.PivotTables('Totals')
    $p.TableRange2.Address()
    foreach($cell in $s.Range('J1:K5').Cells){[string]$cell.Value2}
}
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    foreach($address in @('J2','J3')){
        foreach($last in @(3,5)){
            $b=$x.Workbooks.Open((Join-Path $Directory 'source252b.xlsx'),0,$true)
            $s=$b.Worksheets.Item(1)
            if($last -eq 3){
                $s.Range($address).Delete($(if($address -eq 'J2'){-4162}else{-4159})) | Out-Null
            }else{
                $s.Range($address).Insert($(if($address -eq 'J2'){-4121}else{-4161})) | Out-Null
            }
            $expected=Snapshot $s
            $b.Close($false)
            $b=$null
            $file="pivot-item-$address-$last.xlsx"
            $file
            $b=$x.Workbooks.Open((Join-Path $Directory $file),0,$true)
            $s=$b.Worksheets.Item(1)
            $actual=Snapshot $s
            if(($actual -join '|') -cne ($expected -join '|')){
                $expected -join '|'
                $actual -join '|'
                throw 'Pivot item mismatch'
            }
            $b.Close($false)
            $b=$null
            "PASS $file"
        }
    }
    'PASS Excel '+$x.Version+' build '+$x.Build
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
