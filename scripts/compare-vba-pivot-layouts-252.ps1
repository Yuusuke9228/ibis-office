# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory)][string]$Directory,[switch]$Prepare,[switch]$AxisOnly)
$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
$failed=0
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    foreach($kind in @('compact','tabular','cross','multi')){
        $file=Join-Path $Directory ($kind+'.xlsx')
        if($Prepare){
            if(Test-Path $file){throw 'Use a fresh directory'}
            $b=$x.Workbooks.Add()
            $s=$b.Worksheets.Item(1)
            $s.Name='Data'
            $data=@('Team','Area','Amount','North','A',2,'North','B',4,'South','A',6,'South','B',8,'West','B',10)
            $i=0
            foreach($c in $s.Range('A1:C6').Cells){if($data[$i] -is [int]){$c.Value2=[double]$data[$i]}else{$c.Value2=[string]$data[$i]};$i++}
            $cache=$b.PivotCaches().Create(1,'Data!R1C1:R6C3')
            $p=$cache.CreatePivotTable($s.Range('J1'),'Totals')
            $p.PivotFields('Team').Orientation=1
            if($kind -ne 'multi'){$p.PivotFields('Area').Orientation=$(if($kind -eq 'cross'){2}else{1})}
            $p.AddDataField($p.PivotFields('Amount'),'Total',-4157) | Out-Null
            if($kind -eq 'multi'){$p.AddDataField($p.PivotFields('Amount'),'Count',-4112) | Out-Null}
            if($kind -eq 'tabular'){$p.RowAxisLayout(1)}
            $b.SaveAs($file,51)
            $b.Close($false)
            $b=$null
            continue
        }
        if ($AxisOnly -and $kind -ne 'cross') {continue}
        $addresses = if ($AxisOnly) { @('K2','L2','K2:L2','K3','K3:L3','J3:L3','K2:K3','K2:L4','J3:K3','J3:K4','J3:M4','J4:K5','J5:M5','K1','K1:L1','K1:M1','K1:K2','L1','K2:K6','J3:J5','J6') } else { @('J2','J3','J2:J3','J2:K2') }
        foreach($address in $addresses){
            $b=$x.Workbooks.Open($file,0,$true)
            $s=$b.Worksheets.Item(1)
            $p=$s.PivotTables('Totals')
            $kind+' '+$address
            $rejected=$false
            try { $s.Range($address).Delete(-4162) | Out-Null }
            catch { if(($_.Exception.HResult -band 65535) -ne 1004){throw}; $rejected=$true }
            $expected=$p.TableRange2.Address()+'|'+(($p.TableRange2.Cells | ForEach-Object {[string]$_.Value2}) -join '|')
            $b.Close($false)
            $b=$null
            $expectedError = if ($AxisOnly) { $address -notin @('K2','L2','J3:L3','J3:K3','J3:K4','J3:M4','J4:K5','J5:M5','K1','K1:L1') } else { $address -eq 'J2:K2' -and $kind -in @('compact','cross') }
            if($rejected -ne $expectedError){throw 'Unexpected Excel rejection status'}
            if($rejected){'PASS 1004';continue}
            $prefix=if ($AxisOnly) {'axis-'} else {'deep-'+$kind+'-'}
            $path=Join-Path $Directory ($prefix+$address.Replace(':','_')+'.xlsx')
            $b=$x.Workbooks.Open($path,0,$true)
            $p=$b.Worksheets.Item(1).PivotTables('Totals')
            $actual=$p.TableRange2.Address()+'|'+(($p.TableRange2.Cells | ForEach-Object {[string]$_.Value2}) -join '|')
            if($actual -cne $expected){$expected;$actual;'FAIL';$failed++}else{'PASS'}
            $b.Close($false)
            $b=$null
        }
    }
    if($failed){throw 'Pivot layout comparison failed'}
} finally {

    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}