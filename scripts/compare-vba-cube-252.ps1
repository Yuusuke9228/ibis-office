# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
# Pass a private scratch directory. Run again with -Reopen after the Rust export.
param([Parameter(Mandatory=$true)][string]$Directory, [switch]$Reopen)
$folder = (Resolve-Path -LiteralPath $Directory -ErrorAction Stop).Path + '\'
$destination = if ($Reopen) {'cube-excel.xlsx'} else {'cube321.xlsx'}
if(Test-Path -LiteralPath ($folder+$destination)){throw 'Use a new output path'}
if ($Reopen) {
    $ErrorActionPreference='Stop'
    $x=New-Object -ComObject Excel.Application
    if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
    $b=$null
    try {
        $x.DisplayAlerts=$false
        $x.AutomationSecurity=3
        $b=$x.Workbooks.Open(($folder+'cube-out.xlsx'),0,$true)
        $s=$b.Worksheets.Item(1)
        $pt=$s.PivotTables('CubeTest')
        if(!$pt.PivotCache().OLAP -or $pt.CubeFields.Count -ne 5 -or $pt.CubeFields.Item(5).Caption -ne 'Total' -or $pt.CubeFields.Item('[IbisRows].[Region]').Orientation -ne 1 -or $s.Range('F4').Value2 -ne 16 -or $s.Range('A10').Value2 -ne 252){throw 'OLAP roundtrip mismatch'}
        $m=$pt.CubeFields.Item(5).Name
        if($pt.GetPivotData($m).Value2 -ne 16 -or $pt.GetPivotData($m,'Region','East').Value2 -ne 7 -or $pt.GetPivotData($m,'[IbisRows].[Region]','[IbisRows].[Region].&[West]').Value2 -ne 9){throw 'GetPivotData mismatch'}
        'PASS roundtrip '+$x.Version+' build '+$x.Build
        $b.SaveCopyAs($folder+'cube-excel.xlsx')
    } finally {
        if($b){$b.Close($false)}
        if(!$x.Workbooks.Count){$x.Quit()}
    }
    'DONE'
    return
}
$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    $b=$x.Workbooks.Add()
    $s=$b.Worksheets.Item(1)
    $s.Name='Source'
    $s.Range('A1').Value2='Region'
    $s.Range('B1').Value2='Amount'
    $s.Range('A2').Value2='East'
    $s.Range('B2').Value2=7
    $s.Range('A3').Value2='West'
    $s.Range('B3').Value2=9
    $t=$s.ListObjects.Add(1,$s.Range('A1:B3'),$null,1)
    $t.Name='IbisRows'
    $file=Join-Path $env:TEMP ('olap-'+[guid]::NewGuid().ToString()+'.xlsx')
    $b.SaveAs($file,51)
    $normal=$b.PivotCaches().Create(1,'IbisRows')
    if ($normal.OLAP) {throw 'Unexpected OLAP flag'}
    $b.Model.Initialize()
    'Model initialized'
    $conn=$b.Connections.Add2('WorksheetConnection_IbisRows','','WORKSHEET;'+$file,'IbisRows',7,$true,$false)
    $conn.Refresh()
    $cache=$b.PivotCaches().Create(2,$b.Model.DataModelConnection,6)
    if (!$cache.OLAP) {throw 'Expected OLAP'}
    $pt=$cache.CreatePivotTable($s.Range('E1'),'CubeTest')
    $pt.CubeFields.Item('[IbisRows].[Region]').Orientation=1
    $pt.AddDataField($pt.CubeFields.GetMeasure('[IbisRows].[Amount]',-4157,'Total')) | Out-Null
    'Fields '+$pt.CubeFields.Count
    foreach($f in $pt.CubeFields){$f.Name+'|'+$f.Caption+'|'+$f.CubeFieldType+'|'+$f.Orientation}
    $pt.TableRange1.Address()
    foreach($c in $pt.TableRange1.Cells){$c.Address()+': '+$c.Value2}
    if($pt.CubeFields.Count -ne 5 -or $s.Range('F4').Value2 -ne 16){throw 'Unexpected data model'}
    $b.SaveCopyAs($folder+'cube321.xlsx')
    'PASS'
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
    if($file -and (Test-Path $file)){Remove-Item -LiteralPath $file}
}
'DONE'
