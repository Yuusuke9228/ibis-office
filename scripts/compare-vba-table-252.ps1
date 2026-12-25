# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory=$true)][string]$Directory)
$base=(Resolve-Path -LiteralPath $Directory -ErrorAction Stop).ProviderPath+'\'
foreach($file in @('tableSource252.xlsx','tableAfter252.xlsx','queryOracle252.xlsx')){
    if(Test-Path ($base+$file)){throw 'Use a fresh test directory'}
}
$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
try {
$x.DisplayAlerts=$false
$b=$x.Workbooks.Add()
$s=$b.Worksheets.Item(1)
$s.Name='Data'
$s.Range('C3').Value2='Team'
$s.Range('D3').Value2='Amount'
$s.Range('C4').Value2='North'
$s.Range('D4').Value2=16
$s.Range('C5').Value2='South'
$s.Range('D5').Value2=9
$t=$s.ListObjects.Add(1,$s.Range('C3:D5'),$null,1)
$t.Name='SalesTable'
$s.Range('H2').Formula='=SUM(SalesTable[Amount])'
$s.Range('H2').Value2
$path=$base+'tableSource252.xlsx'
if(!(Test-Path $path)){$b.SaveAs($path,51)}
$s.Range('C1:D1').Insert(-4121)
$t.Range.Address()
$s.Range('H2').Value2
$s.Range('B4:B6').Insert(-4161)
$t.Range.Address()
$s.Range('H2').Value2
$path=$base+'tableAfter252.xlsx'
if(!(Test-Path $path)){$b.SaveAs($path,51)}
$b.Close($false)
$b=$null
$b=$x.Workbooks.Open(($base+'tableSource252.xlsx'),0,$true)
$b.Queries.Add('ByTeam','let Source = Excel.CurrentWorkbook(){[Name="SalesTable"]}[Content], Pick = Table.FirstN(Source, 1) in Pick') | Out-Null
$b.SaveAs(($base+'queryOracle252.xlsx'),51)
} finally {
if($b){$b.Close($false)}
if(!$x.Workbooks.Count){$x.Quit()} }
