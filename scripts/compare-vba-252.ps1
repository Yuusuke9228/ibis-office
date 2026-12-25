# SPDX-License-Identifier: AGPL-3.0-only
# Create independent inputs and an Excel oracle. Never attach to an existing session.
param(
 [Parameter(Mandatory=$true,ParameterSetName='Create')][string]$OutputDirectory,
 [Parameter(Mandatory=$true,ParameterSetName='Verify')][string]$Reopen
)
$ErrorActionPreference='Stop'
if ($Reopen) {
  $bookPath = (Resolve-Path -LiteralPath $Reopen -ErrorAction Stop).ProviderPath
  if ([IO.Path]::GetExtension($bookPath) -ne '.xlsx') {throw 'Expected the generated .xlsx'}
  $x=New-Object -ComObject Excel.Application
  if ($x.Visible -or $x.Workbooks.Count) {throw 'Expected an isolated Excel instance'}
  try {
    $b=$x.Workbooks.Open($bookPath,0,$true)
    try {
      $s=$b.Worksheets.Item('Data')
      $c=$s.Range('C3')
      if (!$c.HasArray -or $c.FormulaArray -ne '=B2:B3*2' -or $s.Range('C2').Value2 -ne 10 -or $c.Value2 -ne 14) {throw 'Array mismatch'}
      $ch=$s.ChartObjects(1).Chart
      if ($ch.ChartTitle.Text -ne 'After' -or $ch.ChartType -ne 51 -or $ch.SeriesCollection().Count -ne 1) {throw 'Chart mismatch'}
      $p=$s.PivotTables('Totals')
      if ($p.GetPivotData('Total').Value2 -ne 12) {throw 'Cached pivot mismatch'}
      if (!$p.RefreshTable() -or $s.Range('K4').Value2 -ne 12 -or $p.GetPivotData('Total').Value2 -ne 12) {throw 'Pivot refresh mismatch'}
      $s.Range('B3').Value2=9.0
      $x.Calculate()
      if ($c.Value2 -ne 18) {throw 'Array recalculation mismatch'}
      'PASS Excel '+$x.Version+' build '+$x.Build+' array 10,14 -> 18 / chart After / pivot 12'
    } finally {$b.Close($false)}
  } finally {if(!$x.Workbooks.Count){$x.Quit()}}
  return
}
$dir = (Resolve-Path -LiteralPath $OutputDirectory -ErrorAction Stop).ProviderPath
foreach ($file in @('source252b.xlsx','result252b.xlsx')) {
    if (Test-Path -LiteralPath (Join-Path $dir $file)) {throw "File already exists: $file"}
}
$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected an isolated Excel instance'}
try {
 $b=$x.Workbooks.Add()
 try {
  $s=$b.Worksheets.Item(1)
  $s.Name='Data'
  'Excel '+$x.Version+' build '+$x.Build
  $s.Range('A1').Value2='Group'
  $s.Range('B1').Value2='Amount'
  $s.Range('A2').Value2='A'
  $s.Range('A3').Value2='B'
  $s.Range('B2').Value2=2.0
  $s.Range('B3').Value2=3.0
  $s.Range('C2:C3').FormulaArray='=B2:B3*2'
  'Array '+$s.Range('C2').Value2+','+$s.Range('C3').Value2
  $s.Range('B3').Value2=7.0
  'Recalc '+$s.Range('C3').Value2
  $s.Range('F2').Value2=42.0
  $s.Range('G2').Value2=99.0
  $null=$s.Range('F2').Insert(-4121)
  'Down '+$s.Range('F3').Value2+','+$s.Range('G2').Value2
  $null=$s.Range('F2').Delete(-4162)
  $null=$s.Range('F2').Insert(-4161)
  'Right '+$s.Range('G2').Value2+','+$s.Range('H2').Value2
  $null=$s.Range('F2').Delete(-4159)
  'Left '+$s.Range('F2').Value2+','+$s.Range('G2').Value2
  $ch=$s.ChartObjects().Add(100,100,300,180).Chart
  $ch.SetSourceData($s.Range('A1:B3'))
  $ch.ChartType=51
  $ch.HasTitle=$true
  $ch.ChartTitle.Text='Before'
  $cache=$b.PivotCaches().Create(1,'Data!R1C1:R3C2')
  $p=$cache.CreatePivotTable($s.Range('J1'),'Totals')
  $p.PivotFields('Group').Orientation=1
  $null=$p.AddDataField($p.PivotFields('Amount'),'Total',-4157)
  $b.SaveAs((Join-Path $dir 'source252b.xlsx'),51)
  $ch.ChartTitle.Text='After'
  'Chart '+$ch.ChartTitle.Text
  $s.Range('B2').Value2=5.0
  'Refresh '+$p.RefreshTable()
  'Sum '+$p.GetPivotData('Total').Value2
  $b.SaveAs((Join-Path $dir 'result252b.xlsx'),51)
 } finally {$b.Close($false)}
} finally {if(!$x.Workbooks.Count){$x.Quit()}}
