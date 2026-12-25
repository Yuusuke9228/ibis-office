# SPDX-License-Identifier: AGPL-3.0-only
# Open the output of shell::issue252_chart_catalog in an isolated Excel instance.
param([Parameter(Mandatory=$true)][string]$Workbook)
$path=(Resolve-Path -LiteralPath $Workbook -ErrorAction Stop).ProviderPath
if ([IO.Path]::GetExtension($path) -ne '.xlsx') {throw 'Use the generated XLSX'}
$ErrorActionPreference='Stop'
$types=@(51,52,53,54,55,56,-4100,57,58,59,60,61,62,4,63,64,-4101,1,76,77,-4098,78,79,5,-4102,-4120,-4169,72,74,15,-4151,82,68,71,88,89,90,91,83,84,85,86,113,114,115,119,118,122,123,121,117,120,65,66,67,69,70,73,75,80,81,87,92,93,94,95,96,97,98,99,100,101,102,103,104,105,106,107,108,109,110,111,112,140)
$combos=@{113='51/1,51/1,4/1';114='51/1,51/1,4/2';115='76/1,76/1,51/1'}
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected isolated Excel'}
$b=$null
try {
    $b=$x.Workbooks.Open($path,0,$true)
    $charts=$b.Worksheets.Item(1).ChartObjects()
    if($charts.Count -ne $types.Count){throw 'Chart count mismatch'}
    # ChartEx objects can report Index = 0. Use the collection order.
    $i=0
    foreach($obj in $charts){
        $expected=$types[$i]
        $i++
        if($combos.ContainsKey($expected)){
            $actual=foreach($s in $obj.Chart.SeriesCollection()){([string]$s.ChartType)+'/'+$s.AxisGroup}
            if(($actual -join ',') -ne $combos[$expected]){throw ('Unexpected series or axes for '+$expected)}
        } elseif($obj.Chart.ChartType -ne $expected){throw ('Unexpected chart type for '+$expected)}
    }
    'PASS Excel '+$x.Version+' build '+$x.Build+' charts '+$charts.Count
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
