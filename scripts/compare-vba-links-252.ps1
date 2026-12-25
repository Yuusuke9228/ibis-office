# SPDX-License-Identifier: AGPL-3.0-only
param([Parameter(Mandatory=$true)][string]$OutputDirectory)
$dir=(Resolve-Path -LiteralPath $OutputDirectory -ErrorAction Stop).ProviderPath
$ErrorActionPreference='Stop'
foreach($file in @('peer252.xlsx','linked252.xlsx')){ if(Test-Path -LiteralPath (Join-Path $dir $file)){throw 'Choose an empty directory'} }
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected isolated Excel'}
$a=$null
$b=$null
try {
    $a=$x.Workbooks.Add()
    $a.Worksheets.Item(1).Name='Data'
    $a.Worksheets.Item(1).Range('A1').Value2=3.0
    $a.SaveAs((Join-Path $dir 'peer252.xlsx'),51)
    $b=$x.Workbooks.Add()
    $s=$b.Worksheets.Item(1)
    $s.Range('A1').Formula='=[peer252.xlsx]Data!A1*2'
    $s.Range('A8:B8').Merge()
    $null=$s.Range('A6:B6').Insert(-4121)
    if(!$s.Range('A9').MergeCells){throw 'Merge did not shift'}
    $null=$s.Range('A6:B6').Delete(-4162)
    if(!$s.Range('A8').MergeCells){throw 'Merge did not return'}
    $path=Join-Path $dir 'linked252.xlsx'
    $b.SaveAs($path,51)
    $b.Close($false)
    $b=$null
    $a.Worksheets.Item(1).Range('A1').Value2=11.0
    $a.Save()
    $a.Close($false)
    $a=$null
    $b=$x.Workbooks.Open($path,0,$true)
    $s=$b.Worksheets.Item(1)
    if($s.Range('A1').Value2 -ne 6){throw 'Unexpected cached value'}
    $b.UpdateLink($b.LinkSources(1),1)
    if($s.Range('A1').Value2 -ne 22){throw 'Unexpected updated value'}
    'PASS merged cells and UpdateLink 6 -> 22'
} finally {
    if($b){$b.Close($false)}
    if($a){$a.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
