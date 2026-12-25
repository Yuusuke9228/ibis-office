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
    $d=[char]34
    foreach($name in @('CsvSales','BookSales')){
        $b=$x.Workbooks.Add()
        $s=$b.Worksheets.Item(1)
        if($name -eq 'CsvSales'){ $m='let Source = Csv.Document(File.Contents('+$d+$base+'data253.csv'+$d+'),[Delimiter='+$d+','+$d+', Columns=2, Encoding=65001, QuoteStyle=QuoteStyle.Csv]) in Source' }else{ $m='let Source = Excel.Workbook(File.Contents('+$d+$base+'ado252-final\sales252.xlsx'+$d+'), null, true), Data = Source{[Item='+$d+'Data'+$d+',Kind='+$d+'Sheet'+$d+']}[Data] in Data' }
        $b.Queries.Add($name,$m) | Out-Null
        $conn='OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location='+$name+';Extended Properties='+$d+$d
        $list=$s.ListObjects.Add(0,$conn,$null,1,$s.Range('A1'))
        $qt=$list.QueryTable
        $qt.CommandType=2
        $qt.CommandText='SELECT * FROM ['+$name+']'
        $qt.Refresh($false)
        $name
        $list.Range.Address()
        $s.Range('A3').Value2
        $s.Range('B3').Value2
        if($s.Range('A3').Value2 -ne 'North' -or $s.Range('B3').Value2 -ne 6){throw 'source mismatch'}
        if ($list.Range.Address() -ne '$A$1:$B$5' -or $s.Range('A4').Value2 -ne 'South' -or $s.Range('B4').Value2 -ne 9 -or $s.Range('A5').Value2 -ne 'North' -or $s.Range('B5').Value2 -ne 10) {
            throw 'Unexpected data rows'
        }
        $b.Close($false)
        $b=$null
    }
    'PASS External M'
} finally {
    if ($b) {$b.Close($false)}
    if (!$x.Workbooks.Count) {$x.Quit()}
}
