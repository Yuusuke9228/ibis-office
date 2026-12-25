# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory=$true)][string]$Directory, [switch]$IncludeParquet)
$ErrorActionPreference='Stop'
$base=(Resolve-Path -LiteralPath $Directory).ProviderPath+'\sales.'
$d=[char]34
$prefix='File.Contents('+$d+$base
$end=$d+')'
$queries=[ordered]@{
    JsonSales='Table.FromRecords(Json.Document('+$prefix+'json'+$end+'))'
    JsonLinesSales='Table.FromRecords(List.Transform(Lines.FromBinary('+$prefix+'jsonl'+$end+'), each Json.Document(_)))'
    TabSales='Table.PromoteHeaders(Csv.Document('+$prefix+'tsv'+$end+',[Delimiter='+$d+'#(tab)'+$d+', Columns=2, Encoding=65001]))'
}
if($IncludeParquet){$queries['ParquetSales']='Parquet.Document('+$prefix+'parquet'+$end+')'}
$x=New-Object -ComObject Excel.Application
if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}
$b=$null
try {
    $x.DisplayAlerts=$false
    $x.AutomationSecurity=3
    foreach($name in $queries.Keys){
        $b=$x.Workbooks.Add()
        $s=$b.Worksheets.Item(1)
        $b.Queries.Add($name,$queries[$name]) | Out-Null
        $conn='OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location='+$name+';Extended Properties='+$d+$d
        $list=$s.ListObjects.Add(0,$conn,$null,1,$s.Range('A1'))
        $qt=$list.QueryTable
        $qt.CommandType=2
        $qt.CommandText='SELECT * FROM ['+$name+']'
        if(!$qt.Refresh($false)){throw 'Refresh canceled'}
        $actual=foreach($cell in $s.Range('A1:B4').Cells){[string]$cell.Value2}
        if($list.Range.Address() -ne '$A$1:$B$4' -or ($actual -join '|') -cne 'Team|Amount|North|6|South|9|North|10'){
            throw ('Unexpected output for '+$name)
        }
        'PASS '+$name
        $b.Close($false)
        $b=$null
    }
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
