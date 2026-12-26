# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
# Public OData service or local M literals. No credentials and no existing workbook.
param([switch]$FullFeed, [switch]$AllFields, [switch]$Records, [switch]$NestedTables)
if (($Records -and $NestedTables) -or (($Records -or $NestedTables) -and ($FullFeed -or $AllFields))) {
    throw 'Select one local case or the public feed'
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
    $m='let Source = OData.Feed("https://services.odata.org/V4/OData/OData.svc/Products?$select=ID,Name&$top=2"), Pick = Table.SelectColumns(Source,{"ID","Name"}) in Pick'
    if($FullFeed -or $AllFields){$m=$m.Split(')')[0]+') in Source'}
    if($AllFields){$m=$m.Replace('$select=ID,Name&','')}
    if($Records){$m='let Source=Table.FromRecords({[id=1,items={[a=1,b=2],[a=3]}],[id=2,items={}],[id=3,items=null]}), Lines=Table.ExpandListColumn(Source,"items"), Result=Table.ExpandRecordColumn(Lines,"items",{"b","a"},{"price","qty"}) in Result'}
    if($NestedTables){$m='let Source=Table.FromRecords({[id=1,x=#table({"a"},{{7},{8}}),tag="A"],[id=2,x=#table({"a"},{}),tag="B"],[id=3,x={},tag="C"]}), Lines=Table.ExpandListColumn(Source,"x"), Result=Table.ExpandRecordColumn(Lines,"x",{"a"}) in Result'}
    $b.Queries.Add('ODataProducts',$m) | Out-Null
    $conn='OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=ODataProducts;Extended Properties=""'
    $list=$s.ListObjects.Add(0,$conn,$null,1,$s.Range('A1'))
    $qt=$list.QueryTable
    $qt.CommandType=2
    $qt.CommandText='SELECT * FROM [ODataProducts]'
    if(!$qt.Refresh($false)){throw 'Refresh canceled'}
    $values=foreach($c in $list.Range.Cells){[string]$c.Value2}
    $expected='ID|Name|0|Bread|1|Milk'
    $range='$A$1:$B$3'
    if($FullFeed -or $AllFields){
        $range='$A$1:$G$3'
        $expected='ID|Name|Description|ReleaseDate|DiscontinuedDate|Rating|Price|'
        if($AllFields){
            $expected+='0|Bread|Whole grain bread|33604||4|2.5|1|Milk|Low fat milk|34973||3|3.5'
        } else {
            $expected+='0|Bread||||0|0|1|Milk||||0|0'
        }
    }
    if($Records -or $NestedTables){
        $range='$A$1:$C$5'
        $expected='id|price|qty|1|2|1|1||3|2|||3||'
        if($NestedTables){$expected='id|a|tag|1|7|A|1|8|A|2||B|3||C'}
    }
    if($list.Range.Address() -ne $range -or ($values -join '|') -cne $expected){
        throw 'Unexpected OData sample result'
    }
    'PASS OData '+$x.Version+' build '+$x.Build
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
