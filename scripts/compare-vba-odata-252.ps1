# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
# Public OData service only. No credentials and no existing workbook.
param([switch]$FullFeed, [switch]$AllFields)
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
    if($list.Range.Address() -ne $range -or ($values -join '|') -cne $expected){
        throw 'Unexpected OData sample result'
    }
    'PASS OData '+$x.Version+' build '+$x.Build
} finally {
    if($b){$b.Close($false)}
    if(!$x.Workbooks.Count){$x.Quit()}
}
