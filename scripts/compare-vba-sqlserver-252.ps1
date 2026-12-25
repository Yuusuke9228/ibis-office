# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
param([Parameter(Mandatory=$true)][string]$RuntimeTest)
$ErrorActionPreference='Stop'
$probe=$null
$name='Ibis'+[guid]::NewGuid().ToString('N').Substring(0,10)
& SqlLocalDB.exe create $name 15.0
if($LASTEXITCODE){throw 'LocalDB create failed'}
try {
    & SqlLocalDB.exe start $name
    $info=& SqlLocalDB.exe info $name
    $env:IBIS_LOCALDB_PIPE=($info | Where-Object {$_ -like '*np:*'}).Split(' ',[StringSplitOptions]::RemoveEmptyEntries)[-1].Trim()
    $exe=(Resolve-Path -LiteralPath $RuntimeTest).ProviderPath
    $probe=Join-Path $env:TEMP ('sql-'+[guid]::NewGuid().ToString()+'.exe')
    & ($env:windir+'\Microsoft.NET\Framework64\v4.0.30319\csc.exe') /nologo /platform:x64 ('/out:'+$probe) (Join-Path $PSScriptRoot 'SqlExcelProbe.cs')
    if($LASTEXITCODE){throw 'Probe build failed'}
    foreach($d in @('SQL Server','ODBC Driver 17 for SQL Server')){
        $d
        $env:IBIS_SQLSERVER_DRIVER=$d
        & $exe --ignored sqlserver_odbc_sales
        if($LASTEXITCODE){throw 'Runtime comparison failed'}
        & $probe
        if($LASTEXITCODE){throw 'Excel comparison failed'}
    }
    'PASS SQL'
}finally{if($probe -and (Test-Path $probe)){Remove-Item -LiteralPath $probe}; & SqlLocalDB.exe stop $name; & SqlLocalDB.exe delete $name}
