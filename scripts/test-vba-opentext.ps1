# SPDX-License-Identifier: AGPL-3.0-only
# Run with Windows Excel in a dedicated instance. All examples are disposable.
$ErrorActionPreference = 'Stop'
$failed = $false
$app = $null
$cases = Import-Csv (Join-Path $PSScriptRoot '../test/fixtures/portable-office/opentext.tsv') -Delimiter "`t" -Encoding UTF8
if ($cases.Count -ne 40) { throw 'Incomplete OpenText fixture' }
if ([Text.Encoding]::Default.CodePage -ne 932) { throw "Requires Japanese Windows PowerShell (932)" }
$folder = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString())))
try {
    $app = New-Object -ComObject Excel.Application
    $app.DisplayAlerts = $false
    foreach ($method in "OpenText", "Open") {
        foreach ($case in $cases) {
            $file = Join-Path $folder.FullName "$($case.Id).txt"
            [IO.File]::WriteAllBytes($file, ([byte[]]($case.Bytes -split ',')))
            $books = $app.Workbooks
            $expectedError = [int]$case.Error
            $before = $books.Count
            try {
                if ($method -eq "Open") {
                    if ([int]$case.Id -notin 1,2,3) { $expectedError = 1004 }
                    $null = $books.Open([string]$file, 0, $true, 1, [Type]::Missing, [Type]::Missing, $true, [int]$case.Id)
                } else {
                    $books.OpenText([string]$file, [int]$case.Id, 1, 1, 1, $false, $true)
                }
            }
            catch {
                if ($expectedError -eq 1004 -and $books.Count -eq $before -and $_.Exception.HResult -eq -2146827284) {
                    Write-Output "$method Origin $($case.Id) error 1004 OK"
                    continue
                }
                throw
            }
            if ($books.Count -ne $before + 1) { throw "Unexpected workbook count" }
            $book = $app.ActiveWorkbook
            try {
                $value = $book.Worksheets.Item(1).Range('A1').Value2
                if ($expectedError -ne 0 -or $value -cne $case.Text) { Write-Output ("Mismatch {0} {1}" -f $case.Id, ([int[]][char[]]$value -join ",")); $failed = $true; continue }
                Write-Output "$method Origin $($case.Id) OK"
            } finally { $book.Close($false) }
        }
    }
} finally {
    if ($app) { $app.Quit() }
    $folder.Delete($true)
}
if ($failed) { throw "OpenText mismatch" }
