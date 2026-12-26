# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
# Requires an existing Excel test environment with VBA project access.
$ErrorActionPreference = 'Stop'
$x = New-Object -ComObject Excel.Application
if ($x.Visible -or $x.Workbooks.Count) { throw 'Expected a private Excel instance' }
try {
    $x.DisplayAlerts = $false
    foreach ($implicit in @($false, $true)) {
        $file = Join-Path $env:TEMP ([guid]::NewGuid().ToString() + '.dat')
        $b = $x.Workbooks.Add()
        try {
            $project = $b.VBProject
            if (!$project) { throw 'No VBA project access' }
            $module = $project.VBComponents.Add(1)
            $code = @'
Function VerifyUpdate(ByVal path As String)
    Dim n As Integer
    Open path For Binary Access Read Write As #1
    VerifyUpdate = LOF(1) & ":" & Seek(1)
    Get #1, 1, n
    VerifyUpdate = VerifyUpdate & ":" & n
    n = 42
    Put #1, 3, n
    Close #1
    Open path For Random Access Write As #2 Len = 2
    n = 63
    Put #2, 3, n
    VerifyUpdate = VerifyUpdate & ":" & LOF(2)
    Close #2
End Function
'@
            if ($implicit) {
                $code = $code.Replace(' Access Read Write','').Replace(' For Random Access Write','')
            }
            $module.CodeModule.AddFromString($code)
            [IO.File]::WriteAllBytes($file,[byte[]](7,0,8,0,9,0,10,0))
            $result = $x.Run(($b.Name + '!VerifyUpdate'), $file)
            $bytes = [BitConverter]::ToString([IO.File]::ReadAllBytes($file))
            if ($result -cne '8:1:7:8' -or $bytes -cne '07-00-2A-00-3F-00-0A-00') {
                throw "Unexpected Excel result $result $bytes"
            }
            "PASS implicit=$implicit $result $bytes"
        } finally {
            $b.Close($false)
            if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file }
        }
    }
} finally {
    if (!$x.Workbooks.Count) { $x.Quit() }
}
