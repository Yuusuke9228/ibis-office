# SPDX-License-Identifier: AGPL-3.0-only
$ErrorActionPreference = 'Stop'
$ns = New-Object -ComObject Msxml2.MXNamespaceManager.6.0
try {
    $ns.declarePrefix('p','urn:first')
    $ns.pushContext()
    $ns.declarePrefix('p','urn:second')
    if ($ns.getURI('p') -ne 'urn:second') { throw 'Shadowed prefix' }
    $ns.popContext()
    if ($ns.getURI('p') -ne 'urn:first') { throw 'Restored prefix' }
    'Namespace contexts passed'
} finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ns) }
$xs = New-Object -ComObject System.Collections.ArrayList
try {
    [void]$xs.Add('B')
    [void]$xs.Add('A')
    $xs.Sort()
    if ($xs.Count -ne 2 -or $xs.Item(0) -ne 'A') { throw 'Sorted list' }
    $xs.Clear()
    if ($xs.Count -ne 0) { throw 'Cleared list' }
    'ArrayList passed'
} finally { if ([Runtime.InteropServices.Marshal]::IsComObject($xs)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xs) } }
$writer = New-Object -ComObject Msxml2.MXXMLWriter.6.0
try {
    $writer.indent = $true
    if (-not $writer.indent) { throw 'Writer property round trip' }
    'Writer passed'
} finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($writer) }
