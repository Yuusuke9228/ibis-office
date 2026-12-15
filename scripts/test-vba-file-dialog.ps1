# SPDX-License-Identifier: AGPL-3.0-only

# Compare the non-interactive Excel object state exercised by
# vba_file_dialogs_return_chosen_paths_or_false_on_cancel. Do not call Show.
$ErrorActionPreference = 'Stop'

function Assert-DialogValue($actual, $expected, $label) {
    if ($actual -cne $expected) {
        throw "$label expected [$expected], got [$actual]"
    }
    Write-Output "$label = $actual"
}

$excel = New-Object -ComObject Excel.Application
if ($excel.Visible -or $excel.Workbooks.Count -ne 0) {
    throw 'Expected a private empty Excel instance'
}
try {
    $picker = $excel.FileDialog(3)
    $filters = $picker.Filters
    Assert-DialogValue $filters.Count 0 'Initial filters'
    Assert-DialogValue $picker.FilterIndex 0 'Initial index'
    $picker.Title = 'Choose data'
    $saved = $filters.Add('CSV', '*.csv')
    $null = $filters.Add('Text', '*.txt', 1)
    Assert-DialogValue $saved.Description 'CSV' 'Reference after insertion'
    Assert-DialogValue $filters.Item(1).Description 'Text' 'First filter'
    Assert-DialogValue $excel.FileDialog(3).Title 'Choose data' 'Same type'
    $filters.Delete(2)
    Assert-DialogValue $saved.Description 'CSV' 'Reference after deletion'
    $folder = $excel.FileDialog(4)
    Assert-DialogValue $picker.DialogType 4 'Previous dialog reference'
    Assert-DialogValue $filters.Count 0 'Previous filters reference'
    $folder.AllowMultiSelect = $true
    Assert-DialogValue $folder.AllowMultiSelect $false 'Folder multiselect'
} finally {
    if (!$excel.Visible -and $excel.Workbooks.Count -eq 0) { $excel.Quit() }
}
