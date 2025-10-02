param(
    [switch]$AllUsers
)

$ErrorActionPreference = 'Stop'

function Remove-RegistryKey {
    param([string]$Path)
    if (Test-Path $Path) {
        Remove-Item -Path $Path -Recurse -Force
    }
}

$base = if ($AllUsers) { 'HKCR' } else { 'HKCU:\Software\Classes' }

$exts = @('.doc','.docx','.rtf','.txt','.odt','.xls','.xlsx','.xlsm','.csv','.ods','.ppt','.pptx','.pps','.ppsx','.odp')
foreach ($ext in $exts) {
    $shell = Join-Path (Join-Path $base $ext) 'shell\\OfficeToPDF'
    Remove-RegistryKey -Path $shell
}

$folderKey = Join-Path $base 'Directory\\shell\\OfficeToPDF'
Remove-RegistryKey -Path $folderKey

Write-Host "Context menu uninstalled."
