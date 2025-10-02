param(
    [switch]$AllUsers
)

$ErrorActionPreference = 'Stop'

function Set-RegistryValue {
    param(
        [string]$Path,
        [string]$Name,
        [string]$Value
    )
    if (-not (Test-Path $Path)) {
        New-Item -Path $Path -Force | Out-Null
    }
    New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType String -Force | Out-Null
}

# Use paths with the Registry provider
$base = if ($AllUsers) {
    'Registry::HKEY_CLASSES_ROOT'
} else {
    'Registry::HKEY_CURRENT_USER\Software\Classes'
}

# Executable path. Adjust if installed elsewhere.
#$exePath = Join-Path $PSScriptRoot '..\dist\OfficeToPDF\OfficeToPDF.exe'
$exePath = 'C:\OfficeToPDF\OfficeToPDF.exe'
try {
    $exePath = (Resolve-Path $exePath).Path
} catch {
    # If it doesn't exist yet, continue with the literal path
}

# Command for files
$command = '"{0}" "%1"' -f $exePath
$commandFolder = '"{0}" --recurse "%1"' -f $exePath

# Target extensions
$exts = @('.doc','.docx','.rtf','.txt','.odt','.xls','.xlsx','.xlsm','.csv','.ods','.ppt','.pptx','.pps','.ppsx','.odp')

# Menu for files by extension (using SystemFileAssociations)
$assocBase = Join-Path $base 'SystemFileAssociations'
foreach ($ext in $exts) {
    $extAssocKey = Join-Path $assocBase $ext

    $shell = Join-Path $extAssocKey 'shell/OfficeToPDF'
    Set-RegistryValue -Path $shell -Name '(Default)' -Value 'Convert to PDF'

    $cmd = Join-Path $shell 'command'
    Set-RegistryValue -Path $cmd -Name '(Default)' -Value $command
}

# Folders (right-click on folders)
$folderKey = Join-Path $base 'Directory/shell/OfficeToPDF'
Set-RegistryValue -Path $folderKey -Name '(Default)' -Value 'Convert all to PDF'
$folderCmd = Join-Path $folderKey 'command'
Set-RegistryValue -Path $folderCmd -Name '(Default)' -Value $commandFolder

Write-Host "Context menu installed."
