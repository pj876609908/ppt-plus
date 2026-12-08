<#
.SYNOPSIS
    Unregisters the PPT Shortcut Master PowerPoint COM add-in (per-user, HKCU only).

.DESCRIPTION
    Removes the add-in registration, the ProgID and the CLSID.
    User configuration under %AppData%\PPTShortcutMaster is left untouched
    unless -RemoveUserData is passed.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\unregister.ps1
#>
[CmdletBinding()]
param(
    [switch]$RemoveUserData
)

$ErrorActionPreference = 'Stop'

$ProgId    = 'PPTShortcutMaster.Connect'
$ClassGuid = '{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}'

$running = Get-Process POWERPNT -ErrorAction SilentlyContinue
if ($running) {
    Write-Warning 'PowerPoint is running. Close it first, otherwise the add-in stays loaded until exit.'
}

$paths = @(
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId",
    "HKCU:\Software\Classes\$ProgId",
    "HKCU:\Software\Classes\CLSID\$ClassGuid",
    # The 32-bit view copy that register.ps1 writes. Leaving it behind means a 32-bit
    # Office still resolves the (shared) ProgID to a CLSID whose InprocServer32 points at
    # a DLL that is no longer installed -- a load failure instead of a clean absence.
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$ClassGuid"
)

foreach ($p in $paths) {
    if (Test-Path $p) {
        Remove-Item -Path $p -Recurse -Force
        Write-Host "Removed $p"
    } else {
        Write-Host "Not present: $p"
    }
}

if ($RemoveUserData) {
    $data = Join-Path $env:APPDATA 'PPTShortcutMaster'
    if (Test-Path $data) {
        Remove-Item -Path $data -Recurse -Force
        Write-Host "Removed user data: $data"
    }
} else {
    Write-Host ''
    Write-Host "User configuration kept at $env:APPDATA\PPTShortcutMaster"
    Write-Host 'Pass -RemoveUserData to delete it as well.'
}
