<#
.SYNOPSIS
    Registers PPT Shortcut Master as a per-user PowerPoint COM add-in.

.DESCRIPTION
    Writes only to HKCU, so no administrator rights are needed.

      HKCU\Software\Classes\PPTShortcutMaster.Connect\CLSID
      HKCU\Software\Classes\CLSID\{...}\InprocServer32   (mscoree.dll + CodeBase)
      HKCU\Software\Microsoft\Office\PowerPoint\Addins\PPTShortcutMaster.Connect

    The assembly is not strong-named (no sn.exe without Visual Studio), so it is
    registered with a CodeBase entry pointing at the build output instead of
    being installed into the GAC.

    This script is intentionally ASCII-only. Windows PowerShell 5.1 reads .ps1
    files without a BOM using the system ANSI code page; keeping non-ASCII out
    avoids mis-decoding on zh-CN systems. Ribbon labels and UI text come from
    Ribbon.xml / commands.json, which are read as UTF-8 by managed code.

.PARAMETER Configuration
    Release (default) or Debug.

.PARAMETER ClearResiliency
    Also clears Office's disabled-items list for this add-in. Use this if
    PowerPoint previously crashed with the add-in loaded and now refuses to
    load it.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\register.ps1
#>
[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [switch]$ClearResiliency
)

$ErrorActionPreference = 'Stop'

$ProgId    = 'PPTShortcutMaster.Connect'
$ClassGuid = '{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}'
$ClassName = 'PPTShortcutMaster.AddIn.Connect'
$AssemblyFileName = 'PPTShortcutMaster.AddIn.dll'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$repoRoot  = Split-Path -Parent $scriptDir
$dllPath   = Join-Path $repoRoot ("src\PPTShortcutMaster.AddIn\bin\{0}\net48\{1}" -f $Configuration, $AssemblyFileName)

if (-not (Test-Path $dllPath)) {
    throw "Add-in DLL not found: $dllPath`nRun tools\build.ps1 first."
}
$dllPath = (Resolve-Path $dllPath).Path

# A 32-bit PowerShell would write CLSID under Wow6432Node, which 64-bit Office
# does not read. Fail loudly rather than registering something that cannot load.
if (-not [Environment]::Is64BitProcess) {
    throw 'This script must run in 64-bit PowerShell so the CLSID lands in the 64-bit registry view.'
}

$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($dllPath)
$codeBase = ([System.Uri]$dllPath).AbsoluteUri
$mscoree  = Join-Path $env:windir 'System32\mscoree.dll'
if (-not (Test-Path $mscoree)) { $mscoree = 'mscoree.dll' }

Write-Host "Assembly : $($asmName.FullName)"
Write-Host "CodeBase : $codeBase"
Write-Host ''

function Set-RegValue([string]$Path, [string]$Name, $Value, [string]$Kind = 'String') {
    if (-not (Test-Path $Path)) { New-Item -Path $Path -Force | Out-Null }
    New-ItemProperty -Path $Path -Name $Name -Value $Value -PropertyType $Kind -Force | Out-Null
}

# ---- ProgID -> CLSID ----
$progKey = "HKCU:\Software\Classes\$ProgId"
Set-RegValue $progKey '(default)' 'PPT Shortcut Master'
Set-RegValue "$progKey\CLSID" '(default)' $ClassGuid

# ---- CLSID -> InprocServer32 ----
$clsidKey = "HKCU:\Software\Classes\CLSID\$ClassGuid"
Set-RegValue $clsidKey '(default)' $ProgId
Set-RegValue "$clsidKey\InprocServer32" '(default)' $mscoree
Set-RegValue "$clsidKey\InprocServer32" 'Assembly' $asmName.FullName
Set-RegValue "$clsidKey\InprocServer32" 'Class' $ClassName
Set-RegValue "$clsidKey\InprocServer32" 'RuntimeVersion' 'v4.0.30319'
Set-RegValue "$clsidKey\InprocServer32" 'CodeBase' $codeBase
Set-RegValue "$clsidKey\InprocServer32" 'ThreadingModel' 'Both'

# ---- Office add-in registration ----
$addinKey = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId"
Set-RegValue $addinKey 'FriendlyName' 'PPT Shortcut Master'
Set-RegValue $addinKey 'Description' 'Custom keyboard shortcuts for PowerPoint commands and layout operations.'
# 3 = load at startup + loaded. 2 = loaded but do not load at startup. 0 = unloaded.
Set-RegValue $addinKey 'LoadBehavior' 3 'DWord'

if ($ClearResiliency) {
    $resKey = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Resiliency\DisabledItems'
    if (Test-Path $resKey) {
        Remove-Item -Path $resKey -Recurse -Force
        Write-Host 'Cleared PowerPoint Resiliency\DisabledItems.'
    } else {
        Write-Host 'No Resiliency\DisabledItems key to clear.'
    }
}

Write-Host ''
Write-Host 'Registered. Start PowerPoint and look for the tab named "快捷键".'
Write-Host "Logs: $env:APPDATA\PPTShortcutMaster\Logs"
