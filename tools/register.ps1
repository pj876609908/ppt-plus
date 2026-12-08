<#
.SYNOPSIS
    Registers PPT Shortcut Master as a per-user PowerPoint COM add-in.

.DESCRIPTION
    Writes only to HKCU, so no administrator rights are needed.

      HKCU\Software\Classes\PPTShortcutMaster.Connect\CLSID
      HKCU\Software\Classes\CLSID\{...}\InprocServer32   (mscoree.dll + CodeBase)
      HKCU\Software\Classes\WOW6432Node\CLSID\{...}\InprocServer32   (32-bit view)
      HKCU\Software\Microsoft\Office\PowerPoint\Addins\PPTShortcutMaster.Connect

    The CLSID is written into BOTH registry views so 32-bit and 64-bit Office can each
    resolve it; see the long comment above the write loop for why only that one key
    needs doubling.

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

# Both CLSID views must be written, or 32-bit Office cannot find the class.
#
# Verified on this machine against the shipping plugins (2026-12-07):
#   * HKCU\Software\Classes\<ProgID> is SHARED between bitnesses -- iSlide registers it once
#     and a 32-bit process resolves it fine. Nothing extra needed for the ProgID.
#   * ...\Classes\CLSID\{guid} is WOW64-REDIRECTED. iSlide (HKCU) and LvyhTools (HKLM) both
#     carry a second copy under ...\Classes\WOW6432Node\CLSID\{guid}; we had none, so a 32-bit
#     POWERPNT resolved our ProgID to a CLSID that then did not exist -> CO_E_CLASSSTRING,
#     i.e. the add-in appears in the COM Add-Ins dialog, ticked, and never loads. Silent.
#   * InprocServer32 stays an absolute System32 path on purpose: the WOW64 file-system
#     redirector maps it to SysWOW64\mscoree.dll for a 32-bit host, so one string is correct
#     for both bitnesses. (iSlide writes bare "mscoree.dll", which is equivalent by relying on
#     the DLL search order instead of the redirector.)
#
# A 32-bit PowerShell must not run this: HKCU:\Software\Classes\CLSID would land in the 32-bit
# view, and the literal WOW6432Node path would double-nest into a key nobody reads.
if (-not [Environment]::Is64BitProcess) {
    throw 'This script must run in 64-bit PowerShell: it writes the 64-bit CLSID view directly and the 32-bit view via the literal WOW6432Node path.'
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

# ---- ProgID -> CLSID (shared key: one copy serves 32-bit and 64-bit Office) ----
$progKey = "HKCU:\Software\Classes\$ProgId"
Set-RegValue $progKey '(default)' 'PPT Shortcut Master'
Set-RegValue "$progKey\CLSID" '(default)' $ClassGuid

# ---- CLSID -> InprocServer32 (redirected key: must be written twice) ----
foreach ($clsidKey in "HKCU:\Software\Classes\CLSID\$ClassGuid",
                       "HKCU:\Software\Classes\WOW6432Node\CLSID\$ClassGuid") {
    Set-RegValue $clsidKey '(default)' $ProgId
    Set-RegValue "$clsidKey\InprocServer32" '(default)' $mscoree
    Set-RegValue "$clsidKey\InprocServer32" 'Assembly' $asmName.FullName
    Set-RegValue "$clsidKey\InprocServer32" 'Class' $ClassName
    Set-RegValue "$clsidKey\InprocServer32" 'RuntimeVersion' 'v4.0.30319'
    Set-RegValue "$clsidKey\InprocServer32" 'CodeBase' $codeBase
    Set-RegValue "$clsidKey\InprocServer32" 'ThreadingModel' 'Both'
    Write-Host "Registered CLSID view: $clsidKey"
}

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
Write-Host 'Registered. Start PowerPoint and look for the add-in tab (labelled in Chinese).'
Write-Host "Logs: $env:APPDATA\PPTShortcutMaster\Logs"
