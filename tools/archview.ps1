# archview.ps1 -- show how a 32-bit and a 64-bit process each see the COM-registration keys.
#
# This settles, with evidence, the claim that decides the installer's shape:
#   * HKLM\Software\Classes IS WOW64-redirected -- but only for the CLSID subkey. Measured:
#     ...\Classes\<ProgID> is shared across bitnesses, while ...\Classes\CLSID\{guid} is read
#     from ...\Classes\WOW6432Node\CLSID\{guid} by a 32-bit process. A 64-bit MSI (WiX component
#     attribute 0x100, msicomponentAttribute64BitDllRegistration) writes the native view only,
#     so 32-bit Office resolves our ProgID to a CLSID that does not exist in its view ->
#     CO_E_CLASSSTRING. The add-in is listed and ticked but never loads: silent.
#   * HKLM\Software\Microsoft\Office\PowerPoint\Addins\<ProgId> is per-view TOO (verified: the
#     32-bit process saw the key only after the MSI grew a RegAddin32 component). Missing it
#     means 32-bit Office does not list the add-in at all. Adobe PDFMaker writes both views.
#     HKCU\Software\Microsoft\Office\PowerPoint\Addins, by contrast, IS shared -- per-user
#     registration needs no second copy.
#   * Within HKCU\Software\Classes the same split applies, and it is *asymmetric* -- measured
#     here, not assumed: the <ProgID> key is SHARED (a 32-bit process resolves it), but
#     ...\Classes\CLSID\{guid} is REDIRECTED (a 32-bit process reads
#     ...\Classes\WOW6432Node\CLSID\{guid} instead). So only the CLSID needs a second copy.
#   * That is exactly what iSlide and LvyhTools do: one ProgID each, plus a WOW6432Node\CLSID
#     copy each (verified present for both), which is why a single package of theirs covers
#     32-bit and 64-bit Office. Our own registration had no WOW6432Node copy at all, so a
#     32-bit POWERPNT resolved our ProgID to a CLSID that then did not exist in its view.
#
# Run it twice, once from each host, by itself: it re-invokes SysWOW64 PowerShell so the
# comparison is never a copy-paste of two manual runs.
#
# ASCII only: PowerShell 5.1 decodes BOM-less scripts with the ANSI codepage.

[CmdletBinding()]
param(
    [string]$ProgId = 'PPTShortcutMaster.Connect',
    [string]$Clsid  = '{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}'
)

if (-not $env:PPTSM_ARCHVIEW_CHILD) {
    # Parent pass: run ourselves under 32-bit PowerShell, then report our own (64-bit) view.
    $wow = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
    $arg = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -ProgId '$ProgId' -Clsid '$Clsid'"
    if (Test-Path $wow) {
        $env:PPTSM_ARCHVIEW_CHILD = '1'
        & $wow -NoProfile -ExecutionPolicy Bypass -Command "`$env:PPTSM_ARCHVIEW_CHILD='1'; & `"$PSCommandPath`" -ProgId '$ProgId' -Clsid '$Clsid'"
    } else {
        Write-Output 'NOTE: SysWOW64 PowerShell not present -- cannot compare views.'
    }
    Write-Output ''
}

$bit = if ([Environment]::Is64BitProcess) { '64-bit process' } else { '32-bit process' }

Write-Output "===== $bit ====="

function Probe($label, $path) {
    $ok = Test-Path $path
    $mark = if ($ok) { 'VISIBLE ' } else { 'INVISIBLE' }
    $extra = ''
    if ($ok) {
        $v = (Get-ItemProperty $path -ErrorAction SilentlyContinue).'(default)'
        if ($v) { $extra = '  -> ' + $v }
    }
    Write-Output ("  [$mark] $label$extra")
}

Write-Output '  HKLM\Software\Classes  (CLSID redirected; ProgID shared)'
Probe "ProgID -> CLSID"            "Registry::HKEY_LOCAL_MACHINE\Software\Classes\$ProgId\CLSID"
Probe "CLSID\InprocServer32"       "Registry::HKEY_LOCAL_MACHINE\Software\Classes\CLSID\$Clsid\InprocServer32"
Write-Output '  HKCU\Software\Classes  (same asymmetry: ProgID shared, CLSID redirected)'
Probe "ProgID -> CLSID"            "Registry::HKEY_CURRENT_USER\Software\Classes\$ProgId\CLSID"
Probe "CLSID\InprocServer32"       "Registry::HKEY_CURRENT_USER\Software\Classes\CLSID\$Clsid\InprocServer32"
Write-Output '  Where a 32-bit process actually reads CLSID:'
Probe "HKCU WOW6432Node\CLSID"     "Registry::HKEY_CURRENT_USER\Software\Classes\WOW6432Node\CLSID\$Clsid"
Probe "HKLM WOW6432Node\CLSID"     "Registry::HKEY_LOCAL_MACHINE\Software\Classes\WOW6432Node\CLSID\$Clsid"
Write-Output '  Add-in registration (HKLM copy IS per-view; HKCU copy is shared - both measured)'
Probe 'HKLM add-in key'            "Registry::HKEY_LOCAL_MACHINE\Software\Microsoft\Office\PowerPoint\Addins\$ProgId"
Probe 'HKCU add-in key'            "Registry::HKEY_CURRENT_USER\Software\Microsoft\Office\PowerPoint\Addins\$ProgId"

# Control: iSlide ships a WOW6432Node\CLSID copy and is loadable by both bitnesses; if this
# probe cannot see it, the probe itself is lying rather than the registration being absent.
# (Not PowerPoint.Application's own CLSID -- that key is ACL-blocked here, so it reads
# INVISIBLE to both views and proves nothing.)
$ctrl = 'Registry::HKEY_CURRENT_USER\Software\Classes\WOW6432Node\CLSID\{2B92539D-351A-44C2-858A-BF50963536A8}'
if (Test-Path 'Registry::HKEY_CURRENT_USER\Software\Classes\iSlideTools.Public') {
    Probe 'control: iSlide WOW6432Node\CLSID (must be VISIBLE)' $ctrl
    if (-not (Test-Path $ctrl)) { Write-Output '  !! control failed -- do not trust the rest of this output' }
}
