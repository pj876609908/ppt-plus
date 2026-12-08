# rotconnect.ps1 -- attach to a RUNNING PowerPoint and flip our COM add-in's Connect flag.
#
# Why this is not the usual one-liner. Two separate walls on this dev box:
#
#  1) [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') fails with
#     CO_E_CLASSSTRING: .NET resolves the ProgID through the registry first, and
#     HKLM\Software\Classes\PowerPoint.Application\CLSID is ACL-blocked here
#     ("Requested registry access is not allowed"). The lookup dies before the ROT is even
#     consulted. PowerPoint itself is fine -- Office still loads our add-in normally in-proc.
#     Activator.CreateInstance by CLSID fails too (REGDB_E_CLASSNOTREG, same registry wall).
#
#  2) The obvious P/Invoke, ole32!GetActiveObject, is NOT exported by name on Win10 19045 --
#     only GetActiveObjectExt is. (And the folk-law "GetActiveObject is ordinal 78" is wrong
#     here: 78 is CoDeactivateObject. Checked by parsing ole32.dll's export table.)
#
# So: GetRunningObjectTable (name-exported, ord 226) + the IRunningObjectTable / IEnumMoniker /
# IMoniker interfaces that mscorlib already ships under System.Runtime.InteropServices.ComTypes
# -- they carry the correct GUIDs, so nothing here is a GUID copied from memory. App identity
# comes from duck-typing the bound object (COMAddIns + Presentations), not from a display name.
#
# What it is FOR: reproducing ext_cm_AfterStartup. Office calls OnStartupComplete only for
# ext_cm_Startup, so an add-in connected while PowerPoint is already up gets its ribbon but
# never an initialize call -- the "ribbon shows, shortcuts dead, log clean" failure seen on
# the field machine. Set LoadBehavior=8 (Office skips the add-in at startup), start PowerPoint,
# then run this with -Connect and read the log.
#
# ASCII only: PowerShell 5.1 decodes BOM-less scripts with the ANSI codepage.

[CmdletBinding()]
param(
    [switch]$Connect,
    [switch]$Disconnect,
    [switch]$Show,
    [string]$ProgId = 'PPTShortcutMaster.Connect'
)

$ErrorActionPreference = 'Stop'

Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public static class RotHelper
{
    [DllImport("ole32.dll", PreserveSig = true)]
    static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable rot);

    // Uses the BCL's own System.Runtime.InteropServices.ComTypes.IRunningObjectTable /
    // IEnumMoniker / IMoniker (they exist in mscorlib and carry their own GUIDs), so no
    // interface here is hand-declared from memory. Note the actual shapes, read off
    // mscorlib by reflection: EnumRunning returns void (throws on failure), while Next is
    // [PreserveSig] int and takes IntPtr for the optional pceltFetched out-param.
    //
    // Members are NOT probed here: .NET reflection on a System.__ComObject does not see
    // IDispatch members (GetProperty returns null for them), so filtering by member name
    // would silently drop every candidate. Callers duck-type via PowerShell's adapter.
    public static object[] GetAllObjects()
    {
        IRunningObjectTable rot;
        if (GetRunningObjectTable(0, out rot) != 0 || rot == null) return new object[0];

        IEnumMoniker em = null;
        try { rot.EnumRunning(out em); } catch { return new object[0]; }
        if (em == null) return new object[0];

        System.Collections.Generic.List<object> found =
            new System.Collections.Generic.List<object>();
        IMoniker[] one = new IMoniker[1];
        for (int guard = 0; guard < 400; guard++)
        {
            int hr;
            try { hr = em.Next(1, one, IntPtr.Zero); } catch { break; }
            if (hr != 0 || one[0] == null) break;
            object obj;
            try { rot.GetObject(one[0], out obj); } catch { continue; }
            if (obj != null) found.Add(obj);
        }
        return found.ToArray();
    }
}
'@

$app = $null
$seen = @()
foreach ($cand in [RotHelper]::GetAllObjects()) {
    $hasAddIns = $false; $hasPres = $false
    try { $hasAddIns = ($null -ne $cand.COMAddIns) } catch {}
    try { $hasPres = ($null -ne $cand.Presentations) } catch {}
    if ($hasAddIns) {
        $v = try { '' + $cand.Version } catch { '?' }
        $seen += "COMAddIns(v=$v" + $(if ($hasPres) { ',Presentations' }) + ")"
    }
    if ($hasAddIns -and $hasPres -and -not $app) { $app = $cand }
}
if ($seen.Count) { Write-Output ("Office apps in ROT: " + ($seen -join ' / ')) }

if (-not $app) {
    Write-Output 'NO_RUNNING_POWERPOINT: no ROT object answered both COMAddIns and Presentations.'
    Write-Output 'Start POWERPNT.EXE and wait until its window is visible.'
    exit 2
}
Write-Output ("Attached: PowerPoint " + $app.Version)

$addin = $app.COMAddIns.Item($ProgId)

function Show-State($tag) {
    $desc = try { $addin.Description } catch { '(n/a)' }
    $conn = try { $addin.Connect } catch { '(n/a)' }
    Write-Output ("[$tag] $ProgId -> Connect=" + $conn + "  Description=" + $desc)
}

Show-State 'before'

if ($Show) {
    for ($i = 1; $i -le $app.COMAddIns.Count; $i++) {
        $ca = $app.COMAddIns.Item($i)
        Write-Output ("  " + $ca.ProgId + "  Connect=" + $ca.Connect)
    }
}

if ($Connect) {
    $addin.Connect = $true
    Show-State 'after Connect=true'
}
if ($Disconnect) {
    $addin.Connect = $false
    Show-State 'after Connect=false'
}

Write-Output 'DONE'
