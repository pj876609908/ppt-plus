<#
.SYNOPSIS
    Read-only diagnostics for "the add-in does not show up in PowerPoint".

.DESCRIPTION
    Nothing here writes to the registry or the file system. It answers, in order:

      1. Did the CLR ever instantiate the add-in?      -> Bootstrap log line
      2. Did Office ever call a lifecycle callback?    -> "[INFO] AddIn -" log lines
      3. Is the COM contract intact in the built DLL?  -> ComVisible / GUID / DispId
      4. What does the registry say?                   -> CodeBase target, LoadBehavior
      5. Did Office blacklist it?                      -> Resiliency\DisabledItems
      6. Are HKCU and HKLM registrations fighting?     -> dual-registration check

    The single most useful signal is the split between (1) and (2) - with one trap.
    A Bootstrap line proves only that SOME process created the CCW; Connect's static
    constructor runs just as readily in powershell.exe, in the xunit test host, or in
    tools\verify.ps1's own QueryInterface probe. Only a Bootstrap line naming
    POWERPNT as its host counts. Given a genuine PowerPoint-hosted Bootstrap line and
    no "AddIn -" callback, COM activation succeeded and QueryInterface
    (IID_IDTExtensibility2) failed - a ComVisible problem, not a registration problem.
    Office then silently rewrites LoadBehavior and shows nothing.

    This script is ASCII-only (see tools\register.ps1 for why).

.PARAMETER Configuration
    Release (default) or Debug - which build output to inspect.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\doctor.ps1 -Configuration Debug
#>
[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Continue'

$ProgId    = 'PPTShortcutMaster.Connect'
$ClassGuid = '{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$repoRoot  = Split-Path -Parent $scriptDir
$dllPath   = Join-Path $repoRoot ("src\PPTShortcutMaster.AddIn\bin\{0}\net48\PPTShortcutMaster.AddIn.dll" -f $Configuration)

$issues = New-Object System.Collections.Generic.List[string]

function Section($t) { Write-Host ''; Write-Host "===== $t =====" }
function Ok($t)   { Write-Host "  [OK]   $t" }
function Bad($t)  { Write-Host "  [FAIL] $t"; $issues.Add($t) }
function Note($t) { Write-Host "  [..]   $t" }

Write-Host "PPT Shortcut Master doctor - configuration: $Configuration"

# ---------------------------------------------------------------- 1. build output
Section "1. Build output ($Configuration)"
if (Test-Path $dllPath) {
    $fi = Get-Item $dllPath
    Ok "DLL present: $dllPath"
    Note ("Last write: {0}   Size: {1:N0}" -f $fi.LastWriteTime, $fi.Length)
    foreach ($dep in 'PPTShortcutMaster.Core.dll', 'PPTShortcutMaster.Office.dll') {
        $d = Join-Path (Split-Path $dllPath) $dep
        if (Test-Path $d) { Ok "dependency $dep" } else { Bad "missing dependency $dep next to the add-in DLL" }
    }
} else {
    Bad "DLL not found: $dllPath - run tools\build.ps1 -Configuration $Configuration"
}

# ---------------------------------------------------------------- 2. COM contract
Section '2. COM contract in the built DLL'
if (Test-Path $dllPath) {
    try {
        $asm = [System.Reflection.Assembly]::LoadFrom($dllPath)
        $asmCv = $asm.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'ComVisibleAttribute' }
        if ($asmCv -and -not [bool]$asmCv[0].ConstructorArguments[0].Value) {
            Note 'assembly-level ComVisible = False (intended; each exposed type must opt in)'
        }

        $mustBeVisible = @(
            'PPTShortcutMaster.AddIn.Connect',
            'PPTShortcutMaster.AddIn.Interop.IDTExtensibility2',
            'PPTShortcutMaster.AddIn.Interop.IRibbonExtensibility',
            'PPTShortcutMaster.AddIn.Interop.IRibbonUI',
            'PPTShortcutMaster.AddIn.Interop.IRibbonControl'
        )
        foreach ($tn in $mustBeVisible) {
            $t = $asm.GetType($tn)
            if (-not $t) { Bad "type not found in assembly: $tn"; continue }
            $cv = $t.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'ComVisibleAttribute' }
            if ($cv -and [bool]$cv[0].ConstructorArguments[0].Value) { Ok "$($t.Name) is ComVisible" }
            else { Bad "$($t.Name) is NOT ComVisible - Office QueryInterface will fail and the add-in vanishes silently" }
        }

        # ComInterfaceType is Dual = 0, IsIUnknown = 1, IsIDispatch = 2 (Dual is the
        # default, which is why the numbering is easy to get backwards).
        # Office declares these as dual and, being native code built against that type
        # library, calls OnConnection / GetCustomUI through the VTABLE. An interface
        # declared InterfaceIsIDispatch still passes QueryInterface - the IID is exposed
        # - but the pointer it hands back has no method slots, so every call fails and
        # Office abandons the add-in without firing a single callback. Nothing in-process
        # can detect this except reading the attribute, so check it explicitly.
        foreach ($tn in 'PPTShortcutMaster.AddIn.Interop.IDTExtensibility2',
                        'PPTShortcutMaster.AddIn.Interop.IRibbonExtensibility',
                        'PPTShortcutMaster.AddIn.Interop.IRibbonUI',
                        'PPTShortcutMaster.AddIn.Interop.IRibbonControl') {
            $t = $asm.GetType($tn)
            if (-not $t) { continue }
            $it = $t.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'InterfaceTypeAttribute' }
            if (-not $it) { Bad "$($t.Name) has no [InterfaceType]"; continue }
            # Compare by enum name: ComInterfaceType.InterfaceIsDual is 0, easy to get
            # backwards, and getting it backwards inverts the whole check.
            $kind = [System.Runtime.InteropServices.ComInterfaceType][int]$it[0].ConstructorArguments[0].Value
            if ($kind -eq [System.Runtime.InteropServices.ComInterfaceType]::InterfaceIsDual) {
                Ok "$($t.Name) is InterfaceIsDual (callable through the vtable, as Office calls it)"
            } else {
                Bad "$($t.Name) is $kind, not InterfaceIsDual. QueryInterface still succeeds, but Office calls it through the vtable and every callback fails - the add-in loads, fires nothing, and is silently abandoned. Rebuild after fixing ComInterfaces.cs."
            }
        }

        $idte = $asm.GetType('PPTShortcutMaster.AddIn.Interop.IDTExtensibility2')
        if ($idte) {
            $g = $idte.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'GuidAttribute' }
            # The IID of IDTExtensibility2 comes from the Visual Studio *Extensibility*
            # type library, NOT from Office's 000C03xx-...-000000000046 family. Getting
            # this wrong is invisible: CoCreateInstance succeeds, the static and instance
            # constructors both run and log normally, then PowerPoint's QueryInterface for
            # the real IID returns E_NOINTERFACE, it fires no callback at all, rewrites
            # LoadBehavior and gives up. No exception, no event log entry, no ribbon tab.
            $expected = 'b65ad801-abaf-11d0-bb8b-00a0c90f2744'
            if ($g -and ([string]$g[0].ConstructorArguments[0].Value).ToLowerInvariant() -eq $expected) {
                Ok 'IDTExtensibility2 GUID matches the Office type library'
            } else { Bad 'IDTExtensibility2 GUID is wrong' }

            $wantDisp = @{ OnConnection = 1; OnDisconnection = 2; OnAddInsUpdate = 3; OnStartupComplete = 4; OnBeginShutdown = 5 }
            foreach ($m in $wantDisp.Keys) {
                $mi = $idte.GetMember($m) | Select-Object -First 1
                if (-not $mi) { Bad "IDTExtensibility2.$m missing"; continue }
                $dp = $mi.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'DispIdAttribute' }
                if ($dp -and [int]$dp[0].ConstructorArguments[0].Value -eq $wantDisp[$m]) { Ok "$m DispId=$($wantDisp[$m])" }
                else { Bad "$m has the wrong DispId (Office calls by DispId, not by name)" }
            }
        }
    } catch {
        Bad "could not reflect over the DLL: $($_.Exception.Message)"
    }
}

# ---------------------------------------------------------------- 3. registration
Section '3. Registry (read-only)'
$found = @{}
foreach ($hive in 'HKCU', 'HKLM') {
    $ip = "${hive}:\Software\Classes\CLSID\$ClassGuid\InprocServer32"
    $ad = "${hive}:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId"

    if (Test-Path $ip) {
        $p = Get-ItemProperty $ip
        $cb = $p.CodeBase
        Write-Host "  $hive CLSID CodeBase = $cb"
        Write-Host "  $hive Assembly       = $($p.Assembly)"
        if ($cb) {
            try {
                $local = ([System.Uri]$cb).LocalPath
                if (Test-Path $local) {
                    Ok "$hive CodeBase target exists ($((Get-Item $local).LastWriteTime))"
                    $found[$hive] = $local
                } else { Bad "$hive CodeBase target is MISSING: $local" }
            } catch { Bad "$hive CodeBase is not a valid file URI: $cb" }
        } else { Bad "$hive InprocServer32 has no CodeBase" }
    } else {
        Note "${hive}: not registered"
    }

    if (Test-Path $ad) {
        $lb = (Get-ItemProperty $ad).LoadBehavior
        if ($lb -eq 3) { Ok "$hive LoadBehavior = 3 (load at startup + loaded)" }
        elseif ($lb -eq 2) {
            # 2 = "load at startup, not currently loaded". Office writes this both when
            # it demotes an add-in after a failed load AND on some ordinary shutdown
            # paths, so on its own it is not proof of failure. It IS worth resetting:
            # tools\register.ps1 writes 3, and if this reads 2 then something changed it.
            Note "$hive LoadBehavior = 2 (load at startup, not loaded). Office rewrote the 3 that register.ps1 set - consistent with a demoted add-in, though not proof on its own. tools\verify.ps1 forces it back to 3 and then watches for a real load."
        }
        elseif ($lb -eq 0) { Bad "$hive LoadBehavior = 0 (will not load at startup); re-run tools\register.ps1" }
        else { Bad "$hive LoadBehavior = $lb (unexpected)" }
    }
}

# ---- 32-bit Office readiness ----
# ...\Classes\CLSID is WOW64-REDIRECTED: a 32-bit process reads ...\Classes\WOW6432Node\CLSID
# instead. (The ProgID key above it is shared, so the ProgID alone proves nothing.) A class
# registered only in the native view resolves for 64-bit Office and is invisible to 32-bit
# Office, which then shows the add-in in the COM Add-Ins dialog, ticked, and never loads it.
# iSlide and LvyhTools both carry the WOW6432Node copy; check we do too.
$seen32 = @()
foreach ($hive in 'HKCU', 'HKLM') {
    $p32 = "${hive}:\Software\Classes\WOW6432Node\CLSID\$ClassGuid\InprocServer32"
    if (Test-Path $p32) {
        $cb32 = (Get-ItemProperty $p32).CodeBase
        if ($cb32) {
            $seen32 += $hive
            Ok "$hive 32-bit CLSID view registered (32-bit Office can resolve it), CodeBase = $cb32"
            try {
                $l32 = ([System.Uri]$cb32).LocalPath
                if (-not (Test-Path $l32)) { Bad "$hive 32-bit CodeBase target is MISSING: $l32" }
            } catch { }
        } else {
            Bad "$hive 32-bit CLSID view exists but has no CodeBase"
        }
    }
}
if ($seen32.Count -eq 0) {
    Bad 'no 32-bit CLSID view (HKCU/HKLM ...\Classes\WOW6432Node\CLSID) - 32-bit Office cannot load this add-in. Re-run tools\register.ps1, or for the MSI build a package that writes both views.'
} else {
    # The two views must agree, or which CLR bitness loads depends on which Office bitness asks.
    $vals32 = @()
    foreach ($hive in $seen32) {
        $v = (Get-ItemProperty "${hive}:\Software\Classes\WOW6432Node\CLSID\$ClassGuid\InprocServer32").Assembly
        if ($v) { $vals32 += $v }
    }
    $vals64 = @()
    foreach ($hive in 'HKCU', 'HKLM') {
        $k = "${hive}:\Software\Classes\CLSID\$ClassGuid\InprocServer32"
        if (Test-Path $k) { $v = (Get-ItemProperty $k).Assembly; if ($v) { $vals64 += $v } }
    }
    $all = @($vals32 + $vals64 | Sort-Object -Unique)
    if ($all.Count -gt 1) {
        Bad "the 32-bit and 64-bit CLSID views disagree on the assembly: $($all -join '  |  ')"
    } else {
        Ok 'both CLSID views name the same assembly version'
    }
}

# ---- the add-in registration is per-view too, but only under HKLM ----
# Measured against this machine: HKLM\Software\Microsoft\Office\PowerPoint\Addins\<ProgId> is
# NOT shared between bitnesses (a 32-bit process reads the WOW6432Node copy instead), so a
# per-machine MSI that writes one view leaves 32-bit Office without the add-in in its list at
# all. Adobe PDFMaker writes both. HKCU, by contrast, IS visible to both bitnesses, which is
# why tools\register.ps1 needs no second copy.
if (Test-Path 'HKLM:\Software\Microsoft\Office\PowerPoint\Addins') {
    $ad32 = "HKLM:\Software\WOW6432Node\Microsoft\Office\PowerPoint\Addins\$ProgId"
    if (Test-Path $ad32) {
        $lb32 = (Get-ItemProperty $ad32).LoadBehavior
        if ($lb32 -eq 3) { Ok 'HKLM 32-bit view has the add-in key with LoadBehavior = 3 (32-bit Office will list and load it)' }
        else { Note "HKLM 32-bit view add-in key LoadBehavior = $lb32 (32-bit Office will list it but not load it at startup)" }
    } else {
        Bad 'HKLM has the add-in key but not under WOW6432Node - 32-bit Office will not list the add-in at all. The 1.0.3+ MSI writes both (RegAddin + RegAddin32); an older package does not.'
    }
}

if ($found.Count -gt 1) {
    $vals = @($found.Values | Sort-Object -Unique)
    if ($vals.Count -gt 1) {
        Bad "HKCU and HKLM both register this CLSID but point at DIFFERENT DLLs: $($vals -join '  |  '). HKCU wins for CLSID resolution, so the other copy is dead weight and will confuse you. Uninstall the MSI (msiexec /x) while developing."
    } else {
        Note 'HKCU and HKLM both registered, same target (harmless but redundant)'
    }
}
if ($found.Count -eq 0) { Bad 'the add-in is not registered in either hive - run tools\register.ps1' }

# ---------------------------------------------------------------- 4. resiliency
Section '4. Office Resiliency (blacklist)'
$di = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Resiliency\DisabledItems'
if (Test-Path $di) {
    Bad 'DisabledItems key exists - Office blacklisted something. Re-run: tools\register.ps1 -ClearResiliency'
} else {
    Ok 'no DisabledItems key'
}

# ---------------------------------------------------------------- 5. logs
Section '5. Logs'
$logDir = Join-Path $env:APPDATA 'PPTShortcutMaster\Logs'
if (-not (Test-Path $logDir)) {
    Bad "no log directory at $logDir - the add-in has never been instantiated in any process"
} else {
    $logs = @(Get-ChildItem $logDir -File | Sort-Object LastWriteTime -Descending)
    if ($logs.Count -eq 0) {
        Bad 'log directory is empty'
    } else {
        $latest = $logs[0]
        Note "newest log: $($latest.Name)  ($($latest.LastWriteTime))"
        $lines = Get-Content $latest.FullName -Encoding UTF8

        $boot = @($lines | Where-Object { $_ -match '\] Bootstrap - ' })
        $addin = @($lines | Where-Object { $_ -match '\] AddIn - ' })
        $fromPpt = @()

        if ($boot.Count -eq 0) {
            Bad 'no Bootstrap line - the CLR never instantiated Connect (registration or CodeBase problem)'
        } else {
            # A Bootstrap line only proves that SOME process created the CCW. Connect's
            # static constructor runs just as happily in powershell.exe, in the test
            # host, or in tools\verify.ps1's own QueryInterface probe. Reading those as
            # "PowerPoint loaded the add-in" is the single most misleading signal this
            # log can produce, so split them by host.
            $fromPpt   = @($boot | Where-Object { $_ -match 'POWERPNT' })
            $fromOther = @($boot | Where-Object { $_ -match 'PID' -and $_ -notmatch 'POWERPNT' })
            $legacy    = @($boot | Where-Object { $_ -notmatch 'PID' })

            if ($fromPpt.Count -gt 0) {
                Ok "Bootstrap ran inside POWERPNT.EXE ($($fromPpt.Count) time(s)) - Office did activate the add-in"
                Write-Host "         last: $($fromPpt[-1])"
            } else {
                Bad 'no Bootstrap line from POWERPNT.EXE - PowerPoint has never instantiated the add-in'
            }
            if ($fromOther.Count -gt 0) {
                Note "$($fromOther.Count) Bootstrap line(s) came from a NON-PowerPoint host (a probe, the test runner, or tools\verify.ps1). These are not evidence of a load:"
                $fromOther | Select-Object -Last 2 | ForEach-Object { Write-Host "         $_" }
            }
            if ($legacy.Count -gt 0) {
                Note "$($legacy.Count) Bootstrap line(s) predate host-process logging, so their host is unknown and they cannot be attributed to PowerPoint."
            }
        }

        if ($addin.Count -gt 0) {
            Ok "Office invoked lifecycle callbacks ($($addin.Count) line(s))"
            $addin | Select-Object -Last 6 | ForEach-Object { Write-Host "         $_" }
        } elseif ($fromPpt.Count -gt 0) {
            Bad 'Bootstrap ran inside POWERPNT.EXE but NO "AddIn -" callback line ever appeared. COM activation succeeded, then QueryInterface(IID_IDTExtensibility2) failed, so Office called nothing and rewrote LoadBehavior. Almost always a missing [ComVisible(true)] on an interface - see section 2, or run tools\verify.ps1 which probes QueryInterface directly.'
        } elseif ($boot.Count -gt 0) {
            Bad 'Bootstrap lines exist but none from POWERPNT.EXE and no lifecycle callback ever fired. PowerPoint has never loaded this add-in. Most likely LoadBehavior is not 3, or PowerPoint was never fully restarted after registering (COM add-ins load only at process start). Run tools\verify.ps1.'
        }

        # ASCII-only pattern, deliberately. This file is BOM-less, and PowerShell 5.1 decodes
        # such scripts with the ANSI code page: a Chinese literal here (this line used to match
        # the log's word for "hook") turns into garbage that can never match the UTF-8 log, so
        # the count silently stayed 0 and the section reported nothing. The log tags its hook
        # lines "[INFO] Hook - " in ASCII, and the gate verdicts carry "[verdict=...]" for the
        # same reason. See tools\gate-selftest.ps1.
        $hook = @($lines | Where-Object { $_ -match '\]\s*Hook\s+-|Keyboard|\[verdict=' })
        if ($hook.Count -gt 0) { Note "hook lines: $($hook.Count)"; $hook | Select-Object -Last 3 | ForEach-Object { Write-Host "         $_" } }

        $errs = @($lines | Where-Object { $_ -match '\[ERROR\]' })
        if ($errs.Count -gt 0) {
            Bad "$($errs.Count) ERROR line(s) in the log"
            $errs | Select-Object -Last 5 | ForEach-Object { Write-Host "         $_" }
        } else { Ok 'no ERROR lines' }
    }
}

# ---------------------------------------------------------------- summary
Section 'Summary'
if ($issues.Count -eq 0) {
    Write-Host '  No problems found. If the tab still does not appear, close PowerPoint completely,'
    Write-Host '  re-run register.ps1 (it resets LoadBehavior to 3), then start PowerPoint again.'
} else {
    Write-Host "  $($issues.Count) issue(s):"
    $i = 1
    foreach ($x in $issues) { Write-Host ("  {0}. {1}" -f $i, $x); $i++ }
}
Write-Host ''
