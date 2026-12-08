<#
.SYNOPSIS
    Answers one question end-to-end: "did PowerPoint actually load the add-in?"

.DESCRIPTION
    The failure mode this exists for is silent. When a COM add-in fails to load,
    Office reports nothing: no dialog, no event log entry, no error. It just
    rewrites LoadBehavior and moves on. The only symptom is a missing ribbon tab,
    which is indistinguishable from "the tab is there and I did not notice it".

    This script removes the guesswork. It runs five checks in escalating order of
    intrusiveness, so a failure is always pinned to one specific layer:

      1. Build output      - is there a DLL, and are its dependencies beside it?
      2. COM contract      - does the CCW answer QueryInterface(IID_IDTExtensibility2)?
                             This is the exact call Office makes. It is checked
                             in-process, so it needs no PowerPoint and no registry.
      3. Registration      - CodeBase target exists, LoadBehavior forced back to 3,
                             Resiliency blacklist cleared.
      4. Live load         - PowerPoint is started and the log is watched for the
                             OnConnection line. Nothing else proves a real load.
      5. Verdict           - PASS / FAIL with the offending layer named.

    A Bootstrap line in the log is NOT evidence of a load. Connect's static
    constructor runs in any process that creates the CCW - including this script's
    own probe in step 2. That is why the log line now names its host process, and
    why step 4 waits for "AddIn - OnConnection" specifically.

    ASCII-only, per the convention documented in tools\register.ps1.

.PARAMETER Configuration
    Release or Debug. Must match what register.ps1 wrote, or PowerPoint loads a
    different DLL than the one being verified.

.PARAMETER TimeoutSeconds
    How long to watch the log for OnConnection after starting PowerPoint.

.PARAMETER SkipLaunch
    Run checks 1-3 only. Use this when you want the COM contract verified without
    opening PowerPoint.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\verify.ps1 -Configuration Debug
#>
[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Debug',

    [int]$TimeoutSeconds = 90,

    [switch]$SkipLaunch
)

$ErrorActionPreference = 'Continue'

$ProgId    = 'PPTShortcutMaster.Connect'
$ClassGuid = '{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}'
# IID of IDTExtensibility2, from the Visual Studio *Extensibility* type library.
# Note it is NOT in Office's 000C03xx-...-000000000046 family - that family belongs
# to the ribbon interfaces. Probing the wrong IID here would still return S_OK if the
# add-in declared the same wrong IID, so the authoritative cross-check lives in
# tests\...\PiaContractTests.cs, which reads the real PIA off disk.
$IidDtExt2 = 'B65AD801-ABAF-11D0-BB8B-00A0C90F2744'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$repoRoot  = Split-Path -Parent $scriptDir
$binDir    = Join-Path $repoRoot ("src\PPTShortcutMaster.AddIn\bin\{0}\net48" -f $Configuration)
$dllPath   = Join-Path $binDir 'PPTShortcutMaster.AddIn.dll'
$logDir    = Join-Path $env:APPDATA 'PPTShortcutMaster\Logs'

$failedLayer = $null
function Fail($layer, $msg) {
    Write-Host "  [FAIL] $msg" -ForegroundColor Red
    if (-not $script:failedLayer) { $script:failedLayer = $layer }
}
function Ok($msg)   { Write-Host "  [OK]   $msg" -ForegroundColor Green }
function Note($msg) { Write-Host "  [..]   $msg" }
function Section($t) { Write-Host ''; Write-Host "===== $t =====" -ForegroundColor Cyan }

Write-Host "PPT Shortcut Master - load verification ($Configuration)"

# ---------------------------------------------------------- 1. build output
Section '1. Build output'
if (-not (Test-Path $dllPath)) {
    Fail 'build' "no add-in DLL at $dllPath - run: tools\build.ps1 -Configuration $Configuration"
} else {
    Ok "add-in DLL ($((Get-Item $dllPath).LastWriteTime))"
    foreach ($dep in 'PPTShortcutMaster.Core.dll', 'PPTShortcutMaster.Office.dll') {
        if (Test-Path (Join-Path $binDir $dep)) { Ok "dependency $dep" }
        else { Fail 'build' "missing $dep next to the add-in DLL" }
    }
}
if ($failedLayer) { Write-Host ''; Write-Host "VERDICT: FAIL at layer '$failedLayer'." -ForegroundColor Red; exit 1 }

# ---------------------------------------------------------- 2. COM contract
Section '2. COM contract (in-process QueryInterface, no PowerPoint needed)'
$qiResults = @{}
try {
    $asm  = [System.Reflection.Assembly]::LoadFrom($dllPath)

    # QueryInterface alone cannot catch the worst version of this bug: an interface
    # declared InterfaceIsIDispatch still passes QI, but hands back a pointer with no
    # method slots, so Office's vtable call fails and it abandons the add-in silently.
    # Office declares all four as dual, so assert it here rather than in step 4.
    foreach ($itn in 'PPTShortcutMaster.AddIn.Interop.IDTExtensibility2',
                     'PPTShortcutMaster.AddIn.Interop.IRibbonExtensibility',
                     'PPTShortcutMaster.AddIn.Interop.IRibbonUI',
                     'PPTShortcutMaster.AddIn.Interop.IRibbonControl') {
        $it = $asm.GetType($itn)
        if (-not $it) { Fail 'com' "type not found: $itn"; continue }
        $attr = $it.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'InterfaceTypeAttribute' }
        # Compare by enum name, not by number: ComInterfaceType.InterfaceIsDual is 0,
        # which is easy to get backwards and would invert the whole check.
        $kind = if ($attr) { [System.Runtime.InteropServices.ComInterfaceType][int]$attr[0].ConstructorArguments[0].Value } else { $null }
        if ($kind -eq [System.Runtime.InteropServices.ComInterfaceType]::InterfaceIsDual) { Ok "$($it.Name) is InterfaceIsDual" }
        else { Fail 'com' "$($it.Name) is $kind, not InterfaceIsDual - QI would pass but Office's vtable call fails, so no callback ever fires" }
    }

    # Cross-check the declared IIDs against the official Microsoft PIAs when they are
    # present on this machine. This is the only non-tautological check available here:
    # comparing the DLL against a constant written in this script proves nothing if the
    # two were transcribed wrong from the same bad source - which is exactly how this
    # project shipped a wrong IDTExtensibility2 IID with 152 green tests behind it.
    $piaExtPath = @(
        'C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\PublicAssemblies\extensibility.dll',
        'C:\Program Files\Microsoft Visual Studio\2022\Community\Common7\IDE\PublicAssemblies\extensibility.dll',
        'C:\Program Files\Microsoft Visual Studio\2022\Professional\Common7\IDE\PublicAssemblies\extensibility.dll',
        'C:\Program Files\Microsoft Visual Studio\2022\Enterprise\Common7\IDE\PublicAssemblies\extensibility.dll'
    ) | Where-Object { Test-Path $_ } | Select-Object -First 1

    $piaOffPath = @(
        'C:\Program Files (x86)\Microsoft Visual Studio\Shared\Visual Studio Tools for Office\PIA\Office15\Office.dll',
        'C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\ReferenceAssemblies\v4.0\Office15\Office.dll',
        'C:\Program Files (x86)\Microsoft Visual Studio\Shared\Visual Studio Tools for Office\PIA\Office16\Office.dll'
    ) | Where-Object { Test-Path $_ } | Select-Object -First 1

    $piaPairs = @()
    if ($piaExtPath) {
        try {
            $piaExt = [System.Reflection.Assembly]::LoadFrom($piaExtPath)
            $t = $piaExt.GetType('Extensibility.IDTExtensibility2')
            if ($t) { $piaPairs += ,@('IDTExtensibility2', $t.GUID) }
        } catch { }
    }
    if ($piaOffPath) {
        try {
            $piaOff = [System.Reflection.Assembly]::LoadFrom($piaOffPath)
            foreach ($pn in 'IRibbonExtensibility', 'IRibbonUI', 'IRibbonControl') {
                $t = $piaOff.GetType("Microsoft.Office.Core.$pn")
                if (-not $t) { $t = $piaOff.GetType("Office.$pn") }
                if ($t) { $piaPairs += ,@($pn, $t.GUID) }
            }
        } catch { }
    }

    if ($piaPairs.Count -eq 0) {
        Note 'official PIAs not found on this machine - skipping the authoritative IID cross-check.'
        Note 'The IID constants below are then self-consistent only; run the PiaContractTests'
        Note 'unit tests on a machine with Visual Studio installed to validate them.'
    } else {
        foreach ($pair in $piaPairs) {
            $shortName = $pair[0]
            $piaGuid = $pair[1]
            $ours = $asm.GetType("PPTShortcutMaster.AddIn.Interop.$shortName")
            if (-not $ours) { Fail 'com' "type not found: $shortName"; continue }
            $g = $ours.GetCustomAttributesData() | Where-Object { $_.AttributeType.Name -eq 'GuidAttribute' }
            $ourGuid = if ($g) { [Guid][string]$g[0].ConstructorArguments[0].Value } else { [Guid]::Empty }
            if ($ourGuid -eq $piaGuid) { Ok "$shortName IID matches the official PIA ($piaGuid)" }
            else { Fail 'com' "$shortName IID is $ourGuid but the official PIA says $piaGuid. PowerPoint QueryInterfaces for the PIA value, gets E_NOINTERFACE, and abandons the add-in without a single callback or error." }
        }
    }

    $type = $asm.GetType('PPTShortcutMaster.AddIn.Connect')
    if (-not $type) { Fail 'com' 'type PPTShortcutMaster.AddIn.Connect not found in the DLL' }
    else {
        $instance = [Activator]::CreateInstance($type)
        $pUnk = [System.Runtime.InteropServices.Marshal]::GetIUnknownForObject($instance)
        foreach ($pair in @(
            @{ n = 'IDTExtensibility2';    g = 'B65AD801-ABAF-11D0-BB8B-00A0C90F2744' },
            @{ n = 'IRibbonExtensibility'; g = '000C0396-0000-0000-C000-000000000046' },
            @{ n = 'IDispatch';            g = '00020400-0000-0000-C000-000000000046' })) {

            $iid = [Guid]$pair.g
            $pIface = [IntPtr]::Zero
            $hr = [System.Runtime.InteropServices.Marshal]::QueryInterface($pUnk, [ref]$iid, [ref]$pIface)
            $qiResults[$pair.n] = ($hr -eq 0 -and $pIface -ne [IntPtr]::Zero)
            if ($qiResults[$pair.n]) { Ok "CCW exposes $($pair.n)" }
            else { Fail 'com' ("CCW does NOT expose {0} (hr=0x{1:X8}). Office QueryInterface fails, the add-in is abandoned silently and no ribbon tab appears. Almost always a missing [ComVisible(true)] on the interface." -f $pair.n, $hr) }
            if ($pIface -ne [IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::Release($pIface) | Out-Null }
        }
        [System.Runtime.InteropServices.Marshal]::Release($pUnk) | Out-Null
    }
} catch {
    Fail 'com' "could not build a CCW: $($_.Exception.Message)"
}
if ($failedLayer) { Write-Host ''; Write-Host "VERDICT: FAIL at layer '$failedLayer'." -ForegroundColor Red; exit 1 }

# ---------------------------------------------------------- 3. registration
Section '3. Registration'
if (-not [Environment]::Is64BitProcess) {
    Fail 'registration' 'this script is running in 32-bit PowerShell; it would read the wrong registry view'
}

$ip = "HKCU:\Software\Classes\CLSID\$ClassGuid\InprocServer32"
$ad = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId"

if (-not (Test-Path $ip) -or -not (Test-Path $ad)) {
    Fail 'registration' "not registered. Run: tools\register.ps1 -Configuration $Configuration"
} else {
    $cb = (Get-ItemProperty $ip).CodeBase
    if (-not $cb) { Fail 'registration' 'InprocServer32 has no CodeBase' }
    else {
        try {
            $target = ([System.Uri]$cb).LocalPath
            if (-not (Test-Path $target)) { Fail 'registration' "CodeBase target is missing: $target" }
            elseif ([System.IO.Path]::GetFullPath($target) -ne [System.IO.Path]::GetFullPath($dllPath)) {
                Fail 'registration' "CodeBase points at $target but this script is verifying $dllPath. Re-run register.ps1 with -Configuration $Configuration."
            }
            else { Ok "CodeBase -> $target" }
        } catch { Fail 'registration' "CodeBase is not a valid file URI: $cb" }
    }

    # LoadBehavior is what Office consults at startup. It is not sticky: Office
    # rewrites it after a failed load, and some shutdown paths clear the loaded
    # bit. Forcing it back to 3 is what makes this test meaningful.
    $lb = (Get-ItemProperty $ad).LoadBehavior
    if ($lb -ne 3) {
        Note "LoadBehavior was $lb - resetting to 3 (load at startup)"
        Set-ItemProperty -Path $ad -Name LoadBehavior -Value 3 -Type DWord
    }
    Ok "LoadBehavior = 3"
}

$res = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Resiliency\DisabledItems'
if (Test-Path $res) {
    Note 'Resiliency\DisabledItems exists - clearing it (Office blacklists add-ins that throw during load)'
    Remove-Item -Path $res -Recurse -Force
}
Ok 'no Resiliency blacklist'

if ($failedLayer) { Write-Host ''; Write-Host "VERDICT: FAIL at layer '$failedLayer'." -ForegroundColor Red; exit 1 }

if ($SkipLaunch) {
    Write-Host ''
    Write-Host 'VERDICT: checks 1-3 PASS. Skipped the live load (-SkipLaunch).' -ForegroundColor Yellow
    Write-Host 'That means the add-in is buildable, COM-correct and registered -'
    Write-Host 'but nothing yet proves PowerPoint will load it. Re-run without -SkipLaunch.'
    exit 0
}

# ---------------------------------------------------------- 4. live load
Section '4. Live load (starts PowerPoint and watches the log)'

$running = Get-Process POWERPNT -ErrorAction SilentlyContinue
if ($running) {
    Write-Host '  PowerPoint is already running. COM add-ins are only loaded at process' -ForegroundColor Yellow
    Write-Host '  start, so a new window in the existing process proves nothing.' -ForegroundColor Yellow
    Write-Host '  Close PowerPoint completely (check Task Manager for POWERPNT.EXE) and re-run.' -ForegroundColor Yellow
    Write-Host ''
    Write-Host "VERDICT: INCONCLUSIVE at layer 'load'." -ForegroundColor Yellow
    exit 2
}

# Baseline AFTER the step-2 probe, which itself writes a Bootstrap line.
$baseline = 0
$logFile = Join-Path $logDir ("pptsm-{0}.log" -f (Get-Date -Format 'yyyyMMdd'))
if (Test-Path $logFile) { $baseline = @(Get-Content $logFile -Encoding UTF8).Count }
Note "log baseline: $baseline line(s) in $logFile"

# Turn on the add-in's first-chance exception tracing for this run. If Office
# abandons the add-in because something threw in managed code - including during
# argument marshalling, before a callback body is ever entered - this is the only
# place it gets recorded. Removed again at the end so normal sessions stay quiet.
$traceFlag = Join-Path $env:APPDATA 'PPTShortcutMaster\trace-exceptions'
New-Item -ItemType Directory -Force -Path (Split-Path $traceFlag) | Out-Null
Set-Content -Path $traceFlag -Value 'enabled by tools\verify.ps1' -Encoding Ascii
Note 'exception tracing enabled for this run'

$ppt = @(
    'C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE',
    'C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE'
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $ppt) { Fail 'load' 'POWERPNT.EXE not found in the usual Office locations'; }
else {
    Note "starting $ppt"
    Start-Process -FilePath $ppt | Out-Null

    $connected = $null
    $lastBootShown = ''
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 2
        if (-not (Test-Path $logFile)) { continue }
        $lines = @(Get-Content $logFile -Encoding UTF8)
        if ($lines.Count -le $baseline) { continue }
        $new = $lines | Select-Object -Skip $baseline

        # "AddIn - OnConnection" is the first thing Office calls, and the only
        # proof that Office (not this script) instantiated the add-in.
        $hit = $new | Where-Object { $_ -match '\] AddIn - OnConnection' } | Select-Object -First 1
        if ($hit) { $connected = $hit; break }

        # Show progress, but only once per distinct line - the poll loop would
        # otherwise reprint the same Bootstrap line every two seconds.
        $boot = $new | Where-Object { $_ -match '\] Bootstrap - .*POWERPNT' } | Select-Object -Last 1
        if ($boot -and $boot -ne $lastBootShown) {
            $lastBootShown = $boot
            Write-Host "         host confirmed: $boot"
        }
    }

    if ($connected) {
        Ok "Office called OnConnection: $connected"
        $lines = @(Get-Content $logFile -Encoding UTF8)
        $new = $lines | Select-Object -Skip $baseline

        # OnConnection alone only proves the lifecycle contract works. The ribbon is a
        # separate interface (IRibbonExtensibility) reached by a separate QueryInterface,
        # so it can be broken while OnConnection is fine - report both stages.
        # ASCII anchors only. This file is BOM-less, so PowerShell 5.1 decodes it with the ANSI
        # code page and a Chinese literal here never matches the UTF-8 log -- the two CJK
        # alternatives this line used to carry were dead, masked by the ASCII ones.
        # Worse, after the 1.0.2 lifecycle fix initialization no longer always logs
        # 'OnStartupComplete' (an add-in connected late self-initializes from OnConnection),
        # so that anchor alone would have gone quiet and printed success without its evidence.
        # '(thread=N, hook=0x...)' is logged only when the keyboard hook is really installed,
        # which is the outcome we actually care about.
        $ribbon = $new | Where-Object { $_ -match 'GetCustomUI' } | Select-Object -First 1
        if ($ribbon) { Ok "ribbon stage reached: $($ribbon.Trim())" }
        else { Fail 'ribbon' 'OnConnection fired but PowerPoint never asked for the ribbon XML - IRibbonExtensibility is not being reached, so no tab will appear' }

        $started = @($new | Where-Object { $_ -match 'OnStartupComplete|\(thread=\d+,\s*hook=0x' })
        if ($started.Count -gt 0) { foreach ($l in $started) { Ok $l.Trim() } }
        else { Fail 'load' 'ribbon loaded but the keyboard hook was never installed - initialization did not run (see the connect mode in the OnConnection line and DISTRIBUTION_COMPAT.md section 1)' }
        $err = $new | Where-Object { $_ -match '\[ERROR\]' }
        if ($err) { foreach ($l in $err) { Fail 'load' $l.Trim() } }
    } else {
        Fail 'load' "PowerPoint started but never called OnConnection within $TimeoutSeconds s. Check the log tail below and run tools\doctor.ps1."
    }
}

# ---------------------------------------------------------- 5. verdict
Section '5. Verdict'
if (Test-Path $traceFlag) { Remove-Item $traceFlag -Force -ErrorAction SilentlyContinue }

if ((Test-Path $logFile) -and $baseline -gt 0) {
    $all = @(Get-Content $logFile -Encoding UTF8)
    if ($all.Count -gt $baseline) {
        $fc = @($all | Select-Object -Skip $baseline | Where-Object { $_ -match '\] FirstChance - ' })
        if ($fc.Count -gt 0) {
            Write-Host "  First-chance exceptions seen inside PowerPoint ($($fc.Count)):" -ForegroundColor Yellow
            $fc | Select-Object -First 25 | ForEach-Object { Write-Host "    $_" }
            Write-Host ''
        }
    }
}

if (Test-Path $logFile) {
    Write-Host '  Newest log lines:'
    Get-Content $logFile -Encoding UTF8 -Tail 12 | ForEach-Object { Write-Host "    $_" }
}
Write-Host ''
if (-not $failedLayer) {
    Write-Host '  VERDICT: PASS - PowerPoint loaded the add-in.' -ForegroundColor Green
    Write-Host '  Look for the ribbon tab labelled in Chinese ("kuai jie jian").'
    Write-Host '  A confirmation dialog should also have appeared on first successful load;'
    Write-Host '  the ribbon "load status" button re-shows it at any time.'
    Write-Host ''
    Write-Host "  Log file: $logFile"
    exit 0
} else {
    Write-Host "  VERDICT: FAIL at layer '$failedLayer'." -ForegroundColor Red
    Write-Host ''
    Write-Host '  What each layer means:'
    Write-Host '    build        - the DLL or a dependency is missing; rebuild.'
    Write-Host '    com          - the DLL cannot satisfy Office QueryInterface; a [ComVisible]'
    Write-Host '                   or interface GUID is wrong. Nothing to do with the registry.'
    Write-Host '    registration - CodeBase / LoadBehavior is wrong; re-run register.ps1.'
    Write-Host '    load         - everything above is fine but Office still did not call back.'
    Write-Host '                   Run tools\doctor.ps1 and read the log tail above.'
    Write-Host '    ribbon       - the lifecycle works but IRibbonExtensibility is never reached,'
    Write-Host '                   so the tab will not appear even though shortcuts do.'
    Write-Host ''
    Write-Host "  Log file: $logFile"
    exit 1
}
