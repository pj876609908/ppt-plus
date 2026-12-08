# gate-selftest.ps1 -- drives PowerPoint end-to-end and proves the foreground gate works,
# without a human pressing keys.
#
# Why this exists: the foreground-gate bug only reproduces inside a live PowerPoint with
# real keystrokes, and every attempt to diagnose it cost a round trip with the user.
# This closes the loop: it injects a chord, then reads what the add-in's own hook decided
# from the log, and checks the slide geometry actually changed. Pass/fail per scenario.
#
# Chord used: Ctrl+Alt+C -> center_on_slide. Chosen deliberately: its context requirement
# is ShapeSelected (one shape), whereas the alignment commands need MultipleShapes, and
# PowerShell cannot build the SAFEARRAY that Shapes.Range(Variant) wants.
#
# It needs three things to line up:
#   - the add-in registered and loading (tools\verify.ps1 proves that half)
#   - ignoreInjectedKeys = false, because SendInput marks every injected key as injected and
#     the hook drops those by default (this script flips it, then restores it)
#   - PowerPoint already running with a document
#
# Usage:
#   powershell -ExecutionPolicy Bypass -File tools\gate-selftest.ps1
#
# Exit code = number of failed scenarios.
#
# ASCII only: Windows PowerShell 5.1 decodes BOM-less .ps1 with the ANSI codepage.

param(
    [switch]$LeaveSettings
)

$ErrorActionPreference = 'Stop'

if (-not ('KeyInject' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class KeyInject {
    // INPUT is a UNION: cbSize must be sizeof of the whole union, 40 bytes on x64.
    // Declaring INPUT as {uint type; KEYBDINPUT ki;} yields 32 and SendInput then fails
    // with ERROR_INVALID_PARAMETER (87) after injecting nothing at all -- a silent no-op
    // that looks exactly like "the hook never received my key". This cost a debug cycle.
    [StructLayout(LayoutKind.Sequential)] struct MOUSEINPUT { public int dx; public int dy; public int mouseData; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Sequential)] struct KEYBDINPUT { public ushort wVk; public ushort wScan; public uint dwFlags; public uint time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Explicit)] struct INPUTUNION { [FieldOffset(0)] public MOUSEINPUT mi; [FieldOffset(0)] public KEYBDINPUT ki; }
    [StructLayout(LayoutKind.Sequential)] struct INPUT { public uint type; public INPUTUNION u; }

    [DllImport("user32.dll", SetLastError = true)] static extern uint SendInput(uint n, INPUT[] p, int cb);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder s, int max);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);

    const uint KB = 1;
    const uint UP = 2;
    public static int LastError;
    public static int StructSize { get { return Marshal.SizeOf(typeof(INPUT)); } }
    public static uint Sent { get; private set; }

    /// <summary>
    /// Press each of downs, then release each of ups, one SendInput per event.
    ///
    /// Scan codes are REQUIRED for the modifiers. Injecting VK_CONTROL / VK_MENU with
    /// wScan = 0 makes SendInput report success while GetAsyncKeyState never shows them
    /// held, so the add-in reads the following letter as a bare key and the chord test
    /// quietly measures nothing. That false negative cost a debug cycle here: pass the
    /// real scan code (Ctrl=29, Alt=56, Tab=15, C=46, L=38).
    /// </summary>
    public static bool Chord(ushort[] vks, ushort[] scans) {
        int n = vks.Length;
        for (int i = 0; i < n; i++) { if (!Event(vks[i], scans[i], 0)) return false; System.Threading.Thread.Sleep(SeparationMs); }
        for (int i = n - 1; i >= 0; i--) { if (!Event(vks[i], scans[i], UP)) return false; System.Threading.Thread.Sleep(SeparationMs); }
        return true;
    }
    public const int SeparationMs = 70;

    static bool Event(ushort vk, ushort scan, uint flags) {
        INPUT[] ins = new INPUT[1];
        ins[0].type = KB; ins[0].u.ki.wVk = vk; ins[0].u.ki.wScan = scan; ins[0].u.ki.dwFlags = flags;
        Sent = SendInput(1, ins, Marshal.SizeOf(typeof(INPUT)));
        LastError = Marshal.GetLastWin32Error();
        return Sent == 1;
    }

    public static string FgInfo() {
        IntPtr fg = GetForegroundWindow();
        if (fg == IntPtr.Zero) return "hwnd=0(none)";
        uint pid; GetWindowThreadProcessId(fg, out pid);
        StringBuilder sb = new StringBuilder(256);
        GetClassName(fg, sb, sb.Capacity);
        return "hwnd=0x" + fg.ToInt64().ToString("X") + " pid=" + pid + " class=" + sb +
               (IsWindowVisible(fg) ? "" : " [hidden]");
    }

    public static bool Focus(IntPtr h) { return SetForegroundWindow(h); }
}
'@ -Language CSharp
}

# --- VK codes -----------------------------------------------------------------
# [ushort[]] is not a PowerShell type accelerator; the array cast needs the full name.
# Scan codes matter: see the comment on Chord() above.
$VK_CTRL = 0x11; $VK_ALT = 0x12; $VK_TAB = 0x09; $VK_C = 0x43
$CHORD_VKS   = [System.UInt16[]]@($VK_CTRL, $VK_ALT, $VK_C)
$CHORD_SCANS = [System.UInt16[]]@(29, 56, 46)
$ALT_TAB_VKS   = [System.UInt16[]]@($VK_ALT, $VK_TAB)
$ALT_TAB_SCANS = [System.UInt16[]]@(56, 15)

$logFile = Join-Path $env:APPDATA ('PPTShortcutMaster\Logs\pptsm-' + (Get-Date -Format 'yyyyMMdd') + '.log')
$settingsFile = Join-Path $env:APPDATA 'PPTShortcutMaster\Config\settings.json'
$backup = Join-Path $env:TEMP 'pptsm-settings.gate-selftest.bak'

function CountOf([string]$path) { if (Test-Path $path) { @(Get-Content $path -Encoding UTF8).Count } else { 0 } }
function Wait-New([int]$base, [int]$maxMs = 6000) {
    $deadline = (Get-Date).AddMilliseconds($maxMs)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 200
        $all = @(Get-Content $logFile -Encoding UTF8)
        if ($all.Count -gt $base) { return @($all | Select-Object -Skip $base) }
    }
    return @()
}
function Has($lines, [string]$pattern) { @($lines | Where-Object { $_ -match $pattern }).Count -gt 0 }
function FirstLines($lines, [int]$n) {
    $arr = @($lines)
    if ($arr.Count -eq 0) { return '(no new log lines)' }
    return ($arr | Select-Object -First $n | ForEach-Object { $_.Trim() }) -join ' / '
}

$results = New-Object Collections.ArrayList
function Check([string]$name, [bool]$ok, [string]$detail) {
    $tag = if ($ok) { 'PASS' } else { 'FAIL' }
    Write-Host "  [$tag] $name" -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
    if ($detail) { foreach ($d in ($detail -split "`n")) { Write-Host "         $d" } }
    [void]$results.Add([pscustomobject]@{ Name = $name; Ok = $ok })
}

Write-Host ''
Write-Host '===== foreground gate self-test ====='

if ([KeyInject]::StructSize -ne 40) {
    Write-Host "  [FAIL] sizeof(INPUT)=$([KeyInject]::StructSize), expected 40 -- SendInput would inject nothing" -ForegroundColor Red
    exit 1
}

# --- settings: injected keys must reach the processor -------------------------
$restored = $false
function Restore-Settings {
    if ($script:restored) { return }
    $script:restored = $true
    if (Test-Path $backup) {
        $bt = (Get-Content $backup -Raw).TrimStart([char]0xFEFF)
        [IO.File]::WriteAllText($settingsFile, $bt, (New-Object Text.UTF8Encoding($false)))
        Write-Host '  settings.json restored'
    }
}

if (Test-Path $settingsFile) {
    Copy-Item $settingsFile $backup -Force
    $txt = (Get-Content $settingsFile -Raw).TrimStart([char]0xFEFF)
    $j = $txt | ConvertFrom-Json
    if ($j.ignoreInjectedKeys -eq $true) {
        Write-Host '  NOTE: ignoreInjectedKeys was true; this test cannot inject keys with it on.' -ForegroundColor Yellow
        Write-Host '        The add-in must be reloaded for the change to take effect, so set it'
        Write-Host '        in settings.json and restart PowerPoint, or run this test via verify.ps1.'
    }
    $j.ignoreInjectedKeys = $false
    $j.logAllKeyEvents = $true
    [IO.File]::WriteAllText($settingsFile, ($j | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($false)))
}

# --- PowerPoint ---------------------------------------------------------------
$ppt = Get-Process POWERPNT -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $ppt) {
    Write-Host '  [FAIL] PowerPoint is not running. Start it (tools\verify.ps1 does) and re-run.' -ForegroundColor Red
    Restore-Settings
    exit 1
}
$app = [Activator]::CreateInstance([Type]::GetTypeFromCLSID([Guid]'91493441-5A91-11CF-8700-00AA0060263B'))
if ($app.Presentations.Count -eq 0) { [void]$app.Presentations.Add(-1) }
$pres = $app.Presentations.Item(1)
if ($pres.Slides.Count -eq 0) { [void]$pres.Slides.Add(1, 12) }
$slide = $pres.Slides.Item(1)

$shape = $null
foreach ($s in $slide.Shapes) { if ($s.Name -eq 'GATE_TEST') { $shape = $s } }
if (-not $shape) { $shape = $slide.Shapes.AddShape(1, 200, 200, 120, 80); $shape.Name = 'GATE_TEST' }

$slideW = [double]$pres.PageSetup.SlideWidth
$shapeW = [double]$shape.Width
# center_on_slide keeps size and centers on the slide, so the expected Left is exact.
$expectLeft = [math]::Round(($slideW - $shapeW) / 2.0, 1)
$pptHwnd = [IntPtr]$ppt.MainWindowHandle
Write-Host "  ppt pid=$($ppt.Id)  slide width=$slideW  expected centered Left=$expectLeft"

function Reset-Shape {
    $shape.Left = 200; $shape.Top = 200
    $shape.Select()
    Start-Sleep -Milliseconds 350     # let the 150ms context snapshot refresh
}
function Press-Chord {
    $b = CountOf $logFile
    $ok = [KeyInject]::Chord($CHORD_VKS, $CHORD_SCANS)
    $l = Wait-New $b
    return @{ injected = $ok; lines = $l; fg = [KeyInject]::FgInfo() }
}
function LeftNow { return [math]::Round([double]$shape.Left, 1) }

# --- scenario 1: PowerPoint genuinely foreground ------------------------------
[void][KeyInject]::Focus($pptHwnd)
Reset-Shape
$r = Press-Chord
$hit = Has $r.lines 'center_on_slide'
$rejected = Has $r.lines 'verdict='
$moved = (LeftNow) -eq $expectLeft
Check '1. chord fires and executes while PowerPoint is foreground' ($hit -and -not $rejected -and $moved) `
    ("foreground: $($r.fg)`nLeft after: $(LeftNow) (expected $expectLeft)`n$(FirstLines $r.lines 3)")

# --- scenario 2: the regression -- Alt+Tab away and back ----------------------
# The exact sequence that used to kill the gate for the rest of the session: the first
# successful chord swallowed Alt's key-up, so a later Alt+Tab left the shell's switcher
# holding the foreground, and every subsequent chord was rejected as "not this PowerPoint".
Reset-Shape
[void][KeyInject]::Chord($ALT_TAB_VKS, $ALT_TAB_SCANS)      # switch away
Start-Sleep -Milliseconds 900
$away = [KeyInject]::FgInfo()
[void][KeyInject]::Chord($ALT_TAB_VKS, $ALT_TAB_SCANS)      # switch back
Start-Sleep -Milliseconds 900
$back = [KeyInject]::FgInfo()
[void][KeyInject]::Focus($pptHwnd)
Start-Sleep -Milliseconds 400
Reset-Shape
$r2 = Press-Chord
$hit2 = Has $r2.lines 'center_on_slide'
$rej2 = Has $r2.lines 'verdict='
$moved2 = (LeftNow) -eq $expectLeft
Check '2. chord STILL fires after Alt+Tab away and back' ($hit2 -and -not $rej2 -and $moved2) `
    ("away: $away`nback: $back`nLeft after: $(LeftNow) (expected $expectLeft)`n$(FirstLines $r2.lines 3)")

# --- scenario 3: a real foreign app must NOT be swallowed ---------------------
# Guards the other direction: the grace window must not degrade into "assume PowerPoint".
# Notepad is visible and titled, so the gate has to classify it as Foreign.
$np = Start-Process notepad -PassThru
# The gate's rejection log is throttled to one line per 5s per reason, and scenario 2's
# alt-tab already consumed that budget. Without this pause scenario 3 reads "no log lines"
# and looks like a gate bug when it is only the throttle.
Start-Sleep -Seconds 6
$npFg = ''
for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep -Milliseconds 300
    if ($np.MainWindowHandle -ne 0) { [void][KeyInject]::Focus([IntPtr]$np.MainWindowHandle) }
    $npFg = [KeyInject]::FgInfo()
    if ($npFg -match 'Notepad') { break }
}
Reset-Shape
$r3 = Press-Chord
$rej3 = Has $r3.lines 'verdict='
$hit3 = Has $r3.lines 'center_on_slide'
$untouched = (LeftNow) -eq 200.0
# If focus never landed on Notepad the scenario measured nothing, so say so instead of
# reporting a failure -- an injection/focus problem looks identical to a gate bug here.
if ($npFg -notmatch 'Notepad' -or -not $r3.injected) {
    Check '3. chord is passed through while Notepad is foreground' $false `
        "SKIPPED/INVALID: could not put Notepad in the foreground (fg=$($npFg), injected=$($r3.injected))"
} else {
    Check '3. chord is passed through while Notepad is foreground' ($rej3 -and -not $hit3 -and $untouched) `
        ("foreground: $($r3.fg)`nLeft after: $(LeftNow) (expected unchanged 200)`n$(FirstLines $r3.lines 3)")
}
Stop-Process -Id $np.Id -Force -ErrorAction SilentlyContinue

# --- report -------------------------------------------------------------------
[void][KeyInject]::Focus($pptHwnd)
$bad = @($results | Where-Object { -not $_.Ok })
Write-Host ''
if ($bad.Count -eq 0) { Write-Host '  VERDICT: PASS (3/3)' -ForegroundColor Green }
else {
    Write-Host "  VERDICT: FAIL ($($bad.Count) of $($results.Count))" -ForegroundColor Red
    foreach ($b in $bad) { Write-Host "    - $($b.Name)" -ForegroundColor Red }
}
if ($LeaveSettings) { Write-Host '  (--LeaveSettings: ignoreInjectedKeys left off)' } else { Restore-Settings }
exit $bad.Count
