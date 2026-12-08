# keyprobe.ps1 -- READ-ONLY keyboard/foreground observer. Does not touch the add-in.
#
# Why this exists: the add-in's own log proves that during a real session the
# foreground gate rejected every key (6 throttled "not foreground" lines,
# keydown counter growing to 137) while the diagnostic button -- running on the
# PowerPoint UI thread -- reported "ownHost=True, class=PPTFrameClass" for the
# very same window at the very same minutes. Same process, same function,
# opposite answers. The gate's inputs at the moment of a keypress are the only
# missing datum, and no amount of reading the add-in log can produce them
# because nothing on the hook path captures the raw foreground window.
#
# This script installs its OWN low-level keyboard hook (in a separate process,
# outside PowerPoint) and records, for every key-down, what a hook callback
# thread sees as the foreground window -- plus a 60 ms baseline of what an
# ordinary thread sees. Comparing the two answers the open question directly.
#
# It never swallows a key: the callback always calls CallNextHookEx and returns 0.
# It writes no file from inside the callback (a callback that does IO risks the
# LowLevelHooksTimeout removal); records go to a queue and are flushed by the
# main thread.
#
# Usage:
#   powershell -ExecutionPolicy Bypass -File tools\keyprobe.ps1 -Seconds 120
#   then reproduce in PowerPoint (open a deck, select shapes, press the shortcut)
#   CSV: $env:TEMP\pptsm-keyprobe.csv   (I read this myself, you don't need to open it)

param(
    [int]$Seconds = 120,
    [string]$Out = "$env:TEMP\pptsm-keyprobe.csv"
)

$ErrorActionPreference = 'Stop'

# ASCII only on purpose: Windows PowerShell 5.1 decodes BOM-less .ps1 with the
# ANSI codepage, so any non-ASCII literal here would arrive mangled.

$src = @'
using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public static class KeyProbe
{
    [StructLayout(LayoutKind.Sequential)]
    struct KBDLLHOOKSTRUCT
    {
        public uint vkCode;
        public uint scanCode;
        public uint flags;
        public uint time;
        public IntPtr dwExtraInfo;
    }

    delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

    const int WH_KEYBOARD_LL = 13;
    const int WM_KEYDOWN = 0x0100;
    const int WM_SYSKEYDOWN = 0x0104;
    const int LLKHF_EXTENDED = 0x01;
    const int LLKHF_LOWER_IL_INJECTED = 0x02;
    const int LLKHF_INJECTED = 0x10;
    const int LLKHF_ALTDOWN = 0x20;
    const int LLKHF_UP = 0x80;
    const uint GA_ROOT = 2;

    [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);
    [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] static extern bool UnhookWindowsHookEx(IntPtr hhk);
    [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hWnd, StringBuilder s, int max);
    [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);
    [DllImport("user32.dll")] static extern short GetAsyncKeyState(int vk);
    [DllImport("user32.dll")] static extern int GetMessage(out MSG m, IntPtr h, uint min, uint max);
    [DllImport("user32.dll")] static extern IntPtr PostThreadMessage(int idThread, uint msg, IntPtr w, IntPtr l);
    [DllImport("kernel32.dll")] static extern int GetCurrentThreadId();
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern IntPtr GetModuleHandle(string name);

    [StructLayout(LayoutKind.Sequential)]
    struct MSG { public IntPtr hwnd; public uint message; public IntPtr wParam; public IntPtr lParam; public uint time; public int x; public int y; }

    public static readonly ConcurrentQueue<string> Lines = new ConcurrentQueue<string>();

    static HookProc _proc;          // rooted in a static field: a collected delegate crashes the process
    static IntPtr _hook = IntPtr.Zero;
    static int _threadId;
    static volatile bool _stop;
    static int _ownPid = Process.GetCurrentProcess().Id;

    static string Cls(IntPtr h)
    {
        if (h == IntPtr.Zero) return "-";
        StringBuilder sb = new StringBuilder(128);
        try { int n = GetClassName(h, sb, sb.Capacity); return n > 0 ? sb.ToString(0, n) : "?"; }
        catch { return "!"; }
    }

    /// <summary>hwnd|pid|root|class for the current foreground window.</summary>
    static string Fg()
    {
        IntPtr fg = GetForegroundWindow();
        uint pid;
        if (fg == IntPtr.Zero) return "ZERO|-|-|-";
        GetWindowThreadProcessId(fg, out pid);
        IntPtr root = GetAncestor(fg, GA_ROOT);
        return fg.ToInt64().ToString("X") + "|" + pid + "|" +
               (root == IntPtr.Zero ? "-" : root.ToInt64().ToString("X")) + "|" + Cls(fg);
    }

    static string Mods()
    {
        // Same call the add-in uses, so injected-vs-physical and modifier skew are visible.
        StringBuilder b = new StringBuilder(16);
        if ((GetAsyncKeyState(0x11) & 0x8000) != 0) b.Append('C');
        if ((GetAsyncKeyState(0x12) & 0x8000) != 0) b.Append('A');
        if ((GetAsyncKeyState(0x10) & 0x8000) != 0) b.Append('S');
        if ((GetAsyncKeyState(0x5B) & 0x8000) != 0) b.Append('W');
        return b.Length == 0 ? "-" : b.ToString();
    }

    static IntPtr Callback(int nCode, IntPtr wParam, IntPtr lParam)
    {
        if (nCode >= 0)
        {
            try
            {
                int msg = wParam.ToInt32();
                bool down = msg == WM_KEYDOWN || msg == WM_SYSKEYDOWN;
                bool up = msg == 0x0101 || msg == 0x0105;
                if (down || up)
                {
                    KBDLLHOOKSTRUCT d = (KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(KBDLLHOOKSTRUCT));
                    int f = (int)d.flags;
                    string kind = down ? "DOWN" : "UP";
                    Lines.Enqueue(string.Join(",",
                        Environment.TickCount,
                        "HOOK",
                        kind,
                        d.vkCode,
                        "0x" + f.ToString("X"),
                        (f & LLKHF_INJECTED) != 0 ? "INJECTED" : "-",
                        (f & LLKHF_LOWER_IL_INJECTED) != 0 ? "LOWERIL" : "-",
                        (f & LLKHF_ALTDOWN) != 0 ? "ALTDOWN" : "-",
                        (f & LLKHF_EXTENDED) != 0 ? "EXT" : "-",
                        Mods(),
                        Fg()));
                }
            }
            catch (Exception ex)
            {
                Lines.Enqueue(Environment.TickCount + ",HOOK,ERROR,,,," + ex.GetType().Name + ",,");
            }
        }
        // Pure observer: never return non-zero, never break the chain.
        return CallNextHookEx(_hook, nCode, wParam, lParam);
    }

    static void ThreadMain()
    {
        _threadId = GetCurrentThreadId();
        _proc = Callback;
        _hook = SetWindowsHookEx(WH_KEYBOARD_LL, _proc, GetModuleHandle(null), 0);
        if (_hook == IntPtr.Zero)
        {
            Lines.Enqueue("0,SETUP,HOOKFAILED," + Marshal.GetLastWin32Error() + ",,,,");
            return;
        }
        Lines.Enqueue("0,SETUP,HOOKED,thread=" + _threadId + ",,,,");
        MSG m;
        while (GetMessage(out m, IntPtr.Zero, 0, 0) != 0) { if (_stop) break; }
        try { UnhookWindowsHookEx(_hook); } catch { }
        _hook = IntPtr.Zero;
    }

    public static void Start()
    {
        Thread t = new Thread(ThreadMain);
        t.IsBackground = true;
        t.SetApartmentState(ApartmentState.STA);
        t.Start();
        for (int i = 0; i < 100 && _hook == IntPtr.Zero; i++) Thread.Sleep(20);
    }

    public static void Stop()
    {
        _stop = true;
        if (_threadId != 0) { try { PostThreadMessage(_threadId, 0x0012, IntPtr.Zero, IntPtr.Zero); } catch { } }
    }

    /// <summary>Baseline: foreground as seen by the calling (normal) thread.</summary>
    public static string Baseline()
    {
        return Environment.TickCount + ",BASE,FG," + Fg() + ",ownPid=" + _ownPid;
    }

    public static string PowerpointWindows()
    {
        StringBuilder b = new StringBuilder(256);
        try
        {
            foreach (Process p in Process.GetProcessesByName("POWERPNT"))
            {
                b.Append("POWERPNT pid=" + p.Id + ";");
                foreach (WindowList.ProcessWindow w in WindowList.Of(p.Id))
                    b.Append(" hwnd=0x" + w.Hwnd.ToInt64().ToString("X") + " class=" + w.Class + " title=" + w.Title + ";");
            }
        }
        catch (Exception ex) { b.Append("enumerate failed: " + ex.Message); }
        if (b.Length == 0) b.Append("no POWERPNT process running");
        return b.ToString();
    }
}

public static class WindowList
{
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int max);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern int GetWindowTextLength(IntPtr h);

    public struct ProcessWindow { public IntPtr Hwnd; public string Class; public string Title; }

    public static System.Collections.Generic.List<ProcessWindow> Of(int pid)
    {
        var list = new System.Collections.Generic.List<ProcessWindow>();
        uint target = (uint)pid;
        EnumWindows(delegate (IntPtr h, IntPtr l)
        {
            uint wpid;
            GetWindowThreadProcessId(h, out wpid);
            if (wpid == target && IsWindowVisible(h))
            {
                var sb = new StringBuilder(128);
                GetClassName(h, sb, sb.Capacity);
                string title = "";
                int len = GetWindowTextLength(h);
                if (len > 0)
                {
                    var tb = new StringBuilder(len + 1);
                    GetWindowText(h, tb, tb.Capacity);
                    title = tb.ToString();
                }
                list.Add(new ProcessWindow { Hwnd = h, Class = sb.ToString(), Title = title });
            }
            return true;
        }, IntPtr.Zero);
        return list;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int max);
}
'@

# Guard: Add-Type fails if the type already exists in this session (script re-run
# in the same console), which is noise, not a real error.
if (-not ('KeyProbe' -as [type])) { Add-Type -TypeDefinition $src -Language CSharp }

function Write-Line([string]$text) {
    $script:writer.WriteLine($text)
}

$fi = New-Object IO.FileInfo($Out)
if (-not $fi.Directory.Exists) { $fi.Directory.Create() }
$script:writer = [IO.StreamWriter]::new($Out, $false, [Text.UTF8Encoding]::new($false))

Write-Line "ts_ms,source,kind,a,b,c,d,e,f,g"
Write-Line "0,HEADER,START,pid=$PID,seconds=$Seconds,note=foreground gate observer"
Write-Line ("0,HEADER," + ([KeyProbe]::PowerpointWindows()))
"[keyprobe] observing for $Seconds s -> $Out"
"[keyprobe] " + ([KeyProbe]::PowerpointWindows())

[KeyProbe]::Start()
$t0 = [Environment]::TickCount
$prevFg = 'INITIAL'
$drained = 0

try {
    while ($true) {
        $elapsed = ([Environment]::TickCount - $t0) / 1000.0
        if ($elapsed -ge $Seconds) { break }

        # Baseline: foreground as seen by an ordinary thread. Written only on change,
        # so every real foreground switch is pinned without flooding the CSV.
        # Field 3 of Baseline() is "hwnd|pid|root|class".
        $parts = ([KeyProbe]::Baseline()) -split ','
        if ($parts[3] -ne $prevFg) {
            Write-Line ("{0},BASE,FGCHANGE,{1},,," -f $parts[0], $parts[3])
            $prevFg = $parts[3]
        }

        # Drain hook records. No IO happens on the hook thread itself.
        $q = [KeyProbe]::Lines
        while ($q.Count -gt 0) {
            $line = $null
            if ($q.TryDequeue([ref]$line)) { Write-Line $line; $drained++ }
        }

        Start-Sleep -Milliseconds 60
    }
}
finally {
    while ([KeyProbe]::Lines.Count -gt 0) {
        $line = $null
        if ([KeyProbe]::Lines.TryDequeue([ref]$line)) { Write-Line $line; $drained++ }
    }
    [KeyProbe]::Stop()
    Write-Line "0,HEADER,STOP,records=$drained,,,"
    $script:writer.Flush(); $script:writer.Dispose()
}

"[keyprobe] done. $drained hook records + foreground changes -> $Out"
"[keyprobe] next: tell me 'done', I read the CSV."
