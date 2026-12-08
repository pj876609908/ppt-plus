using System;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Threading;
using PPTShortcutMaster.AddIn.Interop;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.AddIn.Keyboard
{
    /// <summary>
    /// 前台窗口判定（规划 §7.1「仅在 PowerPoint 前台时处理」）。
    ///
    /// 与 PoC 的区别：PoC 判断前台进程名是否为 POWERPNT。插件运行在 PowerPoint 进程内，
    /// 因此直接比较「前台窗口是否属于本进程」更准确，并且天然解决了多实例路由问题
    /// （规划 §13「多个 PowerPoint 实例」）——每个实例只在属于自己的窗口前台时响应。
    ///
    /// ⚠ 但「前台窗口属于本进程」这一条**不能**作为唯一的判据，这是本文件曾经的最大缺陷：
    /// Windows 在切换前台时会把前台**临时**交给一些不属于任何应用窗口的系统窗口
    /// （Alt+Tab 切换器 MultitaskingViewFrame、前台交接用的 ForegroundStaging、托盘溢出、
    /// 触摸键盘等），它们属于 explorer / 输入法一类的进程。低级键盘钩子的回调发生在
    /// 系统把按键投递给目标窗口**之前**，正好落在这些窗口的存活时间里，于是：
    ///
    ///   用户在 PowerPoint 里按键 → GetForegroundWindow() 报的是 explorer 的窗口
    ///   → 判定「不是前台」→ 按键被放行 → 快捷键永久失效，直到用鼠标点一下 PowerPoint
    ///
    /// 实测证据（2026-12-07，日志 17:41:09 之后 130+ 次按键全部在此被挡，
    /// 而同一时刻从 UI 线程问同一个函数得到的是 ownHost=True）：见
    /// docs/IMPLEMENTATION_NOTES.md §6.3。
    /// 因此这里改成「分类 + 宽限」而不是「二选一」，并把拒绝时的原始事实写进日志和功能区标签。
    /// </summary>
    internal static class ForegroundWatcher
    {
        private const string LogSource = "Foreground";

        private static readonly int OwnPid = GetCurrentPid();

        /// <summary>
        /// 前台属于「壳层」进程（explorer 等）时的宽容上限（毫秒）。
        /// 超过这个时间就不再认为用户还在 PowerPoint 里，避免把按键泄漏给别的应用。
        /// </summary>
        private const int DefaultGraceMs = 1500;
        private const int MinGraceMs = 0;
        private const int MaxGraceMs = 10000;

        /// <summary>
        /// 已知「会临时抢到前台但用户并没有真的切走」的系统窗口类名。
        /// 判据不止这一条（还有「壳层进程」和「窗口不可见」），列出来是为了覆盖
        /// 可见的切换器界面。类名用精确匹配，避免误伤同名前缀的应用窗口。
        /// </summary>
        private static readonly string[] TransientClasses = new string[]
        {
            "MultitaskingViewFrame",                      // Alt+Tab / Win+Tab 切换器
            "XamlExplorerHostIslandWindow",               // Win11 切换器的宿主岛
            "ForegroundStaging",                          // 前台交接暂存窗口
            "TaskListThumbnailWnd",                       // 任务栏悬停预览
            "Shell_TrayWnd",                              // 点任务栏切换时的中间态
            "Shell_SecondaryTrayWnd",
            "NotifyIconOverflowWindow",                   // 托盘溢出
            "TopLevelWindowForOverflowXamlIsland",
            "EdgeUiInputTopWndClass"                      // 触摸键盘
        };

        /// <summary>
        /// 插件自己弹出的窗口（WPF 设置窗口）。
        /// 它同样属于 POWERPNT 进程，但用户在其中输入时绝不能触发自定义快捷键，
        /// 所以要从「前台是本宿主」中排除掉。
        /// </summary>
        private static volatile IntPtr _ownUiWindow = IntPtr.Zero;

        /// <summary>上一次判定为「前台就是本宿主」的时刻（Environment.TickCount 基准）。</summary>
        private static volatile int _lastHostTick;

        private static int _graceMs = DefaultGraceMs;
        private static uint _shellPid;
        private static bool _shellPidResolved;
        private static bool _pidUnavailableLogged;

        // 判定次数统计：排障时用来区分「钩子没收到键」和「收到了但被闸门挡住」。
        private static long _hostCount;
        private static long _transientCount;
        private static long _foreignCount;
        private static long _ownUiCount;
        private static long _noWindowCount;

        private static volatile string _lastRejectDetail;
        private static volatile string _lastRejectWindow;

        private static int GetCurrentPid()
        {
            try { return Process.GetCurrentProcess().Id; }
            catch { return 0; }
        }

        public static int OwnProcessId { get { return OwnPid; } }

        /// <summary>宽容窗口（毫秒）。0 = 关闭宽容，退化成「前台必须属于本进程」的严格判据。</summary>
        public static int ForegroundGraceMs
        {
            get { return _graceMs; }
            set
            {
                int v = value < MinGraceMs ? MinGraceMs : (value > MaxGraceMs ? MaxGraceMs : value);
                _graceMs = v;
            }
        }

        /// <summary>最近一次拒绝放行按键时看到的原始事实，供日志与功能区标签显示。</summary>
        public static string LastRejectDetail { get { return _lastRejectDetail; } }

        /// <summary>同一事实的精简版（只有窗口和进程），给功能区那种窄标签用。</summary>
        public static string LastRejectWindow { get { return _lastRejectWindow; } }

        public static void SetOwnUiWindow(IntPtr hwnd)
        {
            _ownUiWindow = hwnd;
            LogService.Instance.Info(LogSource,
                hwnd == IntPtr.Zero
                    ? "插件设置窗口已关闭，快捷键恢复响应。"
                    : "插件设置窗口已打开（hwnd=0x" + hwnd.ToInt64().ToString("X") +
                      "）。它在前台期间所有按键都会被放行——否则录入快捷键时会直接触发命令。");
        }

        /// <summary>插件自己的设置窗口当前是否已登记（打开着）。</summary>
        public static bool OwnUiWindowOpen { get { return _ownUiWindow != IntPtr.Zero; } }

        /// <summary>前台窗口是否正是插件自己的设置窗口。</summary>
        public static bool IsOwnUiWindowForeground()
        {
            IntPtr fg = GetForegroundWindowHandle();
            IntPtr ownUi = _ownUiWindow;
            if (fg == IntPtr.Zero || ownUi == IntPtr.Zero) return false;
            return fg == ownUi || GetRoot(fg) == ownUi;
        }

        public static IntPtr GetForegroundWindowHandle()
        {
            try { return NativeMethods.GetForegroundWindow(); }
            catch { return IntPtr.Zero; }
        }

        // ------------------------------------------------------------------
        // 纯判定逻辑（可在单元测试里直接构造事实，不需要真的开窗口）
        // ------------------------------------------------------------------

        /// <summary>一次前台查询能看到的全部事实。</summary>
        internal struct ForegroundFacts
        {
            /// <summary>GetForegroundWindow() 拿到了非空句柄。</summary>
            public bool HasWindow;
            /// <summary>前台窗口（或其根）是插件自己的设置窗口。</summary>
            public bool IsOwnUiWindow;
            /// <summary>前台窗口属于本进程。</summary>
            public bool IsOwnPid;
            /// <summary>IsWindowVisible。仅在需要判断是否为易失窗口时才真正读取。</summary>
            public bool IsVisible;
            /// <summary>前台窗口类名；同上，只在可能拒绝时才读。</summary>
            public string ClassName;
            /// <summary>前台窗口属于壳层进程（explorer / 桌面）。</summary>
            public bool IsShellProcess;
            /// <summary>
            /// 前台窗口的标题状态：1 = 有标题，0 = 无标题，-1 = 读不到（超时或失败）。
            /// 用三态而不是 bool，是因为**读不到时不能当成「没有标题」**——那样会把
            /// 别的程序有标题的真实窗口误判成易失窗口而错误宽容。三态下「未知」会退到
            /// 类名判据那条路上去。
            /// </summary>
            public int TitleKnown;
        }

        internal enum HostVerdict
        {
            /// <summary>前台就是本宿主，正常处理按键。</summary>
            Host,
            /// <summary>前台是插件自己的设置窗口：放行，否则没法录入快捷键。</summary>
            BlockedByOwnUi,
            /// <summary>前台确实切别处去了：放行。</summary>
            Foreign,
            /// <summary>前台是切换过程中的系统窗口或读不到：宽限期内仍按本宿主处理。</summary>
            Transient
        }

        /// <summary>
        /// 把事实分类。**不查时钟、不查窗口**，所以可单元测试。
        /// 顺序很重要：设置窗口必须最先判断——它属于本进程，若先按进程 ID 分类，
        /// 在录入框里按 Ctrl+Alt+L 会当场触发命令，快捷键就录不进去了。
        /// </summary>
        internal static HostVerdict Classify(ForegroundFacts f)
        {
            if (f.IsOwnUiWindow) return HostVerdict.BlockedByOwnUi;
            if (!f.HasWindow) return HostVerdict.Transient;
            if (f.IsOwnPid) return HostVerdict.Host;
            if (!f.IsVisible) return HostVerdict.Transient;      // 隐藏窗口不可能是用户正在输入的地方
            if (f.IsShellProcess && f.TitleKnown == 0) return HostVerdict.Transient;
            // ^ 壳层进程（explorer）会创建切换器 / 任务栏预览 / 前台交接暂存这类**无标题**
            //   窗口临时抢走前台；但真正的「文件资源管理器」窗口同样属于 explorer 且有标题，
            //   那是用户实实在在切过去的目标，不能一并宽容——否则用户在资源管理器里按
            //   Ctrl+Alt+L 会被本插件当成 PowerPoint 的按键吞掉。
            //   TitleKnown == -1（带超时的探测没读到）不走这条，交给下面的类名判据：
            //   「读不到标题」和「确认无标题」不是一回事，不能凭前者就宽容。
            if (IsKnownTransientClass(f.ClassName)) return HostVerdict.Transient;
            return HostVerdict.Foreign;
        }

        internal static bool IsKnownTransientClass(string className)
        {
            if (string.IsNullOrEmpty(className)) return false;
            for (int i = 0; i < TransientClasses.Length; i++)
                if (string.Equals(className, TransientClasses[i], StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        /// <summary>宽限期判据单独成函数，便于测试「超时后必须不再放行」。</summary>
        internal static bool WithinGrace(int lastHostTick, int nowTick, int graceMs)
        {
            if (graceMs <= 0) return false;
            if (lastHostTick == 0) return false;          // 从未确认过本宿主在前台
            int age = unchecked(nowTick - lastHostTick);  // TickCount 会回绕，无符号差值才正确
            return age >= 0 && age <= graceMs;
        }

        // ------------------------------------------------------------------
        // 实际采样
        // ------------------------------------------------------------------

        /// <summary>
        /// 前台是否本 PowerPoint 窗口（且不是插件自己的设置窗口）。运行在钩子线程上：
        /// 只做三次 user32 调用，无 COM、无锁、无分配（命中主路径时）。
        ///
        /// **注意**：这个入口走的是计账路径（会加 `本宿主/其他程序` 计数，并刷新宽限时钟），
        /// 只能用于「真的有一枚按键要处置」。想知道当前前台是什么用于显示，
        /// 请用 <see cref="PeekVerdict"/>，否则就是在自己给自己编证据——这个坑踩过一次，
        /// 见 docs/IMPLEMENTATION_NOTES.md §6.8。
        /// </summary>
        public static bool IsForegroundOwnHost()
        {
            HostVerdict v;
            return Check(out v);
        }

        /// <summary>
        /// 采样 + 分类，**不动任何计数**。Check() 与诊断输出共用这一段。
        ///
        /// 拆出来的原因很实际：DescribeForeground() 原先直接调 Check()，于是「点一下诊断按钮」
        /// 也给 本宿主/其他程序 计数加了一。现场那份「本宿主 1，其他程序 118」里的 1
        /// 根本不是按键，是按钮自己——计数一旦包含自己的探针，排障时就会被它骗到。
        /// </summary>
        private static HostVerdict Sample(out IntPtr fg, out uint pid, out ForegroundFacts f)
        {
            fg = GetForegroundWindowHandle();
            pid = 0;
            if (fg != IntPtr.Zero)
            {
                try { NativeMethods.GetWindowThreadProcessId(fg, out pid); } catch { }
            }

            if (OwnPid == 0 && !_pidUnavailableLogged)
            {
                // OwnPid 取不到会让闸门永远判 false，而且看起来和「前台不是 PowerPoint」一模一样。
                _pidUnavailableLogged = true;
                try
                {
                    LogService.Instance.Error(LogSource,
                        "GetCurrentProcess().Id 返回 0，前台判定将永远失败，快捷键不会执行。这是环境问题，需要重启 PowerPoint。");
                }
                catch { }
            }

            IntPtr ownUi = _ownUiWindow;
            f = new ForegroundFacts();
            f.HasWindow = fg != IntPtr.Zero;
            f.IsOwnUiWindow = f.HasWindow && ownUi != IntPtr.Zero &&
                              (fg == ownUi || GetRoot(fg) == ownUi);
            f.IsOwnPid = f.HasWindow && !f.IsOwnUiWindow && OwnPid != 0 && pid == (uint)OwnPid;

            // 只有可能要拒绝的时候才付出这几跨进程读取的代价（命中主路径时不分配）。
            f.IsVisible = true;
            f.ClassName = null;
            f.TitleKnown = 1;
            if (f.HasWindow && !f.IsOwnPid && !f.IsOwnUiWindow)
            {
                f.IsVisible = SafeIsVisible(fg);
                f.ClassName = GetClassName(fg);
                f.IsShellProcess = pid != 0 && pid == ShellPid();
                // 只有壳层进程才需要探标题，而且必须是**带超时**的探测：这条路径跑在
                // WH_KEYBOARD_LL 回调里，一次阻塞超过 LowLevelHooksTimeout，Windows 就把
                // 我们的钩子摘掉了，而且不告诉进程——表现是「装了、线程活着、零按键」。
                if (f.IsShellProcess) f.TitleKnown = SafeTitleState(fg);
            }

            return Classify(f);
        }

        /// <summary>
        /// 只问判决、不记账，给诊断输出用。
        /// </summary>
        internal static HostVerdict PeekVerdict(out IntPtr fg, out uint pid)
        {
            ForegroundFacts f;
            return Sample(out fg, out pid, out f);
        }

        /// <summary>判决 + 记账（只在真实按键路径上调用）。</summary>
        internal static bool Check(out HostVerdict verdict)
        {
            IntPtr fg;
            uint pid;
            ForegroundFacts f;
            verdict = Sample(out fg, out pid, out f);
            bool isHost;
            switch (verdict)
            {
                case HostVerdict.Host:
                    Interlocked.Increment(ref _hostCount);
                    _lastHostTick = Environment.TickCount;
                    _lastRejectDetail = null;
                    _lastRejectWindow = null;
                    isHost = true;
                    break;
                case HostVerdict.BlockedByOwnUi:
                    Interlocked.Increment(ref _ownUiCount);
                    RememberReject(fg, pid, f.ClassName, "插件设置窗口在前台");
                    isHost = false;
                    break;
                case HostVerdict.Transient:
                    Interlocked.Increment(ref _transientCount);
                    isHost = WithinGrace(_lastHostTick, Environment.TickCount, _graceMs);
                    if (!isHost)
                        RememberReject(fg, pid, f.ClassName, "宽限期已过期");
                    else
                    {
                        _lastRejectDetail = null;
                        _lastRejectWindow = null;
                    }
                    break;
                default:
                    Interlocked.Increment(ref _foreignCount);
                    if (!f.HasWindow) Interlocked.Increment(ref _noWindowCount);
                    RememberReject(fg, pid, f.ClassName, "前台是别的程序");
                    isHost = false;
                    break;
            }
            return isHost;
        }

        /// <summary>
        /// 记下拒绝时的原始事实。这是原来最缺的东西：闸门拒绝时日志里只有一个
        /// 「前台不是 PowerPoint」，既没有句柄也没有类名，于是「闸门说错了」和
        /// 「前台真的不是 PowerPoint」这两种完全不同的故障从日志上无法区分。
        /// </summary>
        private static void RememberReject(IntPtr fg, uint pid, string cls, string why)
        {
            string win = string.Format(CultureInfo.InvariantCulture,
                "hwnd={0} pid={1} class={2}",
                fg == IntPtr.Zero ? "0" : "0x" + fg.ToInt64().ToString("X"),
                pid,
                string.IsNullOrEmpty(cls) ? "?" : cls);
            _lastRejectWindow = win;
            _lastRejectDetail = string.Format(CultureInfo.InvariantCulture,
                "{0}：{1}（宽限 {2}ms，上次确认前台是本窗口 {3}ms 前）",
                why,
                win,
                _graceMs,
                _lastHostTick == 0 ? -1 : unchecked(Environment.TickCount - _lastHostTick));
        }

        /// <summary>
        /// 壳层进程 ID（拥有任务栏的进程）。懒解析一次即可：explorer 重启时如果
        /// 插件还活着，最多是这一条判据暂时失效，类名判据仍然在。
        /// </summary>
        private static uint ShellPid()
        {
            if (_shellPidResolved) return _shellPid;
            uint pid = 0;
            try
            {
                IntPtr tray = NativeMethods.FindWindowW("Shell_TrayWnd", null);
                if (tray != IntPtr.Zero) NativeMethods.GetWindowThreadProcessId(tray, out pid);
            }
            catch { }
            _shellPid = pid;
            _shellPidResolved = true;
            return pid;
        }

        private static bool SafeIsVisible(IntPtr hwnd)
        {
            try { return NativeMethods.IsWindowVisible(hwnd); }
            catch { return true; }     // 读不到时不宽容，走后面的类名判据
        }

        /// <summary>
        /// 探一次标题长度，**最多等 <see cref="TitleProbeTimeoutMs"/> 毫秒**。
        /// 返回 1=有标题、0=无标题、-1=读不到（超时 / 对方挂起 / 窗口已销毁）。
        ///
        /// 原来这里用 GetWindowTextLength，它对别的线程的窗口是同步 SendMessage，
        /// 会一直等到对方处理——在钩子回调里等于把整个钩子交给对方窗口的响应速度去赌。
        /// </summary>
        private static int SafeTitleState(IntPtr hwnd)
        {
            try
            {
                IntPtr result;
                IntPtr ok = NativeMethods.SendMessageTimeout(hwnd, NativeMethods.WM_GETTEXTLENGTH,
                    IntPtr.Zero, IntPtr.Zero, NativeMethods.SMTO_ABORTIFHUNG,
                    TitleProbeTimeoutMs, out result);
                if (ok == IntPtr.Zero) return -1;         // 失败或超时：不知道就是不知道
                return result.ToInt64() > 0 ? 1 : 0;
            }
            catch { return -1; }
        }

        /// <summary>标题探测的时间预算（毫秒）。必须远小于 LowLevelHooksTimeout（约 300ms）。</summary>
        internal const ushort TitleProbeTimeoutMs = 20;

        /// <summary>
        /// 前台是否为模态对话框。规划 §7.2：模态对话框默认放行按键，不执行自定义命令。
        /// 判据：窗口有 owner，或窗口类名是标准对话框 / Office 模态对话框类。
        /// </summary>
        public static bool IsForegroundModal()
        {
            IntPtr fg = GetForegroundWindowHandle();
            if (fg == IntPtr.Zero) return false;

            try
            {
                IntPtr owner = NativeMethods.GetWindow(fg, NativeMethods.GW_OWNER);
                if (owner != IntPtr.Zero) return true;

                string cls = GetClassName(fg);
                if (string.IsNullOrEmpty(cls)) return false;

                if (string.Equals(cls, "#32770", StringComparison.Ordinal)) return true;   // 标准 Win32 对话框
                if (cls.StartsWith("bosa_sdm_", StringComparison.OrdinalIgnoreCase)) return true; // Office 模态对话框
                return false;
            }
            catch
            {
                // 判定失败时保守放行
                return false;
            }
        }

        public static string GetClassName(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return string.Empty;
            StringBuilder sb = new StringBuilder(256);
            try
            {
                int n = NativeMethods.GetClassName(hwnd, sb, sb.Capacity);
                return n > 0 ? sb.ToString(0, n) : string.Empty;
            }
            catch { return string.Empty; }
        }

        public static IntPtr GetRoot(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return IntPtr.Zero;
            try
            {
                IntPtr root = NativeMethods.GetAncestor(hwnd, NativeMethods.GA_ROOT);
                return root != IntPtr.Zero ? root : hwnd;
            }
            catch { return hwnd; }
        }

        /// <summary>诊断信息，写入日志与设置界面的状态页。</summary>
        public static string DescribeForeground()
        {
            IntPtr fg;
            uint pid;
            // 走 PeekVerdict 而不是 Check：诊断按钮不是按键，不能进闸门计数。
            HostVerdict v = PeekVerdict(out fg, out pid);
            bool own = v == HostVerdict.Host ||
                       (v == HostVerdict.Transient &&
                        WithinGrace(_lastHostTick, Environment.TickCount, _graceMs));
            return string.Format(CultureInfo.InvariantCulture,
                "hwnd=0x{0:X} pid={1} class={2} ownHost={3} verdict={4} modal={5}",
                fg.ToInt64(), pid, GetClassName(fg), own, v, IsForegroundModal());
        }

        /// <summary>闸门判决计数，排障时用来区分「钩子没收到」和「收到了但被挡住」。</summary>
        public static string DescribeVerdictCounts()
        {
            return string.Format(CultureInfo.InvariantCulture,
                "本宿主 {0}，易失窗口 {1}，其他程序 {2}，设置窗口 {3}，空句柄 {4}，宽限 {5}ms",
                _hostCount, _transientCount, _foreignCount, _ownUiCount, _noWindowCount, _graceMs);
        }
    }
}
