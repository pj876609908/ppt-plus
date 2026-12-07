using System;
using System.Diagnostics;
using System.Globalization;
using System.Text;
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
    /// </summary>
    internal static class ForegroundWatcher
    {
        private const string LogSource = "Foreground";

        private static readonly int OwnPid = GetCurrentPid();

        /// <summary>
        /// 插件自己弹出的窗口（WPF 设置窗口）。
        /// 它同样属于 POWERPNT 进程，但用户在其中输入时绝不能触发自定义快捷键，
        /// 所以要从「前台是本宿主」中排除掉。
        /// </summary>
        private static volatile IntPtr _ownUiWindow = IntPtr.Zero;

        private static int GetCurrentPid()
        {
            try { return Process.GetCurrentProcess().Id; }
            catch { return 0; }
        }

        public static int OwnProcessId { get { return OwnPid; } }

        public static void SetOwnUiWindow(IntPtr hwnd)
        {
            _ownUiWindow = hwnd;
        }

        public static IntPtr GetForegroundWindowHandle()
        {
            try { return NativeMethods.GetForegroundWindow(); }
            catch { return IntPtr.Zero; }
        }

        /// <summary>前台窗口是否属于本 PowerPoint 进程（且不是插件自己的窗口）。</summary>
        public static bool IsForegroundOwnHost()
        {
            IntPtr fg = GetForegroundWindowHandle();
            if (fg == IntPtr.Zero || OwnPid == 0) return false;

            IntPtr root = GetRoot(fg);
            IntPtr ownUi = _ownUiWindow;
            if (ownUi != IntPtr.Zero && (root == ownUi || fg == ownUi)) return false;

            uint pid;
            NativeMethods.GetWindowThreadProcessId(fg, out pid);
            return pid == (uint)OwnPid;
        }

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
            IntPtr fg = GetForegroundWindowHandle();
            uint pid;
            NativeMethods.GetWindowThreadProcessId(fg, out pid);
            return string.Format(CultureInfo.InvariantCulture,
                "hwnd=0x{0:X} pid={1} class={2} ownHost={3} modal={4}",
                fg.ToInt64(), pid, GetClassName(fg), IsForegroundOwnHost(), IsForegroundModal());
        }
    }
}
