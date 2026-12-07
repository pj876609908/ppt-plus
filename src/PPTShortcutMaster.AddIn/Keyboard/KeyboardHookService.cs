using System;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using PPTShortcutMaster.AddIn.Interop;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.AddIn.Keyboard
{
    /// <summary>钩子回调对一次按键的处置决定。</summary>
    public struct HookDecision
    {
        /// <summary>true = 拦截，不把该按键传给 PowerPoint。</summary>
        public bool Swallow;

        public static HookDecision Pass { get { return new HookDecision { Swallow = false }; } }
        public static HookDecision Block { get { return new HookDecision { Swallow = true }; } }
    }

    /// <summary>
    /// WH_KEYBOARD_LL 键盘钩子宿主（规划 §7.1）。
    ///
    /// 设计要点：
    /// 1. 钩子装在专用线程上，该线程跑自己的消息循环——LL 钩子回调在安装它的线程上执行，
    ///    不能占用 PowerPoint UI 线程，否则每次按键都会与 PowerPoint 的消息处理互相阻塞。
    /// 2. 回调里只做「读快照 + 字典匹配 + 投递」，绝不调用 PowerPoint COM、不做 IO、不加锁。
    ///    Windows 有 LowLevelHooksTimeout（默认约 300ms），超时会摘除钩子并拖慢全局键盘。
    /// 3. 吞掉 key-down 时必须同时吞掉配对的 key-up，否则 PowerPoint 会看到一次孤立的抬起事件；
    ///    含 Alt 的组合还要吞掉 Alt 的 key-up，否则 PowerPoint 会在 Alt 抬起时弹出 KeyTip。
    /// 4. _proc 委托必须存在字段里，被 GC 回收后回调会直接崩溃进程。
    /// </summary>
    public sealed class KeyboardHookService : IDisposable
    {
        private const string LogSource = "Hook";
        private const int SlowCallbackThresholdMs = 50;

        private readonly bool[] _swallowKeyUp = new bool[256];
        private readonly ManualResetEventSlim _ready = new ManualResetEventSlim(false);
        private readonly Stopwatch _callbackWatch = new Stopwatch();

        private Thread _thread;
        private int _threadId;
        private volatile IntPtr _hook = IntPtr.Zero;
        private volatile bool _stopRequested;
        private NativeMethods.LowLevelKeyboardProc _proc;
        private string _startupError;
        private bool _disposed;

        public KeyboardHookService()
        {
            IgnoreInjectedKeys = true;
            TreatCtrlAltAsAltGr = false;
        }

        /// <summary>按键处理器。在钩子线程上同步调用，必须极快且不抛异常。</summary>
        public Func<KeyEventInfo, HookDecision> Processor { get; set; }

        public bool IgnoreInjectedKeys { get; set; }
        public bool TreatCtrlAltAsAltGr { get; set; }

        public bool IsRunning { get { return _hook != IntPtr.Zero; } }

        // ---- 健康检查统计（规划 §13：Hook 超时或被移除）----
        public long KeyDownCount;
        public long SwallowedCount;
        public long SlowCallbackCount;
        public long MaxCallbackMs;

        public bool Start(out string error)
        {
            error = null;
            if (_disposed) { error = "服务已释放。"; return false; }
            if (_hook != IntPtr.Zero) return true;

            _startupError = null;
            _stopRequested = false;
            _ready.Reset();

            _thread = new Thread(ThreadMain);
            _thread.IsBackground = true;    // 绝不阻止 PowerPoint 退出
            _thread.Name = "PptShortcutMaster.Hook";
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();

            // 等钩子线程完成安装（最多 3 秒）
            if (!_ready.Wait(3000))
            {
                error = "键盘钩子线程启动超时。";
                Stop();
                return false;
            }
            if (_startupError != null)
            {
                error = _startupError;
                Stop();
                return false;
            }

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "键盘钩子已安装 (thread={0}, hook=0x{1:X})。", _threadId, _hook.ToInt64()));
            return true;
        }

        private void ThreadMain()
        {
            _threadId = NativeMethods.GetCurrentThreadId();
            try
            {
                _proc = HookCallback;   // 字段持有，防止被 GC 回收
                IntPtr module = NativeMethods.GetModuleHandle(null);
                _hook = NativeMethods.SetWindowsHookEx(
                    NativeMethods.WH_KEYBOARD_LL, _proc, module, 0);

                if (_hook == IntPtr.Zero)
                {
                    int err = Marshal.GetLastWin32Error();
                    _startupError = "SetWindowsHookEx 失败，Win32 错误码 " +
                                    err.ToString(CultureInfo.InvariantCulture);
                    return;
                }
            }
            catch (Exception ex)
            {
                _startupError = "安装键盘钩子时异常：" + ex.Message;
                return;
            }
            finally
            {
                _ready.Set();
            }

            // 消息循环：LL 钩子只有在安装线程泵消息时才会被调用
            try
            {
                MSG msg;
                int ret;
                while ((ret = GetMessage(out msg, IntPtr.Zero, 0, 0)) != 0)
                {
                    if (ret == -1)
                    {
                        LogService.Instance.Error(LogSource, "GetMessage 返回 -1，钩子线程退出。");
                        break;
                    }
                    if (_stopRequested) break;
                    TranslateMessage(ref msg);
                    DispatchMessage(ref msg);
                }
            }
            finally
            {
                UnhookCore();
            }
        }

        public void Stop()
        {
            if (_disposed) return;
            _stopRequested = true;

            if (_threadId != 0)
            {
                try { NativeMethods.PostThreadMessage(_threadId, NativeMethods.WM_QUIT, IntPtr.Zero, IntPtr.Zero); }
                catch { }
            }

            Thread t = _thread;
            if (t != null && t.IsAlive && t != Thread.CurrentThread)
            {
                if (!t.Join(2000))
                {
                    // 线程没有及时退出：直接在当前线程摘除钩子，避免残留（规划 §7.1）
                    UnhookCore();
                    try { t.Interrupt(); } catch { }
                }
            }
            else
            {
                UnhookCore();
            }

            if (_hook == IntPtr.Zero)
            {
                LogService.Instance.Info(LogSource, "键盘钩子已释放。");
            }
            _thread = null;
            _threadId = 0;
        }

        private void UnhookCore()
        {
            IntPtr h = _hook;
            if (h == IntPtr.Zero) return;
            _hook = IntPtr.Zero;
            try { NativeMethods.UnhookWindowsHookEx(h); } catch { }
        }

        /// <summary>
        /// 重新安装钩子。Windows 在回调超时后会静默摘除 LL 钩子且不通知进程，
        /// 因此发现慢回调时主动重装，恢复监听能力。
        /// </summary>
        public bool Reinstall(out string error)
        {
            LogService.Instance.Warning(LogSource, "正在重新安装键盘钩子。");
            Stop();
            for (int i = 0; i < _swallowKeyUp.Length; i++) _swallowKeyUp[i] = false;
            return Start(out error);
        }

        // ------------------------------------------------------------------

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            IntPtr hook = _hook;
            if (hook == IntPtr.Zero)
                return NativeMethods.CallNextHookEx(IntPtr.Zero, nCode, wParam, lParam);

            if (nCode >= 0)
            {
                try
                {
                    return ProcessKey(nCode, wParam, lParam);
                }
                catch (Exception ex)
                {
                    // 异常绝不能穿出钩子回调，否则会拖垮整个系统的键盘输入
                    LogService.Instance.Error(LogSource, "钩子回调异常（已放行按键）", ex);
                }
            }
            return NativeMethods.CallNextHookEx(hook, nCode, wParam, lParam);
        }

        private IntPtr ProcessKey(int nCode, IntPtr wParam, IntPtr lParam)
        {
            NativeMethods.KBDLLHOOKSTRUCT data =
                (NativeMethods.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(NativeMethods.KBDLLHOOKSTRUCT));

            int message = wParam.ToInt32();
            bool isDown = message == NativeMethods.WM_KEYDOWN || message == NativeMethods.WM_SYSKEYDOWN;
            bool isUp = message == NativeMethods.WM_KEYUP || message == NativeMethods.WM_SYSKEYUP;
            int vk = (int)data.vkCode;
            if (vk < 0 || vk > 255) vk = 0;

            // 先处理配对吞掉的 key-up，即使前台已经切走也要收尾，避免键盘状态错乱
            if (isUp)
            {
                if (vk != 0 && _swallowKeyUp[vk])
                {
                    _swallowKeyUp[vk] = false;
                    return new IntPtr(1);
                }
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

            if (!isDown)
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);

            KeyDownCount++;

            // 修饰键自身不参与匹配，直接放行
            if (KeyNames.IsModifierVk(vk))
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);

            bool injected = (data.flags & (NativeMethods.LLKHF_INJECTED | NativeMethods.LLKHF_LOWER_IL_INJECTED)) != 0;
            if (injected && IgnoreInjectedKeys)
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);

            Func<KeyEventInfo, HookDecision> processor = Processor;
            if (processor == null)
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);

            KeyEventInfo info = new KeyEventInfo();
            info.IsDown = true;
            info.VirtualKey = vk;
            info.IsInjected = injected;
            info.IsSystemKey = message == NativeMethods.WM_SYSKEYDOWN;
            info.ScanCode = (int)data.scanCode;
            info.Timestamp = data.time;
            info.Modifiers = ReadModifiers();

            // AltGr（很多欧洲布局上等于 Ctrl+Alt）：视为字符输入，不作为快捷键
            if (TreatCtrlAltAsAltGr &&
                (info.Modifiers & KeyModifiers.Control) == KeyModifiers.Control &&
                (info.Modifiers & KeyModifiers.Alt) == KeyModifiers.Alt)
            {
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

            _callbackWatch.Restart();
            HookDecision decision;
            try
            {
                decision = processor(info);
            }
            finally
            {
                _callbackWatch.Stop();
                long ms = _callbackWatch.ElapsedMilliseconds;
                if (ms > MaxCallbackMs) MaxCallbackMs = ms;
                if (ms > SlowCallbackThresholdMs)
                {
                    SlowCallbackCount++;
                    LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                        "钩子回调耗时 {0}ms（阈值 {1}ms）。累计慢回调 {2} 次，建议检查处理器逻辑。",
                        ms, SlowCallbackThresholdMs, SlowCallbackCount));
                }
            }

            if (decision.Swallow)
            {
                SwallowedCount++;
                _swallowKeyUp[vk] = true;
                // 含 Alt 的组合还要吞掉 Alt 的 key-up，否则 PowerPoint 会在 Alt 抬起时弹 KeyTip
                if ((info.Modifiers & KeyModifiers.Alt) == KeyModifiers.Alt)
                {
                    _swallowKeyUp[VK_MENU] = true;
                }
                return new IntPtr(1);
            }

            return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
        }

        /// <summary>
        /// 读取当前修饰键状态。
        /// 用 GetAsyncKeyState 而不是 GetKeyState：LL 钩子回调运行在安装线程上，
        /// GetKeyState 反映的是该线程的消息队列状态（不是 PowerPoint 的），会得到错误结果。
        /// </summary>
        private static KeyModifiers ReadModifiers()
        {
            KeyModifiers m = KeyModifiers.None;
            if (IsDown(VK_CONTROL)) m |= KeyModifiers.Control;
            if (IsDown(VK_MENU)) m |= KeyModifiers.Alt;
            if (IsDown(VK_SHIFT)) m |= KeyModifiers.Shift;
            if (IsDown(VK_LWIN) || IsDown(VK_RWIN)) m |= KeyModifiers.Windows;
            return m;
        }

        private static bool IsDown(int vk)
        {
            return (NativeMethods.GetAsyncKeyState(vk) & 0x8000) != 0;
        }

        // VK 常量（本地副本，避免回调路径上的额外依赖）
        private const int VK_SHIFT = 0x10;
        private const int VK_CONTROL = 0x11;
        private const int VK_MENU = 0x12;
        private const int VK_LWIN = 0x5B;
        private const int VK_RWIN = 0x5C;

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Processor = null;
            Stop();
            try { _ready.Dispose(); } catch { }
        }

        // ---- 钩子线程的消息循环所需的 Win32 结构 ----

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int x; public int y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public POINT pt;
        }

        [DllImport("user32.dll")]
        private static extern int GetMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool TranslateMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        private static extern IntPtr DispatchMessage(ref MSG lpMsg);
    }
}
