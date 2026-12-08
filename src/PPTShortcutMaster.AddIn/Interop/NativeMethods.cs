using System;
using System.Runtime.InteropServices;
using System.Text;

namespace PPTShortcutMaster.AddIn.Interop
{
    /// <summary>键盘钩子与前台窗口判定所需的 Win32 API。</summary>
    internal static class NativeMethods
    {
        // ---- 钩子 ----
        public const int WH_KEYBOARD_LL = 13;

        /// <summary>
        /// 线程消息钩子。装在 PowerPoint 自己的 UI 线程上，观察它取走的每一条消息。
        /// 与 WH_KEYBOARD_LL 的关键差别：**它不受 LowLevelHooksTimeout 约束**，
        /// 不会被系统静默摘除；而且只看得到真正投递给 PowerPoint 的按键，
        /// 天然不需要"前台是不是本窗口"的判定。Office 插件普遍用这条路子。
        /// </summary>
        public const int WH_GETMESSAGE = 3;

        /// <summary>GetMsgProc 的 wParam：消息正在被取出（会被派发），此时改写才有效。</summary>
        public const int PM_REMOVE = 1;

        public const int WM_KEYDOWN = 0x0100;
        public const int WM_KEYUP = 0x0101;
        public const int WM_SYSKEYDOWN = 0x0104;
        public const int WM_SYSKEYUP = 0x0105;
        public const int WM_QUIT = 0x0012;
        /// <summary>空消息，这里只用来做钩子线程的存活探针。</summary>
        public const int WM_NULL = 0x0000;

        /// <summary>KBDLLHOOKSTRUCT.flags：由 SendInput 等注入。</summary>
        public const int LLKHF_INJECTED = 0x10;
        /// <summary>KBDLLHOOKSTRUCT.flags：由更低完整性级别的进程注入。</summary>
        public const int LLKHF_LOWER_IL_INJECTED = 0x02;
        /// <summary>KBDLLHOOKSTRUCT.flags：Alt 键被按下（AltGr 组合的一半）。</summary>
        public const int LLKHF_ALTDOWN = 0x20;
        public const int LLKHF_UP = 0x80;

        // ---- 窗口 ----
        public const uint GW_OWNER = 4;
        public const uint GA_ROOT = 2;

        public delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct KBDLLHOOKSTRUCT
        {
            public uint vkCode;
            public uint scanCode;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        // ---- SendInput（钩子投递自检用） ----
        //
        // INPUT 是 **union**：type 之后是 MOUSEINPUT / KEYBDINPUT / HARDWAREINPUT 三者中最大的一个。
        // 在 x64 上 sizeof(INPUT) = 40。曾经踩过：只写 {uint type; KEYBDINPUT ki} 得到 32，
        // SendInput 直接返回 0 / ERROR_INVALID_PARAMETER，注入**一个键都进不去**，
        // 而且没有任何异常——静默失效。所以这里把三个成员都摆上并强制 union 布局，
        // 并用 InputStructSize 暴露出来给单元测试断言。
        [StructLayout(LayoutKind.Sequential)]
        public struct MOUSEINPUT
        {
            public int dx;
            public int dy;
            public uint mouseData;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct KEYBDINPUT
        {
            public ushort wVk;
            public ushort wScan;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct HARDWAREINPUT
        {
            public uint uMsg;
            public ushort wParamL;
            public ushort wParamH;
        }

        [StructLayout(LayoutKind.Explicit)]
        public struct InputUnion
        {
            [FieldOffset(0)] public MOUSEINPUT mi;
            [FieldOffset(0)] public KEYBDINPUT ki;
            [FieldOffset(0)] public HARDWAREINPUT hi;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct INPUT
        {
            public uint type;
            public InputUnion u;
        }

        public const uint INPUT_KEYBOARD = 1;
        /// <summary>KEYBDINPUT.dwFlags：抬起（不带此位表示按下）。</summary>
        public const uint KEYEVENTF_KEYUP = 0x0002;

        /// <summary>x64 上必须是 40。单元测试会断言这个值。</summary>
        public static int InputStructSize { get { return Marshal.SizeOf(typeof(INPUT)); } }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        /// <summary>
        /// 用来在装钩子**之前**强制创建本线程的消息队列。
        /// 线程的消息队列是懒创建的：一个刚 Start 的托管线程在第一次调用消息 API 之前没有队列，
        /// 而 WH_KEYBOARD_LL 的回调是靠往安装线程的队列投递消息来驱动的。
        /// 先 PeekMessage 一次把队列建出来，再去 SetWindowsHookEx。
        /// </summary>
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool PeekMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

        public const uint PM_NOREMOVE = 0x0000;

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT { public int x; public int y; }

        [StructLayout(LayoutKind.Sequential)]
        public struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public POINT pt;
        }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern short GetAsyncKeyState(int vKey);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool PostThreadMessage(int idThread, uint msg, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        public static extern int GetCurrentThreadId();

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        /// <summary>用于懒解析壳层进程 ID（Shell_TrayWnd 属于 explorer）。</summary>
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr FindWindowW(string lpClassName, string lpWindowName);

        /// <summary>
        /// 带超时的跨线程消息发送。
        ///
        /// 取代原来的 <c>GetWindowTextLength</c>：那个 API 对**别的线程/进程**的窗口会
        /// 同步 <c>SendMessage(WM_GETTEXTLENGTH)</c> 并一直等到对方处理完。在 WH_KEYBOARD_LL
        /// 回调里这么做，一旦目标线程（典型是 explorer 的壳层窗口）当时正忙，回调就会卡住，
        /// 而 Windows 在 LowLevelHooksTimeout 之后会**静默摘除**低级钩子且不通知进程：
        /// 句柄仍然非空、线程照常泵消息，却再也收不到任何按键。这正是「本机正常、
        /// 别的电脑一个按键都收不到」的形态，见 docs/IMPLEMENTATION_NOTES.md §6.7。
        ///
        /// 规则：钩子回调里只允许调用**不会向别的线程发消息**的 API，或者必须带超时。
        /// uTimeout 单位是毫秒，类型是 WORD。
        /// </summary>
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr SendMessageTimeout(
            IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam,
            uint flags, ushort timeout, out IntPtr result);

        /// <summary>WM_GETTEXTLENGTH：返回标题字符数（不含终止符）。</summary>
        public const uint WM_GETTEXTLENGTH = 0x000E;

        /// <summary>对方线程挂起时立即返回，不等待。钩子路径上必须带这个位。</summary>
        public const uint SMTO_ABORTIFHUNG = 0x0002;

        [DllImport("user32.dll")]
        public static extern bool IsWindow(IntPtr hWnd);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);
    }
}
