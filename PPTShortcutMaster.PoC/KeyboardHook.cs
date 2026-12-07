using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PPTShortcutMaster.PoC
{
    public sealed class ShortcutEventArgs : EventArgs
    {
        public string CommandId { get; private set; }

        public ShortcutEventArgs(string commandId)
        {
            CommandId = commandId;
        }
    }

    public sealed class KeyboardHook : IDisposable
    {
        private const int WH_KEYBOARD_LL = 13;
        private const int WM_KEYDOWN = 0x0100;
        private const int WM_KEYUP = 0x0101;
        private const int WM_SYSKEYDOWN = 0x0104;
        private const int WM_SYSKEYUP = 0x0105;

        private const int VK_C = 0x43;
        private const int VK_L = 0x4C;
        private const int VK_CONTROL = 0x11;
        private const int VK_SHIFT = 0x10;

        private const int LLKHF_INJECTED = 0x10;

        private IntPtr _hookHandle = IntPtr.Zero;
        private HookProc _hookProc;
        private bool _swallowLKeyUp;
        private bool _swallowCKeyUp;
        private bool _disposed;

        public event EventHandler<ShortcutEventArgs> ShortcutTriggered;

        public void Start()
        {
            if (_hookHandle != IntPtr.Zero)
                return;

            _hookProc = HookCallback;
            IntPtr moduleHandle = NativeMethods.GetModuleHandle(null);
            _hookHandle = NativeMethods.SetWindowsHookEx(
                WH_KEYBOARD_LL, _hookProc, moduleHandle, 0);

            if (_hookHandle == IntPtr.Zero)
                throw new System.ComponentModel.Win32Exception(
                    Marshal.GetLastWin32Error(), "SetWindowsHookEx failed.");
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0 && !_disposed)
            {
                int message = wParam.ToInt32();
                bool isDown = message == WM_KEYDOWN || message == WM_SYSKEYDOWN;
                bool isUp = message == WM_KEYUP || message == WM_SYSKEYUP;

                KbdLlHookStruct data = (KbdLlHookStruct)Marshal.PtrToStructure(
                    lParam, typeof(KbdLlHookStruct));

                // Ignore injected keystrokes to reduce accidental shortcut recursion.
                bool injected = (data.flags & LLKHF_INJECTED) != 0;

                if (!injected)
                {
                    // Always finish swallowing the matching key-up, even if focus changed.
                    if (isUp && data.vkCode == VK_L && _swallowLKeyUp)
                    {
                        _swallowLKeyUp = false;
                        return new IntPtr(1);
                    }

                    if (isUp && data.vkCode == VK_C && _swallowCKeyUp)
                    {
                        _swallowCKeyUp = false;
                        return new IntPtr(1);
                    }

                    if (isDown && IsPowerPointForeground())
                    {
                        bool ctrl = IsKeyDown(VK_CONTROL);
                        bool shift = IsKeyDown(VK_SHIFT);

                        if (ctrl && shift && data.vkCode == VK_L)
                        {
                            _swallowLKeyUp = true;
                            RaiseShortcut("align_left");
                            return new IntPtr(1);
                        }

                        if (ctrl && shift && data.vkCode == VK_C)
                        {
                            _swallowCKeyUp = true;
                            RaiseShortcut("copy");
                            return new IntPtr(1);
                        }
                    }
                }
            }

            return NativeMethods.CallNextHookEx(_hookHandle, nCode, wParam, lParam);
        }

        private void RaiseShortcut(string commandId)
        {
            EventHandler<ShortcutEventArgs> handler = ShortcutTriggered;
            if (handler != null)
                handler(this, new ShortcutEventArgs(commandId));
        }

        private static bool IsKeyDown(int virtualKey)
        {
            return (NativeMethods.GetAsyncKeyState(virtualKey) & 0x8000) != 0;
        }

        private static bool IsPowerPointForeground()
        {
            IntPtr foreground = NativeMethods.GetForegroundWindow();
            if (foreground == IntPtr.Zero)
                return false;

            uint processId;
            NativeMethods.GetWindowThreadProcessId(foreground, out processId);
            if (processId == 0)
                return false;

            try
            {
                using (Process process = Process.GetProcessById((int)processId))
                {
                    return string.Equals(
                        process.ProcessName, "POWERPNT",
                        StringComparison.OrdinalIgnoreCase);
                }
            }
            catch
            {
                return false;
            }
        }

        public void Dispose()
        {
            if (_disposed)
                return;

            _disposed = true;

            if (_hookHandle != IntPtr.Zero)
            {
                NativeMethods.UnhookWindowsHookEx(_hookHandle);
                _hookHandle = IntPtr.Zero;
            }

            _hookProc = null;
        }

        private delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        private struct KbdLlHookStruct
        {
            public uint vkCode;
            public uint scanCode;
            public int flags;
            public uint time;
            public UIntPtr dwExtraInfo;
        }

        private static class NativeMethods
        {
            [DllImport("user32.dll", SetLastError = true)]
            public static extern IntPtr SetWindowsHookEx(
                int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

            [DllImport("user32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            public static extern bool UnhookWindowsHookEx(IntPtr hhk);

            [DllImport("user32.dll")]
            public static extern IntPtr CallNextHookEx(
                IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

            [DllImport("user32.dll")]
            public static extern short GetAsyncKeyState(int vKey);

            [DllImport("user32.dll")]
            public static extern IntPtr GetForegroundWindow();

            [DllImport("user32.dll")]
            public static extern uint GetWindowThreadProcessId(
                IntPtr hWnd, out uint lpdwProcessId);

            [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
            public static extern IntPtr GetModuleHandle(string lpModuleName);
        }
    }
}
