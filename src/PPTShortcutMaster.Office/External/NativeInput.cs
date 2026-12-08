using System;
using System.Runtime.InteropServices;

namespace PPTShortcutMaster.Office.External
{
    /// <summary>
    /// SendInput 的最小封装（2.0 规划 §6）。
    /// 刻意不引用 System.Windows.Forms.SendKeys：SendKeys 依赖焦点与消息泵，
    /// 且无法精确控制按下/抬起顺序，QAT 的 Alt → KeyTip 序列需要更确定的输入。
    /// </summary>
    internal static class NativeInput
    {
        public const int INPUT_KEYBOARD = 1;
        public const uint KEYEVENTF_KEYUP = 0x0002;
        public const uint KEYEVENTF_SCANCODE = 0x0008;

        public const ushort VK_MENU = 0x12;
        public const ushort VK_SHIFT = 0x10;

        [StructLayout(LayoutKind.Sequential)]
        public struct INPUT
        {
            public uint type;
            public InputUnion U;
        }

        [StructLayout(LayoutKind.Explicit)]
        public struct InputUnion
        {
            [FieldOffset(0)] public MOUSEINPUT mi;
            [FieldOffset(0)] public KEYBDINPUT ki;
            [FieldOffset(0)] public HARDWAREINPUT hi;
        }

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

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        [DllImport("user32.dll")]
        public static extern uint MapVirtualKey(uint uCode, uint uMapType);

        public static INPUT KeyDown(ushort vk)
        {
            return MakeKey(vk, 0);
        }

        public static INPUT KeyUp(ushort vk)
        {
            return MakeKey(vk, KEYEVENTF_KEYUP);
        }

        private static INPUT MakeKey(ushort vk, uint flags)
        {
            INPUT input = new INPUT();
            input.type = INPUT_KEYBOARD;
            input.U.ki.wVk = vk;
            // 显式给扫描码：部分 Office 版本/输入法下，只给 VK 的模拟键不会被识别为真实按键。
            input.U.ki.wScan = (ushort)MapVirtualKey(vk, 0);
            input.U.ki.dwFlags = flags;
            return input;
        }
    }
}
