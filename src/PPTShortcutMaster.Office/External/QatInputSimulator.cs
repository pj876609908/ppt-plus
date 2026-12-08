using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Threading;

namespace PPTShortcutMaster.Office.External
{
    /// <summary>
    /// QAT 输入模拟器（2.0 规划 §4.4、§6）。
    ///
    /// 执行流程：
    /// 1. <see cref="SyntheticInputGuard.TryEnter"/> 打开防递归闸门；
    /// 2. SendInput 发送 Alt 按下/抬起，让 PowerPoint 进入 KeyTip 状态；
    /// 3. 依次发送 KeyTip 的每个字符；
    /// 4. 闸门在超时窗口内保持开启（钩子看到注入键会原样放行），到期自动关闭。
    ///
    /// **不允许在键盘钩子回调里直接调用本类**：SendInput 会阻塞并触发钩子，
    /// 必须在 UI 线程由 Dispatcher 投递执行。
    /// </summary>
    public sealed class QatInputSimulator
    {
        private const string LogSource = "QatInput";

        private readonly SyntheticInputGuard _guard;

        public QatInputSimulator(SyntheticInputGuard guard)
        {
            _guard = guard ?? new SyntheticInputGuard();
        }

        public SyntheticInputGuard Guard { get { return _guard; } }

        /// <summary>把 KeyTip 字符映射为虚拟键码；无法映射时返回 0。</summary>
        public static ushort CharToVirtualKey(char c)
        {
            char upper = char.ToUpperInvariant(c);
            if (upper >= 'A' && upper <= 'Z') return (ushort)upper;
            if (upper >= '0' && upper <= '9') return (ushort)upper;
            if (upper == '-') return 0xBD;   // VK_OEM_MINUS
            return 0;
        }

        /// <summary>
        /// 模拟一次 QAT KeyTip 操作。返回 false 时 error 给出可读原因。
        /// 本方法必须在 PowerPoint UI 线程调用。
        /// </summary>
        public bool Simulate(string keyTip, string reason, int timeoutMs, out string error)
        {
            error = null;
            string normalized = QatCommandConfig.NormalizeKeyTip(keyTip);
            if (normalized.Length == 0)
            {
                error = "KeyTip 为空，无法模拟。";
                return false;
            }

            List<ushort> keys = new List<ushort>();
            foreach (char c in normalized)
            {
                ushort vk = CharToVirtualKey(c);
                if (vk == 0)
                {
                    error = "KeyTip 中的字符 '" + c + "' 无法映射为虚拟键。";
                    return false;
                }
                keys.Add(vk);
            }

            // 重入保护：上一次 QAT 还没走完时拒绝新的模拟输入
            if (!_guard.TryEnter(reason, timeoutMs))
            {
                error = "上一次 QAT 模拟输入尚未结束（闸门仍开启）。请稍后重试。" + _guard.Describe();
                return false;
            }

            try
            {
                List<NativeInput.INPUT> events = new List<NativeInput.INPUT>();
                // Alt 按下/抬起：进入 KeyTip 模式。不要吞掉 Alt 的抬起（见 IMPLEMENTATION_NOTES §6.3）。
                events.Add(NativeInput.KeyDown(NativeInput.VK_MENU));
                events.Add(NativeInput.KeyUp(NativeInput.VK_MENU));
                foreach (ushort vk in keys)
                {
                    events.Add(NativeInput.KeyDown(vk));
                    events.Add(NativeInput.KeyUp(vk));
                }

                NativeInput.INPUT[] array = events.ToArray();
                uint sent = NativeInput.SendInput((uint)array.Length, array, Marshal.SizeOf(typeof(NativeInput.INPUT)));
                if (sent != array.Length)
                {
                    int code = Marshal.GetLastWin32Error();
                    _guard.Abort();
                    error = string.Format(CultureInfo.InvariantCulture,
                        "SendInput 只送出 {0}/{1} 个事件（Win32 错误码 {2}）。可能被 UIPI/安全软件拦截。",
                        sent, array.Length, code);
                    LogService.Instance.Warning(LogSource, error);
                    return false;
                }

                LogService.Instance.Info(LogSource,
                    "已注入 QAT KeyTip " + normalized + "（" + reason + "），" +
                    events.Count + " 个键盘事件；防递归闸门 " + _guard.TimeoutMs + "ms。" + _guard.Describe());
                return true;
            }
            catch (Exception ex)
            {
                _guard.Abort();
                error = "模拟 QAT 输入失败：" + ex.Message;
                LogService.Instance.Error(LogSource, error, ex);
                return false;
            }
        }
    }
}
