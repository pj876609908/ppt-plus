using System;
using System.Threading;

namespace PPTShortcutMaster.Core.Threading
{
    /// <summary>QAT 模拟输入的执行状态（规划 §6）。</summary>
    public enum QatExecutionState
    {
        /// <summary>空闲，没有模拟输入在进行。</summary>
        Idle = 0,
        /// <summary>正在向系统注入 KeyTip 输入。</summary>
        Simulating = 1,
        /// <summary>超过保护窗口，已自动解除。</summary>
        TimedOut = 2,
        /// <summary>上一次执行失败或被取消。</summary>
        Aborted = 3
    }

    /// <summary>
    /// 输入防递归闸门（规划 §6）。
    ///
    /// 问题：QAT 第三方按钮必须通过 <c>SendInput</c> 注入 Alt + KeyTip 才能触发。
    /// 而插件自己的键盘钩子会看到这些注入按键——如果也走一遍快捷键匹配，
    /// 就可能再次命中同一个快捷键，形成无限递归，或在用户文本框里留下输入。
    ///
    /// 解法：模拟输入期间打开闸门，钩子线程看到「闸门开启」就直接放行（不匹配、不拦截），
    /// 让按键原样交给 PowerPoint 处理。闸门**必须带超时**：一旦注入代码抛异常或
    /// PowerPoint 没有把 KeyTip 处理完，超时后自动关闭，不会永久吞掉用户的按键。
    ///
    /// 本类是纯逻辑（无 Win32 / Office 依赖），可单元测试；实际的 SendInput 在
    /// PPTShortcutMaster.Office.External.QatInputSimulator 里。
    /// </summary>
    public sealed class SyntheticInputGuard
    {
        /// <summary>默认保护窗口：足够覆盖 Alt → KeyTip → 命令执行，又短到用户几乎无感。</summary>
        public const int DefaultTimeoutMs = 1500;
        /// <summary>允许的最短/最长窗口，防止配置错误把键盘锁死。</summary>
        public const int MinTimeoutMs = 100;
        public const int MaxTimeoutMs = 10000;

        private int _endTick;
        private int _active;          // 0 = 空闲，1 = 开启
        private int _stateValue;      // QatExecutionState
        private int _timeoutMs;
        private string _reason;
        private long _enterCount;
        private long _timeoutCount;

        /// <summary>闸门是否仍处于开启状态。超时后自动视为关闭（并记录一次超时）。</summary>
        public bool IsActive
        {
            get
            {
                if (Volatile.Read(ref _active) == 0) return false;
                int remaining = unchecked(_endTick - Environment.TickCount);
                if (remaining > 0) return true;

                // 超时：由第一个观察者关闭，避免竞态下重复记账
                if (Interlocked.Exchange(ref _active, 0) == 1)
                {
                    Interlocked.Increment(ref _timeoutCount);
                    Volatile.Write(ref _stateValue, (int)QatExecutionState.TimedOut);
                }
                return false;
            }
        }

        public QatExecutionState State
        {
            get
            {
                // 读 State 时先让 IsActive 有机会处理超时
                bool ignored = IsActive;
                return (QatExecutionState)Volatile.Read(ref _stateValue);
            }
        }

        /// <summary>本次/最近一次模拟输入的原因（快捷键 + 命令 ID），用于诊断日志。</summary>
        public string Reason { get { return Volatile.Read(ref _reason); } }

        public int TimeoutMs { get { return Volatile.Read(ref _timeoutMs); } }

        /// <summary>累计进入模拟输入的次数。</summary>
        public long EnterCount { get { return Interlocked.Read(ref _enterCount); } }

        /// <summary>累计超时次数。持续增长说明有 Provider 在注入后没有正确 Exit。</summary>
        public long TimeoutCount { get { return Interlocked.Read(ref _timeoutCount); } }

        /// <summary>
        /// 打开闸门。返回 false 表示已有一个模拟输入在进行，本次拒绝重入
        /// （QAT 是串行操作，重入只会互相打断）。
        /// </summary>
        public bool TryEnter(string reason, int timeoutMs)
        {
            if (Interlocked.CompareExchange(ref _active, 1, 0) != 0)
            {
                // 已有模拟输入：若已超时则允许接管，否则拒绝
                if (IsActive) return false;
                Interlocked.Exchange(ref _active, 1);
            }

            int effective = timeoutMs <= 0 ? DefaultTimeoutMs : timeoutMs;
            if (effective < MinTimeoutMs) effective = MinTimeoutMs;
            if (effective > MaxTimeoutMs) effective = MaxTimeoutMs;

            Volatile.Write(ref _timeoutMs, effective);
            Volatile.Write(ref _reason, reason ?? string.Empty);
            Volatile.Write(ref _endTick, unchecked(Environment.TickCount + effective));
            Volatile.Write(ref _stateValue, (int)QatExecutionState.Simulating);
            Interlocked.Increment(ref _enterCount);
            return true;
        }

        /// <summary>关闭闸门。可重复调用。</summary>
        public void Exit()
        {
            Interlocked.Exchange(ref _active, 0);
            // 若本次是正常结束，状态回到 Idle；超时状态保留到下一次进入，便于诊断
            if (Volatile.Read(ref _stateValue) == (int)QatExecutionState.Simulating)
                Volatile.Write(ref _stateValue, (int)QatExecutionState.Idle);
        }

        /// <summary>标记为异常中止（例如 SendInput 返回 0）。</summary>
        public void Abort()
        {
            Volatile.Write(ref _stateValue, (int)QatExecutionState.Aborted);
            Interlocked.Exchange(ref _active, 0);
        }

        /// <summary>
        /// 判断一条按键是否属于「本次模拟输入」。消息钩子看不到 LLKHF_INJECTED 标记，
        /// 因此不能只看注入位；闸门开启期间一律视为模拟输入（放行且不匹配）。
        /// </summary>
        public bool ShouldBypassMatching()
        {
            return IsActive;
        }

        public string Describe()
        {
            QatExecutionState s = State;
            string text = "QAT 输入闸门：" + s;
            if (s == QatExecutionState.Simulating)
                text += "（剩余约 " + Math.Max(0, unchecked(_endTick - Environment.TickCount)) + "ms）";
            if (!string.IsNullOrEmpty(Reason)) text += "，原因：" + Reason;
            text += "，累计 " + EnterCount + " 次";
            if (TimeoutCount > 0) text += "，超时 " + TimeoutCount + " 次";
            return text;
        }
    }
}
