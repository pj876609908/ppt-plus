using System;
using System.Globalization;
using System.Windows.Forms;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Office
{
    /// <summary>
    /// 探测 PowerPoint 当前上下文，产出不可变快照供键盘钩子线程读取。
    ///
    /// 为什么需要快照而不是实时查询：
    /// WH_KEYBOARD_LL 回调必须在极短时间内返回（系统有 LowLevelHooksTimeout，默认约 300ms），
    /// 超时会被系统摘除钩子并拖慢全局键盘输入。因此回调里绝不能做 COM 调用。
    /// 快照由 PowerPoint UI 线程周期性刷新，钩子线程只读引用（规划 §7.2）。
    /// </summary>
    public sealed class ContextProbe
    {
        private const string LogSource = "Context";
        private readonly PowerPointSession _session;

        public ContextProbe(PowerPointSession session)
        {
            _session = session;
        }

        /// <summary>连续探测失败次数。成功一次即清零，保证下次再出错仍会立刻告警。</summary>
        private int _probeErrorCount;

        /// <summary>本方法只在 PowerPoint UI 线程调用。</summary>
        public HostContextSnapshot Probe()
        {
            if (_session == null || !_session.IsConnected)
                return HostContextSnapshot.Unavailable;

            HostContextSnapshot result;
            try
            {
                result = ProbeCore();
            }
            catch (Exception ex)
            {
                // 探测失败会让所有快捷键静默放行（IsContextReliable=false），
                // 是"快捷键没反应"最常见的根因之一。原来只在 Debug 记一条，而 Debug
                // 默认关闭，于是 COM 探测整体失效时用户什么线索都拿不到。
                // 改成第一次必报 Warning，之后每 200 次报一次，避免每 150ms 刷屏。
                _probeErrorCount++;
                if (_probeErrorCount == 1 || _probeErrorCount % 200 == 0)
                {
                    LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                        "上下文探测异常（连续 {0} 次）。这期间所有自定义快捷键都会被放行、不执行。原因：{1}",
                        _probeErrorCount, ex.Message));
                }
                else
                {
                    LogService.Instance.Debug(LogSource, "上下文探测异常：" + ex.Message);
                }
                return HostContextSnapshot.Unavailable;
            }

            _probeErrorCount = 0;
            return result;
        }

        private HostContextSnapshot ProbeCore()
        {
            // 放映优先级最高：放映窗口是独立 HWND，且此时不应执行排版命令
            if (_session.GetSlideShowWindowCount() > 0)
                return Snapshot(ContextState.SlideShow, 0);

            int presentations = _session.GetPresentationCount();
            if (presentations == 0)
                return Snapshot(ContextState.NoPresentation, 0, presentations);

            int selType = _session.GetSelectionType();
            switch (selType)
            {
                case PptEnums.ppSelectionText:
                    return Snapshot(ContextState.TextEditing, ShapeCountSafe(), presentations);

                case PptEnums.ppSelectionShapes:
                    {
                        int count = ShapeCountSafe();
                        ContextState state = count > 1 ? ContextState.MultipleShapes : ContextState.SingleShape;
                        return Snapshot(state, count, presentations);
                    }

                case PptEnums.ppSelectionSlides:
                    return Snapshot(ContextState.SlideSelected, 0, presentations);

                case PptEnums.ppSelectionNone:
                    return Snapshot(ContextState.NoSelection, 0, presentations);

                default:
                    // 读不到选择类型（例如窗口正在切换）——返回 Unknown，钩子会放行按键
                    return Snapshot(ContextState.Unknown, 0, presentations);
            }
        }

        private int ShapeCountSafe()
        {
            try
            {
                ShapeRangeInfo info = _session.GetSelectedShapes();
                return info != null ? info.Count : 0;
            }
            catch { return 0; }
        }

        private static HostContextSnapshot Snapshot(ContextState state, int shapeCount)
        {
            return new HostContextSnapshot(state, shapeCount, 1, DateTime.UtcNow);
        }

        private static HostContextSnapshot Snapshot(ContextState state, int shapeCount, int presentations)
        {
            return new HostContextSnapshot(state, shapeCount, presentations, DateTime.UtcNow);
        }
    }

    /// <summary>
    /// 上下文缓存刷新器。必须在 PowerPoint UI 线程上创建与启动，
    /// 这样 WinForms Timer 的 Tick 回调就在 UI 线程执行，COM 调用线程安全。
    /// </summary>
    public sealed class ContextTracker : IDisposable
    {
        private const string LogSource = "ContextTracker";
        private readonly ContextProbe _probe;
        private readonly Timer _timer;
        private volatile HostContextSnapshot _current = HostContextSnapshot.Unavailable;
        private int _consecutiveFailures;
        private bool _started;

        public ContextTracker(PowerPointSession session)
        {
            _probe = new ContextProbe(session);
            _timer = new Timer();
            _timer.Interval = 150;
            _timer.Tick += Timer_Tick;
        }

        /// <summary>最新快照。钩子线程读取此属性，不加锁。</summary>
        public HostContextSnapshot Current { get { return _current; } }

        public bool IsRunning { get { return _started; } }

        public void Start(int intervalMs)
        {
            _timer.Interval = Math.Max(50, Math.Min(2000, intervalMs));
            RefreshNow();
            _timer.Start();
            _started = true;
            LogService.Instance.Info(LogSource,
                "上下文刷新已启动，间隔 " + _timer.Interval.ToString(CultureInfo.InvariantCulture) + "ms。");
        }

        public void Stop()
        {
            _timer.Stop();
            _started = false;
            _current = HostContextSnapshot.Unavailable;
            LogService.Instance.Info(LogSource, "上下文刷新已停止。");
        }

        public void SetInterval(int intervalMs)
        {
            _timer.Interval = Math.Max(50, Math.Min(2000, intervalMs));
        }

        /// <summary>立即刷新一次。执行命令后调用，避免快照滞后导致连续按键判定错误。</summary>
        public void RefreshNow()
        {
            HostContextSnapshot s = _probe.Probe();
            _current = s ?? HostContextSnapshot.Unavailable;

            if (s != null && s.State == ContextState.Unknown)
            {
                _consecutiveFailures++;
                if (_consecutiveFailures == 20)
                {
                    LogService.Instance.Warning(LogSource,
                        "连续 20 次无法读取 PowerPoint 上下文，快捷键将一律放行。请检查是否有模态窗口或异常状态。");
                }
            }
            else
            {
                _consecutiveFailures = 0;
            }
        }

        private void Timer_Tick(object sender, EventArgs e)
        {
            try { RefreshNow(); }
            catch (Exception ex) { LogService.Instance.Debug(LogSource, "刷新失败：" + ex.Message); }
        }

        public void Dispose()
        {
            try { _timer.Stop(); _timer.Dispose(); } catch { }
        }
    }
}
