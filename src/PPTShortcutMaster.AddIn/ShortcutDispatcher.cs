using System;
using System.Globalization;
using System.Windows.Forms;
using PPTShortcutMaster.AddIn.Keyboard;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Shortcuts;
using PPTShortcutMaster.Office;

namespace PPTShortcutMaster.AddIn
{
    /// <summary>
    /// 把「键盘事件」接到「命令执行」上（规划 §3.2 线程与执行模型）。
    ///
    ///   钩子线程：读上下文快照 -> 字典匹配 -> 决定是否拦截 -> 投递到 UI 线程
    ///   UI  线程：执行 ExecuteMso / Interop 排版 -> 刷新上下文快照
    ///
    /// 两个线程之间只通过 volatile 快照（读）和 PostMessage（写）通信，
    /// 钩子线程永远不会阻塞在 COM 调用上。
    /// </summary>
    public sealed class ShortcutDispatcher : IDisposable
    {
        private const string LogSource = "Dispatch";

        private readonly ApplicationCore _core;
        private readonly PowerPointSession _session;
        private readonly CommandExecutor _executor;
        private readonly ContextTracker _tracker;
        private readonly UiThreadDispatcher _ui;
        private readonly KeyboardHookService _hook;
        private readonly Timer _watchdog;

        private long _lastSlowCallbackCount;
        private bool _started;
        private bool _disposed;

        public ShortcutDispatcher(ApplicationCore core, PowerPointSession session)
        {
            _core = core;
            _session = session;
            _executor = new CommandExecutor(session, core.Commands);
            _tracker = new ContextTracker(session);
            _ui = new UiThreadDispatcher();
            _hook = new KeyboardHookService();
            _hook.Processor = OnKey;

            // 健康检查（规划 §13「Hook 超时或被移除」）：
            // Windows 摘除 LL 钩子时不会通知进程，因此以「慢回调次数增长」作为重建信号。
            _watchdog = new Timer();
            _watchdog.Interval = 30000;
            _watchdog.Tick += Watchdog_Tick;
        }

        public KeyboardHookService Hook { get { return _hook; } }
        public ContextTracker Tracker { get { return _tracker; } }
        public UiThreadDispatcher Ui { get { return _ui; } }
        public CommandExecutor Executor { get { return _executor; } }
        public bool IsStarted { get { return _started; } }

        /// <summary>最近一次命令执行结果，供界面状态栏显示。</summary>
        public string LastResultText { get; private set; }

        /// <summary>状态变化（暂停/恢复、命令执行完成）时触发，界面据此刷新。</summary>
        public event EventHandler StateChanged;

        private void OnStateChanged()
        {
            EventHandler h = StateChanged;
            if (h != null)
            {
                try { h(this, EventArgs.Empty); } catch { }
            }
        }

        // ---------------- 生命周期 ----------------

        /// <summary>必须在 PowerPoint UI 线程调用。</summary>
        public bool Start(out string error)
        {
            error = null;
            if (_started) return true;

            try
            {
                _ui.Initialize();
                ApplySettings();
                _tracker.Start(_core.Settings.ContextRefreshIntervalMs);

                if (!_hook.Start(out error))
                {
                    LogService.Instance.Error(LogSource, "键盘钩子启动失败：" + error);
                    _tracker.Stop();
                    return false;
                }

                _started = true;
                _watchdog.Start();
                LogService.Instance.Info(LogSource, "快捷键引擎已启动。" + _core.GetStatusSummary());
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                LogService.Instance.Error(LogSource, "启动快捷键引擎失败", ex);
                return false;
            }
        }

        public void Stop()
        {
            if (!_started) return;
            _started = false;
            try { _watchdog.Stop(); } catch { }
            try { _hook.Stop(); } catch (Exception ex) { LogService.Instance.Warning(LogSource, "停止钩子失败", ex); }
            try { _tracker.Stop(); } catch { }
            LogService.Instance.Info(LogSource, "快捷键引擎已停止。");
            OnStateChanged();
        }

        /// <summary>设置变更后重新应用到运行时（立即生效，无需重启 PowerPoint）。</summary>
        public void ApplySettings()
        {
            if (_core.Settings == null) return;
            _hook.IgnoreInjectedKeys = _core.Settings.IgnoreInjectedKeys;
            _hook.TreatCtrlAltAsAltGr = _core.Settings.TreatCtrlAltAsAltGr;
            _executor.NudgeStepPoints = _core.Settings.NudgeStepPoints;
            _tracker.SetInterval(_core.Settings.ContextRefreshIntervalMs);
            _core.ApplyRuntimeState();
        }

        // ---------------- 钩子线程 ----------------

        /// <summary>
        /// 键盘钩子回调的处理入口。运行在钩子线程上，
        /// 严禁 COM 调用、IO、加锁（规划 §7.1）。
        /// </summary>
        private HookDecision OnKey(KeyEventInfo key)
        {
            if (_disposed || !_started) return HookDecision.Pass;
            if (_core.IsPaused) return HookDecision.Pass;

            // 前台不是本 PowerPoint 实例：完全不干预（也顺带解决多实例路由）
            if (!ForegroundWatcher.IsForegroundOwnHost()) return HookDecision.Pass;

            KeyContext ctx = new KeyContext();
            ctx.Host = _tracker.Current;
            ctx.ForegroundIsHost = true;
            ctx.ForegroundIsModal = ForegroundWatcher.IsForegroundModal();
            ctx.ListeningPaused = _core.IsPaused;

            ShortcutMatch match = _core.Matcher.Match(key, ctx);

            if (match.Status == MatchStatus.Hit)
            {
                ShortcutMatch captured = match;
                _ui.Post(delegate { ExecuteHit(captured); });
                return HookDecision.Block;
            }

            if (match.Status == MatchStatus.Blocked && LogService.Instance.MinLevel <= LogLevel.Debug)
            {
                LogService.Instance.Debug(LogSource,
                    "已放行 " + key.ToChord().ToDisplayString() + "：" + match.Reason);
            }
            return HookDecision.Pass;
        }

        // ---------------- UI 线程 ----------------

        private void ExecuteHit(ShortcutMatch match)
        {
            CommandDefinition cmd = match.Command;
            string keyText = match.Binding != null ? match.Binding.Key : "?";

            try
            {
                CommandResult result = _executor.Execute(cmd);
                LastResultText = keyText + " → " + cmd.Name + " : " +
                                 (result.Success ? "成功" : "失败 - " + result.Message);

                if (result.Success)
                    LogService.Instance.Info(LogSource, LastResultText);
                else
                    LogService.Instance.Warning(LogSource, LastResultText);
            }
            catch (Exception ex)
            {
                LastResultText = keyText + " → " + cmd.Name + " : 异常 - " + ex.Message;
                LogService.Instance.Error(LogSource, "执行命令时异常", ex);
            }
            finally
            {
                // 命令可能改变了选择状态（例如 select_all_shapes），立即刷新快照，
                // 避免下一次按键用到过期上下文
                try { _tracker.RefreshNow(); } catch { }
                OnStateChanged();
            }
        }

        private void Watchdog_Tick(object sender, EventArgs e)
        {
            try
            {
                long slow = _hook.SlowCallbackCount;
                if (slow - _lastSlowCallbackCount >= 3)
                {
                    _lastSlowCallbackCount = slow;
                    string err;
                    LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                        "检测到 {0} 次慢回调，钩子可能已被系统摘除，正在重建。", slow));
                    _hook.Reinstall(out err);
                    if (err != null)
                        LogService.Instance.Error(LogSource, "重建钩子失败：" + err);
                }
                else
                {
                    _lastSlowCallbackCount = slow;
                }
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, "健康检查异常：" + ex.Message);
            }
        }

        /// <summary>诊断信息，显示在设置界面的状态页。</summary>
        public string GetDiagnostics()
        {
            HostContextSnapshot s = _tracker.Current;
            return string.Format(CultureInfo.InvariantCulture,
                "监听：{0}\r\n" +
                "上下文：{1}（选中 {2} 个对象，快照时间 {3}）\r\n" +
                "前台窗口：{4}\r\n" +
                "按键统计：keydown {5}，已拦截 {6}，慢回调 {7}，最大回调耗时 {8}ms\r\n" +
                "待执行任务：{9}\r\n" +
                "最近结果：{10}",
                _hook.IsRunning ? "运行中" : "已停止",
                s != null ? ContextMaskExtensions.Describe(s.State) : "无",
                s != null ? s.SelectedShapeCount : 0,
                s != null && s.CapturedAtUtc != DateTime.MinValue
                    ? s.CapturedAtUtc.ToLocalTime().ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture)
                    : "从未刷新",
                ForegroundWatcher.DescribeForeground(),
                _hook.KeyDownCount, _hook.SwallowedCount, _hook.SlowCallbackCount, _hook.MaxCallbackMs,
                _ui.PendingCount,
                LastResultText ?? "（尚未执行命令）");
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Stop();
            try { _watchdog.Dispose(); } catch { }
            try { _tracker.Dispose(); } catch { }
            try { _ui.Dispose(); } catch { }
            try { _hook.Dispose(); } catch { }
        }
    }
}
