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

        /// <summary>因"自检无应答"而重挂钩子的次数上限用计数。见 Watchdog_Tick 里的护栏说明。</summary>
        private int _selfTestReinstallCount;
        private bool _started;
        private bool _disposed;

        // 排障用：settings.json 的 logAllKeyEvents 开启后，记录每一次按键的判定结果。
        private volatile bool _logAllKeyEvents;
        private string _lastBlockedSignature;
        private long _lastBlockedTick;
        private string _lastIgnoredNote;
        private long _lastIgnoredNoteTick;
        private volatile string _lastDecisionText;

        public ShortcutDispatcher(ApplicationCore core, PowerPointSession session)
        {
            _core = core;
            _session = session;
            _executor = new CommandExecutor(session, core.Commands, core.External, delegate { return core.Settings; });
            _tracker = new ContextTracker(session);
            _ui = new UiThreadDispatcher();
            _hook = new KeyboardHookService();
            _hook.Processor = OnKey;
            // 钩子层的提示（如"注入键被过滤"）也要显示到「最近判定」，
            // 否则界面只会一直写"尚未收到按键"，把两种完全不同的原因混成一种。
            _hook.NoticeRaised += delegate(string note) { SetDecision(note); };

            // 健康检查（规划 §13「Hook 超时或被移除」）。
            //
            // 30 秒一次太慢了：钩子被摘除之后，用户在这 30 秒里按的每一个键都白按，
            // 而自检本身还要一个应答窗口，最坏要一分钟才恢复。改成 5 秒——每次心跳只做
            // 几次计数比较，最多注入一个虚拟键，开销可以忽略。
            _watchdog = new Timer();
            _watchdog.Interval = 5000;
            _watchdog.Tick += Watchdog_Tick;
        }

        public KeyboardHookService Hook { get { return _hook; } }
        public PowerPointSession Session { get { return _session; } }
        public ContextTracker Tracker { get { return _tracker; } }
        public UiThreadDispatcher Ui { get { return _ui; } }
        public CommandExecutor Executor { get { return _executor; } }
        public bool IsStarted { get { return _started; } }

        /// <summary>最近一次命令执行结果，供界面状态栏显示。</summary>
        public string LastResultText { get; private set; }

        /// <summary>
        /// 最近一次按键的判定结果（命中 / 已放行+原因 / 未绑定）。
        /// 显示在功能区状态标签上，让用户不用翻日志就知道"刚才那下为什么没反应"。
        /// 只在有修饰键或命中绑定时更新，避免普通打字把它刷成噪音。
        /// </summary>
        public string LastDecisionText
        {
            get { return _lastDecisionText; }
            private set { _lastDecisionText = value; }
        }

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

                // 首选把钩子装在 PowerPoint 自己的 UI 线程上（WH_GETMESSAGE）。
                // 全局低级键盘钩子在本机反复出现「句柄有效、线程在泵消息、却零回调」，
                // 而消息钩子不受 LowLevelHooksTimeout 约束，也不会被系统静默摘除。
                _hook.UiThreadId = _ui.OwnerThreadId;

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
            _logAllKeyEvents = _core.Settings.LogAllKeyEvents;
            _hook.SwallowAltKeyUp = _core.Settings.SwallowAltKeyUp;
            ForegroundWatcher.ForegroundGraceMs = _core.Settings.ForegroundGraceMs;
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

            // QAT 模拟输入闸门（2.0 规划 §6）：注入的 Alt/KeyTip 必须原样交给 PowerPoint，
            // 不能再走匹配。这一判断必须放在所有其它分支之前——包括前台闸门与暂停检查，
            // 否则切换窗口/暂停时注入键可能被错误拦截或记录成用户按键。
            if (_executor.SyntheticGuard.IsActive) return HookDecision.Pass;

            if (_core.IsPaused)
            {
                // 这条路径以前完全静默：引擎处于暂停时按键一律放行，日志里一个字都不留，
                // 和「钩子没收到按键」「前台判定错了」在现象上无法区分。
                NoteIgnoredKey("插件处于暂停状态（功能区「暂停/恢复」或 settings.json 的 startPaused），按键原样放行。", true);
                return HookDecision.Pass;
            }

            // 前台不是本 PowerPoint 实例：完全不干预（也顺带解决多实例路由）。
            //
            // 这里曾经是**彻底静默**的 return，也正是"快捷键没反应、日志里什么都没有"
            // 的最大来源。现在不仅记日志，还把闸门看到的原始事实（hwnd/pid/class/判决）
            // 一起带出去——因为「闸门判错了」和「前台真的不是 PowerPoint」需要靠这行区分。
            ForegroundWatcher.HostVerdict verdict;
            if (!ForegroundWatcher.Check(out verdict))
            {
                bool ownUiOpen = ForegroundWatcher.OwnUiWindowOpen;
                // verdict 的英文枚举名一起写进日志与标签：tools\gate-selftest.ps1 靠它做断言
                // （PowerShell 5.1 会把无 BOM 脚本里的中文字面量按 ANSI 解码成乱码，
                //  所以任何要匹配这条日志的工具都不能依赖中文片段）。
                string reason;
                if (verdict == ForegroundWatcher.HostVerdict.BlockedByOwnUi)
                    reason = "插件设置窗口在前台，按键已放行（录入快捷键期间不执行命令）。关掉设置窗口再试。[verdict=OwnUi]";
                else if (verdict == ForegroundWatcher.HostVerdict.Transient)
                    reason = "前台是系统切换过程中的临时窗口，且已超过宽限期。[verdict=Transient]";
                else
                    reason = "前台不是本 PowerPoint 窗口。[verdict=Foreign]";

                NoteIgnoredKey(reason,
                    ownUiOpen || verdict != ForegroundWatcher.HostVerdict.Foreign);
                return HookDecision.Pass;
            }

            KeyContext ctx = new KeyContext();
            ctx.Host = _tracker.Current;
            ctx.ForegroundIsHost = true;
            ctx.ForegroundIsModal = ForegroundWatcher.IsForegroundModal();
            ctx.ListeningPaused = _core.IsPaused;
            ctx.SyntheticInputActive = _executor.SyntheticGuard.IsActive;

            ShortcutMatch match = _core.Matcher.Match(key, ctx);
            bool trace = _logAllKeyEvents;
            string chordText = trace || match.Status != MatchStatus.NotBound
                ? key.ToChord().ToDisplayString()
                : null;

            if (match.Status == MatchStatus.Hit)
            {
                SetDecision(chordText + " → 执行「" + match.Command.Name + "」");
                if (trace)
                {
                    LogService.Instance.Info(LogSource,
                        "按键 " + chordText + "：命中，已拦截并投递执行 " + match.Command.Id +
                        "。" + DescribeContext(ctx));
                }
                ShortcutMatch captured = match;
                CommandContext executionContext = CommandContext.FromSnapshot(ctx.Host)
                    .WithForegroundModal(ctx.ForegroundIsModal);
                _ui.Post(delegate { ExecuteHit(captured, executionContext); });
                return HookDecision.Block;
            }

            if (match.Status == MatchStatus.Blocked)
            {
                // 用户按了自己绑定过的组合键却没反应——这是最需要解释的情况，
                // 因此提到 Info 级别（原来只在 Debug 记，而 Debug 默认关闭，
                // 结果就是"快捷键不起作用"却连一条日志都没有，无从排查）。
                SetDecision(chordText + " → 已放行：" + match.Reason);
                LogBlockedThrottled(chordText, match.Reason, ctx);
                return HookDecision.Pass;
            }

            if (trace)
            {
                SetDecision(chordText + " → 未绑定");
                LogService.Instance.Info(LogSource,
                    "按键 " + chordText + "：未绑定，原样放行。" + DescribeContext(ctx));
            }
            return HookDecision.Pass;
        }

        /// <summary>
        /// 更新「最近判定」并在文本变化时通知界面刷新。
        ///
        /// 只在变化时通知：按住一个键会以每秒几十次的频率重复触发，
        /// 每次都刷功能区会让 PowerPoint 一直重绘。
        /// 本方法在钩子线程上调用，订阅方必须自行把 COM 调用调度回 UI 线程。
        /// </summary>
        private void SetDecision(string text)
        {
            if (text == _lastDecisionText) return;
            _lastDecisionText = text;
            OnStateChanged();
        }

        /// <summary>
        /// 记录一次「按键被直接放行、连匹配都没走到」的原因。
        ///
        /// 节流：同一原因 5 秒内只记一次——否则在别的应用里正常打字时，
        /// 每个键都会触发一次，日志瞬间被刷爆。
        /// </summary>
        /// <param name="alwaysLog">
        /// true 表示这是"用户几乎一定会困惑"的情形（设置窗口挡住了快捷键、引擎被暂停），
        /// 即使没开逐键日志也要记；false 表示常规的"前台是别的应用"，只在排障时记。
        /// </param>
        private void NoteIgnoredKey(string reason, bool alwaysLog)
        {
            try
            {
                long now = Environment.TickCount;
                bool changed = reason != _lastIgnoredNote;
                if (!changed && now - _lastIgnoredNoteTick < 5000) return;
                _lastIgnoredNote = reason;
                _lastIgnoredNoteTick = now;

                // 前台判定被挡住时必须把闸门看到的原始窗口一起带出去。
                // 少了这一条，「闸门判错了」和「前台真的不是 PowerPoint」在日志里长得一样，
                // 这次就因此白跑了两轮。
                string detail = ForegroundWatcher.LastRejectDetail;
                string line = string.IsNullOrEmpty(detail) ? reason : reason + "　" + detail;

                SetDecision("→ 已放行：" + (string.IsNullOrEmpty(ForegroundWatcher.LastRejectWindow)
                    ? reason
                    : reason + "（" + ForegroundWatcher.LastRejectWindow + "）"));
                if (alwaysLog || _logAllKeyEvents)
                    LogService.Instance.Info(LogSource, "按键未进入匹配：" + line);
            }
            catch { }
        }

        /// <summary>
        /// 放行原因的节流日志。按住一个键会以每秒几十次的频率重复触发，
        /// 全量记录会把日志瞬间刷爆，因此同一「组合键 + 原因」3 秒内只记一次。
        /// </summary>
        private void LogBlockedThrottled(string chordText, string reason, KeyContext ctx)
        {
            try
            {
                string signature = chordText + "|" + reason;
                long now = Environment.TickCount;
                if (signature == _lastBlockedSignature && now - _lastBlockedTick < 3000) return;
                _lastBlockedSignature = signature;
                _lastBlockedTick = now;

                LogService.Instance.Info(LogSource,
                    "已放行 " + chordText + "：" + reason + "　" + DescribeContext(ctx));
            }
            catch { }
        }

        private static string DescribeContext(KeyContext ctx)
        {
            try
            {
                HostContextSnapshot s = ctx.Host;
                return string.Format(CultureInfo.InvariantCulture,
                    "[上下文：{0}，选中 {1} 个对象，快照{2}，模态框={3}]",
                    ContextMaskExtensions.Describe(ctx.EffectiveState),
                    s != null ? s.SelectedShapeCount : 0,
                    s == null || s.CapturedAtUtc == DateTime.MinValue
                        ? "从未刷新"
                        : "龄 " + (int)(DateTime.UtcNow - s.CapturedAtUtc).TotalMilliseconds + "ms",
                    ctx.ForegroundIsModal);
            }
            catch
            {
                return "[上下文：读取失败]";
            }
        }

        // ---------------- UI 线程 ----------------

        private void ExecuteHit(ShortcutMatch match, CommandContext context)
        {
            CommandDefinition cmd = match.Command;
            string keyText = match.Binding != null ? match.Binding.Key : "?";

            try
            {
                CommandExecutionResult result = _executor.ExecuteCore(cmd, context);
                LastResultText = keyText + " → " + cmd.Name + " : " +
                                 (result.Success ? "成功" : "失败 - " + result.Message);

                if (result.Success)
                    LogService.Instance.Info(LogSource, LastResultText + "（" + result.ProviderId + "）");
                else
                    LogService.Instance.Warning(LogSource, LastResultText + "（" + result.ProviderId + "）");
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
                // 先查钩子线程是否还活着。它卡死时不会产生任何回调，所以「慢回调计数」
                // 永远不增长，靠原来的判据根本发现不了——而这恰恰是最严重的失效形态：
                // IsRunning 仍然是 true（只检查句柄非空），看起来一切正常，按键却石沉大海。
                bool alive = _hook.ProbeLiveness();
                if (!alive)
                {
                    // 两种成因在日志里必须分开写，否则下次排查又要靠猜：
                    //   探针没回应 = 钩子线程卡死（回调里做了阻塞的事）
                    //   哨兵在响而主钩子不响 = 主钩子被系统静默摘除
                    bool removed = _hook.MainHookLooksRemoved;
                    LogService.Instance.Error(LogSource,
                        (removed
                            ? "主钩子已被系统静默摘除（哨兵收到 " + _hook.SentinelKeyDownCount +
                              " 条按键，主钩子只收到 " + _hook.KeyDownCount + " 条）——"
                            : "钩子线程在 " + KeyboardHookService.ProbeTimeoutMs.ToString(CultureInfo.InvariantCulture) +
                              "ms 内没有处理存活探针（最后泵消息于 " + PumpAgeMs() + "ms 前），线程已卡死——") +
                        "正在重建。若这条反复出现，说明回调里有东西阻塞：检查是否有程序占用 explorer " +
                        "的壳层窗口、或安全软件在钩子链上做了慢操作。");
                    string err;
                    _hook.Reinstall(out err);
                    if (err != null)
                        LogService.Instance.Error(LogSource, "重建钩子失败：" + err);
                    _lastSlowCallbackCount = _hook.SlowCallbackCount;
                    OnStateChanged();
                    return;
                }

                // 主动自检：静默一段时间后自己注入一个虚拟键，看钩子还送不送得回来。
                // 这是唯一能发现「钩子被系统静默摘除」的办法——句柄还在、线程还在泵消息、
                // 存活探针照常应答，三项健康信号全绿，但按键一个都进不来（2026-12-08 本机实测：
                // 启动约 15 秒后主钩子与哨兵一起停止投递，日志里再无任何按键行）。
                KeyboardHookService.SelfTestState st = _hook.TickSelfTest();
                if (st == KeyboardHookService.SelfTestState.Unanswered)
                {
                    // 自检不可靠时的护栏。实测（2026-12-08）：从 PowerPoint 自己的 UI 线程
                    // SendInput 注入的键，**有时**不会回到本进程的钩子回调，而真实按键一直正常。
                    // 只凭"自检没应答"就重挂，会每 10 秒无谓地摘挂一次钩子——那比原来的病更糟。
                    // 因此加两道闸：
                    //   1. 只要主钩子收到过任何回调（RawCallbackCount > 0），它就是活的，不重挂；
                    //   2. 整个会话最多因自检重挂 2 次，之后只报告一次，不再反复折腾。
                    if (_hook.RawCallbackCount > 0)
                    {
                        LogService.Instance.Warning(LogSource,
                            "自检键没回来，但主钩子确实收到过 " + _hook.RawCallbackCount +
                            " 次回调，说明钩子是活的——本次注入不可靠，忽略，不重挂。");
                    }
                    else if (_selfTestReinstallCount < 2)
                    {
                        _selfTestReinstallCount++;
                        string err;
                        LogService.Instance.Error(LogSource,
                            "自检键没有回到钩子回调，且主钩子从未收到过任何回调：判定钩子已被摘除，正在重挂（第 " +
                            _selfTestReinstallCount + " 次）。" + _hook.DeliveryVerdict);
                        _hook.Reinstall(out err);
                        if (err != null)
                            LogService.Instance.Error(LogSource, "重挂钩子失败：" + err);
                        OnStateChanged();
                        return;
                    }
                    else if (_selfTestReinstallCount == 2)
                    {
                        _selfTestReinstallCount++;   // 只报告一次
                        LogService.Instance.Error(LogSource,
                            "自检连续无应答且已重挂 2 次仍无回调：停止自动重挂，避免反复摘挂。" +
                            "这台机器上从本进程注入的按键可能不会被投递（自检手段失效），" +
                            "请以真实按键为准。" + _hook.DeliveryVerdict);
                    }
                }

                long slow = _hook.SlowCallbackCount;
                // 一次慢回调就重挂，不再等累计 3 次。系统摘钩的阈值约 300ms，
                // 而我们的慢回调阈值是 50ms——第一次超时就可能已经被摘了，
                // 等三次等于让用户白按三次键，而且被摘之后计数根本不会再增长，永远等不到第三次。
                if (slow > _lastSlowCallbackCount)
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

        /// <summary>钩子线程距今多少毫秒没有泵过消息；-1 表示从未。</summary>
        private int PumpAgeMs()
        {
            int last = _hook.LastPumpTick;
            return last == 0 ? -1 : unchecked(Environment.TickCount - last);
        }

        /// <summary>诊断信息，显示在设置界面的状态页。</summary>
        public string GetDiagnostics()
        {
            HostContextSnapshot s = _tracker.Current;
            return string.Format(CultureInfo.InvariantCulture,
                "监听：{0}\r\n" +
                "设置窗口：{1}\r\n" +
                "上下文：{2}（选中 {3} 个对象，快照时间 {4}）\r\n" +
                "前台窗口：{5}\r\n" +
                "前台闸门：{6}\r\n" +
                "按键统计：keydown {7}（其中修饰键 {15}、注入被忽略 {16}），已拦截 {8}，慢回调 {9}，最大回调耗时 {10}ms\r\n" +
                "钩子线程：{17}\r\n" +
                "按键交付：{18}\r\n" +
                "逐键日志：{11}\r\n" +
                "待执行任务：{12}\r\n" +
                "最近判定：{13}\r\n" +
                "最近结果：{14}",
                HookHealthDescription(),
                ForegroundWatcher.OwnUiWindowOpen
                    ? (ForegroundWatcher.IsOwnUiWindowForeground()
                        ? "打开中且在前台 —— 此时快捷键一律不执行（否则没法录入快捷键）"
                        : "打开中 —— 若它遮挡了幻灯片，请先关闭再试快捷键")
                    : "未打开",
                s != null ? ContextMaskExtensions.Describe(s.State) : "无",
                s != null ? s.SelectedShapeCount : 0,
                s != null && s.CapturedAtUtc != DateTime.MinValue
                    ? s.CapturedAtUtc.ToLocalTime().ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture)
                    : "从未刷新",
                ForegroundWatcher.DescribeForeground(),
                ForegroundWatcher.DescribeVerdictCounts(),
                _hook.KeyDownCount, _hook.SwallowedCount, _hook.SlowCallbackCount, _hook.MaxCallbackMs,
                _logAllKeyEvents ? "已开启（每次按键都会写日志）" : "关闭",
                _ui.PendingCount,
                LastDecisionText ?? "（尚未收到按键）",
                LastResultText ?? "（尚未执行命令）",
                _hook.ModifierDownCount,
                _hook.InjectedDownCount,
                PumpDescription(),
                DeliveryDescription()) +
                "\r\n" + _executor.DescribeProviders();
        }

        /// <summary>
        /// 主钩子与哨兵钩子的对比。这一行是专门用来回答「按了没反应但日志什么都没说」的：
        /// 句柄非空 + 线程在泵消息 + keydown 为 0，过去只能是悬案，现在能分出三种原因。
        /// </summary>
        private string DeliveryDescription()
        {
            // 以前这里对「主 0 / 哨兵 0」写的是"别的程序吞掉了、重装也没用"——那句话是错的，
            // 而且是照着没被验证过的猜测写的：2026-12-08 本机实测到钩子失灵时主钩子和哨兵是
            // **一起**停止投递的（Windows 摘的是这个线程上的整套钩子），重挂就能恢复。
            // 现在结论一律来自 KeyboardHookService.DeliveryVerdict，它以主动自检为准。
            int silence = _hook.SilenceMs;
            string head = silence < 0
                ? "从未收到任何按键"
                : "最后一次收到按键是 " + (silence / 1000).ToString(CultureInfo.InvariantCulture) + " 秒前";
            return head + "；" + _hook.DeliveryVerdict;
        }

        /// <summary>
        /// 「监听」这一行的真实状态。
        /// 以前只写「运行中」，而它的判据是钩子句柄非空——句柄在钩子被系统摘除之后**依然是非空的**，
        /// 于是界面上会一直显示运行中，同时按键石沉大海。现在把自检结论并进来。
        /// </summary>
        private string HookHealthDescription()
        {
            if (!_hook.IsRunning) return "已停止（钩子未安装）";
            if (_hook.LooksDead)
                return "**已失联** —— 钩子句柄还在，但收不到按键（多半已被系统摘除），看门狗将自动重挂";
            int silence = _hook.SilenceMs;
            if (silence < 0)
                return "运行中（本会话尚未收到任何按键，自检 " + _hook.SelfTestSentCount + " 次）";
            return "运行中（最后收到按键 " +
                   (silence / 1000).ToString(CultureInfo.InvariantCulture) + " 秒前，自检 " +
                   _hook.SelfTestSentCount + " 次 / 应答 " + _hook.SelfTestReceivedCount + " 次）";
        }

        /// <summary>
        /// 钩子线程的存活描述。单说「运行中」是不够的：句柄非空但线程卡死时
        /// 键一样收不到，而这两种情况在以前那份输出里长得完全一样。
        /// </summary>
        private string PumpDescription()
        {
            int age = PumpAgeMs();
            if (age < 0) return "尚未泵过消息（可能一直没有按键，或线程未启动）";
            int sent = _hook.ProbeAgeMs;
            return "最后泵消息 " + age.ToString(CultureInfo.InvariantCulture) + "ms 前" +
                   (sent < 0 ? "，尚未发过存活探针"
                             : "，最近探针发出于 " + sent.ToString(CultureInfo.InvariantCulture) + "ms 前");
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
