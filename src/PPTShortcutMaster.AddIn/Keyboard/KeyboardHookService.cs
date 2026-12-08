using System;
using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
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

        // 配对吞键：vk -> 按下该键并决定拦截的时刻（Environment.TickCount 基准），0 = 未挂起。
        //
        // 为什么不用 bool：bool 版是**无限期**的挂起标记。一旦某次被吞按键的 key-up
        // 没送到我们手里（切窗口、钩子被系统摘除又重装、焦点丢失、按下后被系统吞掉），
        // 标记就一直亮着，于是**下一次**用户真的按 Alt+Tab 时，那个毫不相干的 Alt 抬起
        // 被我们吞掉 → 资源管理器收不到 Alt 释放 → Alt+Tab 切换器卡在屏幕上占住前台
        // （实测可见 explorer 的 MultitaskingViewFrame / ForegroundStaging 长期是前台窗口）。
        // 这正是「第一次成功后快捷键再也不生效，切回去也一直提示不是前台窗口」的成因之一，
        // 而无限期挂起本身就是必须修的缺陷：改成带时刻的、会过期的挂起。
        private readonly int[] _swallowKeyUpAt = new int[256];
        private const int PendingUpWindowMs = 3000;

        /// <summary>
        /// 一次挂起的 key-up 是否仍然属于当初那次被吞的 key-down。纯函数，便于单测。
        /// armedTick 为 0 表示没有挂起（TickCount 只在开机后第一毫秒取到 0，可忽略）。
        /// 用无符号差值比较，这样 TickCount 每 24.9 天回绕一次也不会误判。
        /// </summary>
        internal static bool ShouldConsumePendingUp(int armedTick, int nowTick, int windowMs)
        {
            if (armedTick == 0) return false;
            if (windowMs <= 0) return false;
            int age = unchecked(nowTick - armedTick);
            return age >= 0 && age <= windowMs;
        }
        private readonly ManualResetEventSlim _ready = new ManualResetEventSlim(false);
        private readonly Stopwatch _callbackWatch = new Stopwatch();

        private Thread _thread;
        private int _threadId;
        private volatile IntPtr _hook = IntPtr.Zero;
        private volatile bool _stopRequested;
        private NativeMethods.LowLevelKeyboardProc _proc;
        private string _startupError;
        private bool _disposed;
        private bool _loggedInjectedOnce;
        private bool _loggedNoProcessorOnce;
        private volatile int _lastPumpTick;
        private volatile int _probeSentSeq;
        private volatile int _probeHandledSeq;
        private volatile int _probeSentTick;

        // ---- 交付哨兵（canary）+ 主动自检 ----
        //
        // 要解决的问题：Windows 在回调超过 LowLevelHooksTimeout 之后会**静默摘除**低级钩子，
        // 不通知进程。此时 _hook 仍然是非空旧句柄（所以 IsRunning 谎报「运行中」），钩子线程
        // 照常泵消息（所以存活探针也谎报「线程正常」），而按键一个都不再来。
        //
        // 2026-12-08 本机实测推翻了我最初的哨兵设计假设：钩子失灵时主钩子和哨兵是**一起**停的
        // （两个计数都停在同一个值，不再增长），也就是说 Windows 摘的是这个**线程**上的整套钩子，
        // 不是我原先以为的「只摘超时的那一个」。所以「主 < 哨兵」这个判据抓不到实际发生的情况，
        // 「主 == 哨兵」也不再等于「正常」。哨兵仍然留着（它对「只摘一个」的情形有效，且成本几乎为零），
        // 但它不能当作主要判据。
        //
        // 主要判据改成**主动自检**：长时间没听到按键时，自己注入一个无意义的虚拟键
        // （VK 0xFE，键盘上不存在、任何正常软件都不会响应），然后看钩子有没有把它送回来。
        // 收不回来 = 钩子已被摘除 → 重挂。这是唯一不需要等用户按键、也不依赖别人配合的办法，
        // 代价是静默期每几秒注入一个没人会用的键。
        private NativeMethods.LowLevelKeyboardProc _sentinelProc;
        private volatile IntPtr _sentinel = IntPtr.Zero;
        public volatile int SentinelKeyDownCount;

        /// <summary>主钩子回调被调用的总次数（不做任何过滤）。用来判断"回调到底有没有发生"。</summary>
        public volatile int RawCallbackCount;

        /// <summary>主钩子与哨兵的差距达到多少条按键就认定主钩子单独掉线。</summary>
        internal const int DeliveryGap = 2;

        /// <summary>
        /// 自检用的虚拟键码。0xFE 是 Windows 保留的「未分配」VK：普通键盘上没有这个键，
        /// 应用程序收到它也不会产生字符或动作。刻意不用 F13~F24，因为那些键真实存在，
        /// 可能与用户已有的绑定冲突。
        /// </summary>
        internal const int SelfTestVk = 0xFE;

        /// <summary>距上一次收到任何按键多少毫秒没动静了。-1 = 从未收到过。</summary>
        private volatile int _lastKeyTick;
        public volatile int SelfTestSentCount;
        public volatile int SelfTestReceivedCount;
        private volatile int _selfTestPendingTick;
        private volatile int _selfTestPendingBase;

        /// <summary>静默多久之后启动自检（毫秒）。用户没按键时不必频繁注入。</summary>
        internal const int SelfTestAfterSilenceMs = 4000;

        /// <summary>注入后等待回调回来的窗口（毫秒）。超时即判定钩子已死。</summary>
        internal const int SelfTestAnswerWindowMs = 1500;

        /// <summary>
        /// 两次自检的最小间隔（毫秒）。空闲时不必一直往输入流里塞虚拟键：
        /// 应答成功之后隔这么久再验一次，失败之后则不受此限（尽快重挂）。
        /// </summary>
        internal const int SelfTestMinIntervalMs = 15000;

        private volatile int _lastSelfTestSentTick;

        /// <summary>距上一次收到任何按键多久（毫秒）；-1 = 从未。</summary>
        public int SilenceMs
        {
            get
            {
                int t = _lastKeyTick;
                return t == 0 ? -1 : unchecked(Environment.TickCount - t);
            }
        }

        /// <summary>自检结论。</summary>
        internal enum SelfTestState
        {
            /// <summary>不需要自检（最近有按键，或钩子没装）。</summary>
            NotNeeded,
            /// <summary>本次刚注入，还没到判定时机。</summary>
            Sent,
            /// <summary>自检键送回来了——钩子确实在收按键。</summary>
            Answered,
            /// <summary>自检键没送回来——钩子已被系统摘除，需要重挂。</summary>
            Unanswered
        }

        /// <summary>
        /// 看门狗（UI 线程）每次心跳调用。内部维护状态机：静默够久就注入一次自检键，
        /// 等一个应答窗口后判定。**不在钩子线程上运行**，所以可以放心等待若干个心跳周期。
        /// </summary>
        internal SelfTestState TickSelfTest()
        {
            if (_hook == IntPtr.Zero) return SelfTestState.NotNeeded;
            if (_uiThreadMode) return SelfTestState.NotNeeded;   // 消息钩子不需要注入自检

            int now = Environment.TickCount;

            // 1) 结算上一次注入
            int pending = _selfTestPendingTick;
            if (pending != 0)
            {
                if (unchecked(now - pending) < SelfTestAnswerWindowMs)
                    return SelfTestState.Sent;
                _selfTestPendingTick = 0;
                return SelfTestReceivedCount > _selfTestPendingBase
                    ? SelfTestState.Answered
                    : SelfTestState.Unanswered;
            }

            // 2) 最近还听得到按键就不用自检（省掉无意义的注入）
            int lastKey = _lastKeyTick;
            if (lastKey != 0 && unchecked(now - lastKey) < SelfTestAfterSilenceMs)
                return SelfTestState.NotNeeded;

            // 3) 注入一次（成功应答过之后要隔够间隔，避免空闲期一直往输入流里塞虚拟键；
            //    还没应答过就不受间隔限制，尽快判死并重挂）
            if (SelfTestReceivedCount > 0)
            {
                int lastSent = _lastSelfTestSentTick;
                if (lastSent != 0 && unchecked(now - lastSent) < SelfTestMinIntervalMs)
                    return SelfTestState.NotNeeded;
            }
            // 基线必须在注入**之前**取。低级钩子的回调是在 SendInput 内部同步走完的
            // （系统遍历钩子链，我们的钩子线程在 SendInput 阻塞期间就把回调执行掉了），
            // 所以注入返回时 SelfTestReceivedCount 往往已经加过了。若像原来那样在注入之后
            // 才取基线，就会拿"已经加过的值"当基线，永远判成"没应答"——于是每 10 秒
            // 误判一次钩子已死并无谓重挂。这是 2026-12-08 首次自检实测抓到的。
            int baseCount = SelfTestReceivedCount;
            if (!SendSelfTestKey()) return SelfTestState.NotNeeded;
            _lastSelfTestSentTick = now;
            _selfTestPendingBase = baseCount;
            _selfTestPendingTick = now;
            return SelfTestState.Sent;
        }

        private bool SendSelfTestKey()
        {
            try
            {
                NativeMethods.INPUT[] ins = new NativeMethods.INPUT[2];
                ins[0].type = NativeMethods.INPUT_KEYBOARD;
                ins[0].u.ki.wVk = SelfTestVk;
                ins[1].type = NativeMethods.INPUT_KEYBOARD;
                ins[1].u.ki.wVk = SelfTestVk;
                ins[1].u.ki.dwFlags = NativeMethods.KEYEVENTF_KEYUP;
                uint sent = NativeMethods.SendInput(2, ins, NativeMethods.InputStructSize);
                if (sent == 2)
                {
                    Interlocked.Increment(ref SelfTestSentCount);
                    return true;
                }
                LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                    "自检注入失败：SendInput 只送了 {0}/2 条（错误码 {1}）。无法判断钩子是否还活着。",
                    sent, Marshal.GetLastWin32Error()));
                return false;
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, "自检注入异常：" + ex.Message);
                return false;
            }
        }

        /// <summary>
        /// 交付状态的简短结论，用于诊断面板。
        /// 措辞按「能不能据此判断该不该重装」来写，不写模糊话。
        /// </summary>
        public string DeliveryVerdict
        {
            get
            {
                int silence = SilenceMs;
                string tail = string.Format(CultureInfo.InvariantCulture,
                    "（主 {0} / 哨兵 {1} / 自检 {2} 发 {3} 收 / 最后按键 {4}）",
                    KeyDownCount, SentinelKeyDownCount, SelfTestSentCount, SelfTestReceivedCount,
                    silence < 0 ? "从未" : (silence / 1000).ToString(CultureInfo.InvariantCulture) + "s 前");

                if (KeyDownCount + DeliveryGap < SentinelKeyDownCount)
                    return "主钩子单独掉线，只有哨兵还在收键，将自动重挂" + tail;
                if (SelfTestSentCount > 0 && SelfTestReceivedCount == 0)
                    return "**自检键没有送回来：钩子已被系统摘除**，将自动重挂" + tail;
                if (KeyDownCount == 0 && SentinelKeyDownCount == 0)
                {
                    return SelfTestSentCount == 0
                        ? "还没收到过按键，自检也还没触发（静默满 " +
                          (SelfTestAfterSilenceMs / 1000).ToString(CultureInfo.InvariantCulture) + " 秒后自动发一次）" + tail
                        : "自检键已送回来，说明钩子在收按键；只是还没有真实按键到达" + tail;
                }
                return "正常" + tail;
            }
        }
        /// <summary>主钩子是否落后于哨兵（只有主钩子单独掉线时成立）。</summary>
        internal bool MainHookLooksRemoved
        {
            get { return KeyDownCount + DeliveryGap < SentinelKeyDownCount; }
        }

        /// <summary>
        /// 钩子是否已经失灵。两条判据取或：
        ///   1. 自检键注入了却没送回来（实测中真正发生的那种——主钩子与哨兵一起被摘）；
        ///   2. 只有主钩子落后于哨兵（Windows 只摘超时那一个的情形，留作保险）。
        /// </summary>
        public bool LooksDead
        {
            get { return MainHookLooksRemoved || (SelfTestSentCount > 0 && SelfTestReceivedCount == 0); }
        }

        public KeyboardHookService()
        {
            IgnoreInjectedKeys = true;
            TreatCtrlAltAsAltGr = false;
            SwallowAltKeyUp = false;
        }

        /// <summary>按键处理器。在钩子线程上同步调用，必须极快且不抛异常。</summary>
        public Func<KeyEventInfo, HookDecision> Processor { get; set; }

        /// <summary>
        /// 钩子层要告诉界面一句话（例如"注入键被过滤了"）。在钩子线程上触发，
        /// 订阅方必须自己把 UI 更新调度回 UI 线程，不得在这里阻塞。
        /// </summary>
        public event Action<string> NoticeRaised;

        public bool IgnoreInjectedKeys { get; set; }
        public bool TreatCtrlAltAsAltGr { get; set; }

        /// <summary>
        /// 命中的组合键含 Alt 时是否连 Alt 的 key-up 一起吞掉（默认 true）。
        /// 见 <see cref="PPTShortcutMaster.Core.Config.AppSettings.SwallowAltKeyUp"/>。
        /// </summary>
        public bool SwallowAltKeyUp { get; set; }

        public bool IsRunning { get { return _hook != IntPtr.Zero; } }

        /// <summary>
        /// 非 0 时改用「PowerPoint UI 线程上的 WH_GETMESSAGE 消息钩子」，而不是全局低级键盘钩子。
        ///
        /// 为什么要有这条路：WH_KEYBOARD_LL 有一整套很难伺候的失效模式——回调超过
        /// LowLevelHooksTimeout 就被系统**静默摘除**、安装线程必须先有消息队列、
        /// 冷启动 JIT 会吃掉时限、还要自己判断前台是不是本窗口。本机反复实测到
        /// 「句柄有效、线程在泵消息、却一个回调都不来」。
        /// 消息钩子装在宿主自己的 UI 线程上，不受那个时限约束，只看得到真正投递给
        /// PowerPoint 的按键，前台判定天然成立。Office 插件普遍走这条路。
        /// </summary>
        public int UiThreadId { get; set; }

        /// <summary>当前是否运行在 UI 线程消息钩子模式。</summary>
        public bool IsUiThreadMode { get { return _uiThreadMode; } }
        private volatile bool _uiThreadMode;

        // ---- 健康检查统计（规划 §13：Hook 超时或被移除）----
        //
        // 全部 volatile：这些字段在钩子线程上自增、在 UI 线程上读取显示。
        // 不加 volatile 时实测出现过 keydown 少计 1（两次命中只读到 3 次按键），
        // 让排障时误判「钩子没收到按键」。用 int 而不是 long：C# 不允许 volatile long，
        // 而按键计数在一次会话内不可能接近 int 上限。
        public volatile int KeyDownCount;
        /// <summary>其中属于修饰键自身、因此根本没进入匹配器的按键数。</summary>
        public volatile int ModifierDownCount;
        /// <summary>其中带注入标记、被 IgnoreInjectedKeys 丢掉的按键数。</summary>
        public volatile int InjectedDownCount;
        public volatile int SwallowedCount;
        public volatile int SlowCallbackCount;
        public volatile int MaxCallbackMs;

        public bool Start(out string error)
        {
            error = null;
            if (_disposed) { error = "服务已释放。"; return false; }
            if (_hook != IntPtr.Zero) return true;

            _startupError = null;
            _stopRequested = false;
            _probeSentSeq = 0;
            _probeHandledSeq = 0;
            _probeSentTick = 0;
            _lastPumpTick = 0;
            // 哨兵计数**不能**在这里清零：KeyDownCount 是从不清零的，若重装时只把哨兵归零，
            // 主钩子就会凭空「领先」重装之前收到的按键数，而判据是 主 + 余量 < 哨兵——
            // 于是下一次真的被摘除反而永远测不出来。两个计数必须同一口径、同样单调。
            //
            // 自检计数则**必须**成对清零：它们衡量的是"这一份钩子还活着吗"，
            // 重挂之后要给新钩子一次干净的判定机会。否则一次失败会让 LooksDead 永久为真。
            Interlocked.Exchange(ref SelfTestSentCount, 0);
            Interlocked.Exchange(ref SelfTestReceivedCount, 0);
            _selfTestPendingTick = 0;
            _selfTestPendingBase = 0;
            _lastSelfTestSentTick = 0;
            _loggedInjectedOnce = false;
            _loggedNoProcessorOnce = false;
            // 停用期间残留的挂起抬起必须清掉：钩子没在听的时候发生的 key-up 我们没看到，
            // 留着标记会在重新启动后吞掉一次无辜的抬起事件。
            for (int i = 0; i < _swallowKeyUpAt.Length; i++) _swallowKeyUpAt[i] = 0;
            _ready.Reset();

            // 先把回调热路径 JIT 掉，再装钩子。理由见 PrepareHotPath 的注释——
            // 这是「重启后第一次在 PowerPoint 里按键就没反应、之后全哑」的根因所在。
            PrepareHotPath();

            // ---- 首选：PowerPoint UI 线程上的消息钩子 ----
            if (UiThreadId != 0)
            {
                _uiThreadMode = true;
                _proc = MessageHookCallback;
                _hook = NativeMethods.SetWindowsHookEx(
                    NativeMethods.WH_GETMESSAGE, _proc, IntPtr.Zero, (uint)UiThreadId);
                if (_hook == IntPtr.Zero)
                {
                    error = "在 PowerPoint UI 线程上安装消息钩子失败，Win32 错误码 " +
                            Marshal.GetLastWin32Error().ToString(CultureInfo.InvariantCulture);
                    _uiThreadMode = false;
                    return false;
                }
                _threadId = UiThreadId;
                _lastPumpTick = Environment.TickCount;
                LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                    "键盘消息钩子已安装在 PowerPoint UI 线程 (thread={0}, hook=0x{1:X})。" +
                    "这条路不受 LowLevelHooksTimeout 约束，不会被系统静默摘除。",
                    _threadId, _hook.ToInt64()));
                return true;
            }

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

        private static bool _hotPathPrepared;

        /// <summary>
        /// 在装钩子**之前**把回调会用到的方法全部预编译（JIT）掉。
        ///
        /// .NET 的方法第一次被调用时才 JIT。钩子回调第一次走「前台判定 → 上下文 → 匹配器 → 日志」
        /// 这条长路径时，要现场编译几十个方法；刚开机、磁盘冷、杀毒在扫描时很容易超过 Windows 的
        /// LowLevelHooksTimeout（约 200~300ms）。超时后 Windows **静默摘除** WH_KEYBOARD_LL 钩子
        /// 且不通知进程：句柄还在、线程还在泵消息、界面仍显示"监听中"，但从此一个按键都收不到。
        ///
        /// 而"前台不是 PowerPoint"那条短路路径极短、几乎不触发 JIT，所以那些按键一直正常——
        /// 这正是「别的程序的键能收到、PowerPoint 的键收不到」这个诡异不对称的来源，
        /// 也是「本机重启后第一次按键就失效」的来源。
        ///
        /// PrepareMethod 只编译、不执行，放在启动期是安全的。
        /// </summary>
        private static void PrepareHotPath()
        {
            if (_hotPathPrepared) return;
            _hotPathPrepared = true;

            Type[] types = new Type[]
            {
                typeof(KeyboardHookService),
                typeof(ForegroundWatcher),
                typeof(NativeMethods),
                typeof(LogService),
                typeof(ShortcutDispatcher),
                typeof(PPTShortcutMaster.Core.Shortcuts.ShortcutMatcher),
                typeof(KeyEventInfo),
                typeof(KeyChord),
                typeof(KeyNames),
            };

            int ok = 0, skipped = 0;
            Stopwatch sw = Stopwatch.StartNew();
            foreach (Type t in types)
            {
                MethodInfo[] mis;
                try
                {
                    mis = t.GetMethods(BindingFlags.Public | BindingFlags.NonPublic |
                                       BindingFlags.Static | BindingFlags.Instance | BindingFlags.DeclaredOnly);
                }
                catch { continue; }
                foreach (MethodInfo mi in mis)
                {
                    if (mi.IsAbstract || mi.ContainsGenericParameters) { skipped++; continue; }
                    try { RuntimeHelpers.PrepareMethod(mi.MethodHandle); ok++; }
                    catch { skipped++; }   // 个别方法无法预编译，跳过不影响其余
                }
            }
            sw.Stop();
            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "回调热路径预编译完成：{0} 个方法，耗时 {1}ms（跳过 {2} 个）。" +
                "目的是避免第一次按键时现场 JIT 超过 LowLevelHooksTimeout 而被系统静默摘钩。",
                ok, sw.ElapsedMilliseconds, skipped));
        }

        /// <summary>
        /// WH_GETMESSAGE 回调：跑在 PowerPoint 自己的 UI 线程上，看它取走的每一条消息。
        /// 只在 PM_REMOVE（消息即将被派发）时处理，命中就把消息改写成 WM_NULL 让它消失。
        /// </summary>
        private IntPtr MessageHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0 && lParam != IntPtr.Zero && wParam.ToInt32() == NativeMethods.PM_REMOVE)
            {
                Interlocked.Increment(ref RawCallbackCount);
                _callbackWatch.Restart();
                try
                {
                    NativeMethods.MSG msg = (NativeMethods.MSG)
                        Marshal.PtrToStructure(lParam, typeof(NativeMethods.MSG));
                    int m = (int)msg.message;
                    if (m == NativeMethods.WM_KEYDOWN || m == NativeMethods.WM_SYSKEYDOWN ||
                        m == NativeMethods.WM_KEYUP || m == NativeMethods.WM_SYSKEYUP)
                    {
                        if (HandleUiKey(m, (int)msg.wParam.ToInt64()))
                        {
                            msg.message = NativeMethods.WM_NULL;
                            msg.wParam = IntPtr.Zero;
                            msg.lParam = IntPtr.Zero;
                            Marshal.StructureToPtr(msg, lParam, false);
                        }
                    }
                }
                catch (Exception ex)
                {
                    LogService.Instance.Error(LogSource, "消息钩子回调异常（已放行按键）", ex);
                }
                finally
                {
                    _callbackWatch.Stop();
                    long ms = _callbackWatch.ElapsedMilliseconds;
                    int msInt = ms > int.MaxValue ? int.MaxValue : (int)ms;
                    if (msInt > MaxCallbackMs) MaxCallbackMs = msInt;
                    if (ms > SlowCallbackThresholdMs) SlowCallbackCount++;
                }
            }
            return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
        }

        /// <summary>处理一条键盘消息，返回 true 表示要吞掉它。</summary>
        private bool HandleUiKey(int message, int vk)
        {
            bool isDown = message == NativeMethods.WM_KEYDOWN || message == NativeMethods.WM_SYSKEYDOWN;
            bool isUp = message == NativeMethods.WM_KEYUP || message == NativeMethods.WM_SYSKEYUP;
            if (vk < 0 || vk > 255) vk = 0;
            _lastKeyTick = Environment.TickCount;
            _lastPumpTick = Environment.TickCount;

            if (isUp)
            {
                if (vk != 0 && ShouldConsumePendingUp(_swallowKeyUpAt[vk], Environment.TickCount, PendingUpWindowMs))
                {
                    _swallowKeyUpAt[vk] = 0;
                    return true;
                }
                if (vk != 0) _swallowKeyUpAt[vk] = 0;
                return false;
            }
            if (!isDown) return false;

            KeyDownCount++;
            if (KeyNames.IsModifierVk(vk)) { ModifierDownCount++; return false; }

            Func<KeyEventInfo, HookDecision> processor = Processor;
            if (processor == null) return false;

            KeyEventInfo info = new KeyEventInfo();
            info.IsDown = true;
            info.VirtualKey = vk;
            info.IsInjected = false;   // 消息钩子看不到注入标记；宿主收到的就是宿主该处理的
            info.IsSystemKey = message == NativeMethods.WM_SYSKEYDOWN;
            info.Modifiers = ReadModifiers();

            if (TreatCtrlAltAsAltGr &&
                (info.Modifiers & KeyModifiers.Control) == KeyModifiers.Control &&
                (info.Modifiers & KeyModifiers.Alt) == KeyModifiers.Alt)
                return false;

            HookDecision decision = processor(info);
            if (!decision.Swallow) return false;

            SwallowedCount++;
            _swallowKeyUpAt[vk] = Environment.TickCount;
            if (SwallowAltKeyUp && (info.Modifiers & KeyModifiers.Alt) == KeyModifiers.Alt)
                _swallowKeyUpAt[VK_MENU] = Environment.TickCount;
            return true;
        }

        private void ThreadMain()
        {
            _threadId = NativeMethods.GetCurrentThreadId();
            try
            {
                // 先强制建出本线程的消息队列，再装钩子。
                // 托管线程刚 Start 时还没有消息队列（队列是懒创建的），而 LL 钩子的回调
                // 正是靠往安装线程的队列投递消息来驱动的。队列还没建就装钩子，可能出现
                // 「SetWindowsHookEx 返回了有效句柄、线程后来也在泵消息，但回调一次都不来」——
                // 本机实测过这种状态：句柄非空、探针有应答、PowerPoint 在前台，
                // 却连别的进程注入的键都收不到（同一个键另一个进程的钩子能收到）。
                NativeMethods.MSG peek;
                NativeMethods.PeekMessage(out peek, IntPtr.Zero, 0, 0, NativeMethods.PM_NOREMOVE);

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

                // 哨兵钩子：**在主钩子之后**安装，因此它在链路里排在前面、先被调用。
                // 它必须永远快，否则自己也会成为被摘除的那个，判据就失去意义。
                _sentinelProc = SentinelCallback;
                _sentinel = NativeMethods.SetWindowsHookEx(
                    NativeMethods.WH_KEYBOARD_LL, _sentinelProc, module, 0);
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
                    _lastPumpTick = Environment.TickCount;
                    if (_stopRequested) break;

                    // 存活探针：UI 线程定期 PostThreadMessage 一条 WM_NULL，收到就把序号记下来。
                    // 见 ProbeLiveness()——这是唯一能在「没人按键」时区分「钩子线程正常」和
                    // 「钩子线程卡死」的办法（后者会让所有按键石沉大海，而 IsRunning 依然为真）。
                    if (msg.message == NativeMethods.WM_NULL && msg.hwnd == IntPtr.Zero &&
                        msg.wParam.ToInt32() == ProbeTag)
                    {
                        _probeHandledSeq = _probeSentSeq;
                        continue;
                    }

                    TranslateMessage(ref msg);
                    DispatchMessage(ref msg);
                }
            }
            finally
            {
                UnhookCore();
            }
        }

        private const int ProbeTag = 0x50534D50;     // 'PSMP'

        /// <summary>
        /// 钩子线程是否还在泵消息。
        ///
        /// 为什么需要：Windows 在 LL 钩子回调超过 LowLevelHooksTimeout 后会**静默摘除**钩子，
        /// 不通知进程；钩子线程卡死时同样不会有任何回调。两种情况下 <see cref="IsRunning"/>
        /// （只检查句柄非空）仍然返回 true，而「按键统计」也不再增长——于是从日志上
        /// 完全看不出监听已经死了。已有的看门狗只在「慢回调增长」时重建，
        /// 而线程彻底卡死时连慢回调都不会再增长，正好漏掉最严重的那种情况。
        ///
        /// 用法（由 UI 线程的看门狗定时调用）：本次调用投递一个探针，下次调用检查上一次
        /// 是否被处理。返回 false 表示钩子线程超过 <see cref="ProbeTimeoutMs"/> 没有泵过消息。
        /// </summary>
        public bool ProbeLiveness()
        {
            if (_hook == IntPtr.Zero || _threadId == 0) return false;

            // UI 线程消息钩子模式：宿主线程本来就在泵消息，且这种钩子不受
            // LowLevelHooksTimeout 约束、不会被静默摘除，无需探针与自检。
            if (_uiThreadMode) return true;

            // 哨兵在响而主钩子不响：线程是好的，被摘掉的是主钩子本身。
            // 这是以前完全看不见的一种失效——句柄非空、探针有回应，唯独没有按键。
            if (MainHookLooksRemoved) return false;

            int sent = _probeSentSeq;
            if (sent != 0 && _probeHandledSeq != sent &&
                unchecked(Environment.TickCount - _probeSentTick) > ProbeTimeoutMs)
            {
                return false;       // 上一个探针没有被处理：线程卡死
            }

            _probeSentSeq = sent + 1;
            _probeSentTick = Environment.TickCount;
            try
            {
                NativeMethods.PostThreadMessage(_threadId, NativeMethods.WM_NULL,
                    (IntPtr)ProbeTag, IntPtr.Zero);
            }
            catch { }
            return true;
        }

        /// <summary>探针未响应的判定阈值（毫秒）。</summary>
        public const int ProbeTimeoutMs = 8000;

        /// <summary>钩子线程最后一次泵消息的时刻（TickCount）。0 = 从未。</summary>
        public int LastPumpTick { get { return _lastPumpTick; } }

        /// <summary>距今多少毫秒没有处理探针。用于诊断输出。</summary>
        public int ProbeAgeMs
        {
            get
            {
                if (_probeSentSeq == 0) return -1;
                return unchecked(Environment.TickCount - _probeSentTick);
            }
        }

        public void Stop()
        {
            if (_disposed) return;
            _stopRequested = true;

            // UI 线程消息钩子模式：没有自己的线程要停，摘掉钩子即可。
            if (_uiThreadMode)
            {
                UnhookCore();
                _uiThreadMode = false;
                _threadId = 0;
                LogService.Instance.Info(LogSource, "键盘消息钩子已释放。");
                return;
            }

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
            IntPtr s = _sentinel;
            _sentinel = IntPtr.Zero;
            if (s != IntPtr.Zero)
            {
                try { NativeMethods.UnhookWindowsHookEx(s); } catch { }
            }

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
            for (int i = 0; i < _swallowKeyUpAt.Length; i++) _swallowKeyUpAt[i] = 0;
            return Start(out error);
        }

        // ------------------------------------------------------------------

        /// <summary>
        /// 哨兵回调：一次自增 + 放行，没有别的动作。它在主钩子之后安装，所以在链路里排在
        /// 前面——即使主钩子已被系统摘除，它仍然会响。正因为如此它自己几乎不可能超时，
        /// 才能当「这台机器现在到底有没有按键进到本进程」的参照物。
        /// </summary>
        private IntPtr SentinelCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0)
            {
                try
                {
                    int message = wParam.ToInt32();
                    if (message == NativeMethods.WM_KEYDOWN || message == NativeMethods.WM_SYSKEYDOWN)
                    {
                        NativeMethods.KBDLLHOOKSTRUCT data = (NativeMethods.KBDLLHOOKSTRUCT)
                            Marshal.PtrToStructure(lParam, typeof(NativeMethods.KBDLLHOOKSTRUCT));
                        // 自检键必须**跳过**：主钩子那边是单独计数的（不进 KeyDownCount），
                        // 哨兵要是把它算进来，几次自检之后哨兵就凭空领先，
                        // MainHookLooksRemoved 会误报「主钩子单独掉线」并触发无谓的重挂。
                        if ((int)data.vkCode != SelfTestVk)
                            Interlocked.Increment(ref SentinelKeyDownCount);
                    }
                }
                catch { /* 哨兵绝不因为自己的问题影响键盘 */ }
            }
            return NativeMethods.CallNextHookEx(_sentinel, nCode, wParam, lParam);
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            IntPtr hook = _hook;
            if (hook == IntPtr.Zero)
                return NativeMethods.CallNextHookEx(IntPtr.Zero, nCode, wParam, lParam);

            if (nCode >= 0)
            {
                Interlocked.Increment(ref RawCallbackCount);
                // 计时必须覆盖**整个回调**：封送、前台判定、匹配、日志、以及首次 JIT 全在内。
                // 原来只量 processor(info)，所以现场"最大回调耗时 5ms"看着很健康，
                // 而真正超时的那一段根本没被计入。
                _callbackWatch.Restart();
                try
                {
                    return ProcessKey(nCode, wParam, lParam);
                }
                catch (Exception ex)
                {
                    // 异常绝不能穿出钩子回调，否则会拖垮整个系统的键盘输入
                    LogService.Instance.Error(LogSource, "钩子回调异常（已放行按键）", ex);
                }
                finally
                {
                    _callbackWatch.Stop();
                    long ms = _callbackWatch.ElapsedMilliseconds;
                    int msInt = ms > int.MaxValue ? int.MaxValue : (int)ms;
                    if (msInt > MaxCallbackMs) MaxCallbackMs = msInt;
                    if (ms > SlowCallbackThresholdMs)
                    {
                        SlowCallbackCount++;
                        LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                            "整个钩子回调耗时 {0}ms（阈值 {1}ms，系统摘钩阈值约 300ms）。累计慢回调 {2} 次。",
                            ms, SlowCallbackThresholdMs, SlowCallbackCount));
                    }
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

            // 自检键：只记一次数就放行，不进匹配器、不算用户按键、也不刷新"最后一次按键"，
            // 否则自检会把静默计时器一直清零，从此再也不自检。
            if (vk == SelfTestVk)
            {
                // 只数按下：一次自检发的是「按下+抬起」两条，都数会让"发 1 收 2"这种
                // 对不上的数字出现在诊断里，排障时又要多解释一轮。
                if (isDown) Interlocked.Increment(ref SelfTestReceivedCount);
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

            // 记下"最近一次收到真实按键"的时刻：这是判断钩子还活不活的最硬依据，
            // 因为 IsRunning 只看句柄、存活探针只看线程，两者都看不见"钩子被摘了"。
            _lastKeyTick = Environment.TickCount;

            // 先处理配对吞掉的 key-up，即使前台已经切走也要收尾，避免键盘状态错乱
            if (isUp)
            {
                if (vk != 0 && ShouldConsumePendingUp(_swallowKeyUpAt[vk], Environment.TickCount, PendingUpWindowMs))
                {
                    _swallowKeyUpAt[vk] = 0;
                    return new IntPtr(1);
                }
                // 挂起已过期：说明这次抬起和当初那次按下不是同一笔交易（中间丢了事件，
                // 或者用户按的是另一次毫不相干的 Alt）。此时必须把抬起**放行**，
                // 否则应用会永远认为这个键还按着。
                if (vk != 0) _swallowKeyUpAt[vk] = 0;
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

            if (!isDown)
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);

            KeyDownCount++;

            // 修饰键自身不参与匹配，直接放行
            if (KeyNames.IsModifierVk(vk))
            {
                ModifierDownCount++;
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

            bool injected = (data.flags & (NativeMethods.LLKHF_INJECTED | NativeMethods.LLKHF_LOWER_IL_INJECTED)) != 0;
            if (injected && IgnoreInjectedKeys)
            {
                // 中文字幕级细节：输入法上屏、远程桌面、触摸键盘、Snipaste 之类的工具产生的
                // 按键都带注入标记（IME 上屏用的是 VK_PACKET=0xA4）。以前这条路径
                // **一条日志都不写**，于是"按了没反应 + 日志什么都没有"完全无法归因。
                InjectedDownCount++;
                if (!_loggedInjectedOnce)
                {
                    _loggedInjectedOnce = true;
                    string note = string.Format(CultureInfo.InvariantCulture,
                        "收到带「注入」标记的按键（vk={0}）并已忽略（ignoreInjectedKeys=true）。" +
                        "若你用了改键工具/远程桌面/输入辅助软件，请在设置里关掉该项。", vk);
                    LogService.Instance.Info(LogSource, note);
                    // 同时把这句话送到功能区「最近判定」上：否则界面一直显示"尚未收到按键"，
                    // 用户无法区分"钩子没收到"和"收到了但被注入过滤丢掉"。
                    Action<string> h = NoticeRaised;
                    if (h != null) { try { h(note); } catch { } }
                }
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

            Func<KeyEventInfo, HookDecision> processor = Processor;
            if (processor == null)
            {
                if (!_loggedNoProcessorOnce)
                {
                    _loggedNoProcessorOnce = true;
                    LogService.Instance.Warning(LogSource, "钩子收到了按键但没有处理器（引擎未启动或已停止），按键原样放行。");
                }
                return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
            }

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

            // 计时挪到了 HookCallback 入口：这里只量 processor 会把「前台判定 + 结构封送 +
            // 首次 JIT」全部漏掉，于是现场看到"最大回调耗时 5ms"却仍然被系统摘钩。
            HookDecision decision = processor(info);

            if (decision.Swallow)
            {
                SwallowedCount++;
                _swallowKeyUpAt[vk] = Environment.TickCount;

                // 含 Alt 的组合：以前这里会把 Alt 的 key-up 也吞掉，为的是不让 PowerPoint
                // 在 Alt 抬起时弹出 KeyTip 字母提示。**这是个严重的取舍错误**：
                // Alt 的 key-down 是正常放行的，只吞 key-up 意味着
                //   PowerPoint 和资源管理器都永远收不到这次 Alt 的释放 → 它们认为 Alt 还按着。
                // 后果正是用户报的现象：随后 Alt+Tab 时切换器（explorer 的
                // MultitaskingViewFrame / ForegroundStaging）卡在屏幕上占住前台，
                // 于是「第一次成功之后快捷键再也不生效，切回 PowerPoint 也一直提示不是前台窗口」。
                // 代价换来的是偶尔闪一下 KeyTip，且它自己会消失。所以默认关掉，
                // 只在确实被 KeyTip 打扰时才在 settings.json 里打开（此时挂起会按时过期，
                // 不会再污染后续无关的 Alt 按键）。
                if (SwallowAltKeyUp && (info.Modifiers & KeyModifiers.Alt) == KeyModifiers.Alt)
                {
                    _swallowKeyUpAt[VK_MENU] = Environment.TickCount;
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
