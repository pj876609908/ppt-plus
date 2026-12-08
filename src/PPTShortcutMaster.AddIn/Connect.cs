using System;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using PPTShortcutMaster.AddIn.Interop;
using PPTShortcutMaster.AddIn.Keyboard;
using PPTShortcutMaster.AddIn.Ribbon;
using PPTShortcutMaster.AddIn.UI;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Office;

namespace PPTShortcutMaster.AddIn
{
    /// <summary>
    /// PowerPoint COM 加载项入口。
    ///
    /// 形态说明：规划里写的是「VSTO / COM 加载项」。本机没有 Visual Studio，
    /// 而 VSTO 项目必须依赖 VS 提供的 Microsoft.VisualStudio.Tools.Office.targets
    /// 才能生成 .vsto / .dll.manifest 部署清单，因此这里采用手写 COM 加载项：
    /// 自己声明 IDTExtensibility2 / IRibbonExtensibility 接口，
    /// 通过 HKCU\Software\Classes\CLSID + Office\PowerPoint\Addins 注册即可加载，
    /// 不需要 VSTO Runtime，也不需要任何 PIA。
    ///
    /// ClassInterface 用 AutoDual 是必需的：功能区回调（OnSettingsClick 等）
    /// 是自定义 public 方法，PowerPoint 通过 IDispatch 按名字查找它们；
    /// 若用 ClassInterfaceType.None，这些方法对 IDispatch 不可见，回调会静默失效。
    /// </summary>
    [ComVisible(true)]
    [Guid(Connect.ClassGuid)]
    [ProgId(Connect.ProgId)]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        public const string ProgId = "PPTShortcutMaster.Connect";
        public const string ClassGuid = "7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31";
        private const string LogSource = "AddIn";

        static Connect()
        {
            // 必须最先执行：装好依赖程序集解析器，之后才能安全引用 Core / Office 类型
            Bootstrap.Initialize();
        }

        private object _application;
        private ApplicationCore _core;
        private PowerPointSession _session;
        private ShortcutDispatcher _dispatcher;
        private IRibbonUI _ribbon;
        private MainWindow _window;
        private bool _started;
        private bool _tornDown;

        /// <summary>
        /// Office 用什么方式连上本加载项（<c>ext_cm_Startup</c> / <c>ext_cm_AfterStartup</c> …）。
        /// 出现在加载报告里，因为「选项卡在但快捷键全废」这种半加载状态只能靠这个字段区分。
        /// </summary>
        private volatile string _connectMode;
        private ext_ConnectMode? _connectModeValue;
        private string _initTrigger;
        private readonly object _initLock = new object();

        /// <summary>
        /// 本进程内创建过多少个 Connect 实例。**正常答案永远是 1。**
        ///
        /// 之所以要数：每个实例都会建自己的 ShortcutDispatcher 和自己的键盘钩子，而
        /// ForegroundWatcher 的闸门计数是**静态**的、按键计数是**实例**的。现场日志里出现过
        /// 「闸门：设置窗口 10 次」配「keydown 0」这种自相矛盾的组合——一次回调不可能只加
        /// 其中一个。也就是说同进程里存在第二个钩子，而诊断面板显示的是没收到按键的那个。
        /// 没有这条计数，那种情况在日志里完全看不出来。
        /// </summary>
        private static int _instanceCount;

        /// <summary>本进程内已完成初始化的实例数（同样应该是 0 或 1）。</summary>
        private static int _initializedCount;

        /// <summary>
        /// 显式实例构造函数：既是为了留一条「CCW 已经握着可用对象」的日志
        /// （静态构造函数跑过只说明 CLR 开始创建类型，两者之间断掉就是 COM 激活本身的问题），
        /// 也是为了数实例——理由见 <see cref="_instanceCount"/>。
        /// </summary>
        public Connect()
        {
            int n = System.Threading.Interlocked.Increment(ref _instanceCount);
            try
            {
                LogService.Instance.Info(LogSource,
                    "Connect 实例已创建（COM 激活成功，等待 Office 回调）。本进程第 " +
                    n.ToString(CultureInfo.InvariantCulture) + " 个" +
                    (n > 1 ? " —— **异常**：同进程出现多个加载项实例，每个都会装一份键盘钩子，" +
                            "诊断面板可能显示的是没有收到按键的那一个。" : ""));
            }
            catch { }
        }

        // ---------------- IDTExtensibility2 ----------------

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            // 整个方法体包在 try/catch 里：这里抛出的异常会传回 Office，
            // 而 Office 的处理方式是**静默**把加载项标为不可用，不留任何痕迹。
            try
            {
                _application = Application;
                _connectMode = ConnectMode.ToString();
                _connectModeValue = ConnectMode;
                LogService.Instance.Info(LogSource, "OnConnection, mode=" + ConnectMode);

                // ★ 关键：只有「启动期连接」才会有随后的 OnStartupComplete 回调。
                // Office 在 PowerPoint 已经跑起来之后才连接加载项时（ext_cm_AfterStartup，
                // 常见于：加载项曾被 Resiliency 禁用后又被手动启用、装 MSI 时 PowerPoint 正开着、
                // 通过 COM 加载项对话框临时加载），**永远不会再调 OnStartupComplete**。
                //
                // 以前 Initialize() 只挂在 OnStartupComplete 上，于是那种情况下：
                //   OnConnection 跑 → GetCustomUI 跑 → 功能区选项卡正常出现
                //   但命令库、键盘钩子、调度器一个都没启动
                // 现象是「插件看着装好了，快捷键一个都不响应」，而日志里连一条错误都没有。
                // 2026-12-07 在另一台机器上实测踩到，日志见 IMPLEMENTATION_NOTES §6.4。
                // 所以这里对非启动期连接直接初始化；启动期仍等 OnStartupComplete
                // （那时 Application 对象模型还没就绪，提前调 COM 反而不稳）。
                if (NeedsSelfInitialize(ConnectMode))
                    EnsureInitialized("OnConnection/" + ConnectMode);
            }
            catch (Exception ex)
            {
                try { LogService.Instance.Error(LogSource, "OnConnection 失败", ex); } catch { }
            }
        }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                LogService.Instance.Info(LogSource, "OnStartupComplete，开始初始化。");
                EnsureInitialized("OnStartupComplete");
            }
            catch (Exception ex)
            {
                // Office 会把加载期抛异常的加载项标记为「已禁用」，因此必须吞掉并记录
                LogService.Instance.Error(LogSource, "初始化失败，插件将处于未启用状态", ex);
                SafeMessageBox("PPT Shortcut Master 初始化失败：\r\n" + ex.Message +
                               "\r\n\r\n详细日志见 " + AppPaths.LogsDir);
            }
        }

        /// <summary>
        /// Office 用这个方式连上加载项时，**之后不会再回调 OnStartupComplete**，
        /// 所以必须自己在 OnConnection 里把初始化做掉。
        ///
        /// 只有 <c>ext_cm_Startup</c>（随 PowerPoint 启动而加载）才有 OnStartupComplete。
        /// 其余四种都会出现"半加载"：功能区建得出来、选项卡看得见，但命令库、键盘钩子、
        /// 调度器全都没起来，且日志里一条错误都没有。
        /// 单独抽成纯函数是为了能被单元测试锁死——这条判据写错，代价是"换台电脑就失效"。
        /// </summary>
        internal static bool NeedsSelfInitialize(ext_ConnectMode mode)
        {
            return mode != ext_ConnectMode.ext_cm_Startup;
        }

        /// <summary>
        /// 幂等地完成初始化，并记下是谁触发的。
        ///
        /// 除了两条生命周期回调，功能区的所有入口按钮也会调它：那既是**自愈路径**
        /// （万一所有自动触发都没命中，用户点一下「加载状态」就能把引擎拉起来），
        /// 也让日志能回答「到底是什么把初始化跑起来的」。
        /// </summary>
        private void EnsureInitialized(string trigger)
        {
            if (_started) return;       // 快路径：绝大多数调用在这里就返回，不必抢锁
            lock (_initLock)
            {
                if (_started) return;

                if (_tornDown)
                {
                    LogService.Instance.Warning(LogSource,
                        "已卸载，忽略迟到的一次初始化（触发点：" + trigger + "）。");
                    return;
                }
                if (_application == null)
                {
                    // OnConnection 还没跑（Office 只问了 GetCustomUI）。不硬来：
                    // 此时没有任何 Application 引用可用，初始化只会留下一条难懂的异常。
                    LogService.Instance.Warning(LogSource,
                        "还没有收到 Application 引用，推迟初始化（触发点：" + trigger +
                        "）。等 Office 回调 OnConnection 后会自动继续。");
                    return;
                }

                _initTrigger = trigger;
                int already = System.Threading.Interlocked.Increment(ref _initializedCount);
                LogService.Instance.Info(LogSource, "初始化开始，触发点：" + trigger +
                    "，connect mode=" + (_connectMode ?? "未知") +
                    "，本进程第 " + already.ToString(CultureInfo.InvariantCulture) + " 次初始化" +
                    (already > 1 ? " —— **异常**：会有第二份键盘钩子。" : ""));
                Initialize();
            }
        }

        public void OnBeginShutdown(ref Array custom)
        {
            LogService.Instance.Info(LogSource, "OnBeginShutdown。");
            Teardown("OnBeginShutdown");
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            LogService.Instance.Info(LogSource, "OnDisconnection, mode=" + RemoveMode);
            Teardown("OnDisconnection");
        }

        public void OnAddInsUpdate(ref Array custom)
        {
            try
            {
                LogService.Instance.Debug(LogSource, "OnAddInsUpdate。");

                // 只有「Office 不会再调 OnStartupComplete」的连接方式才在这里初始化。
                // 实测顺序是 OnConnection → **OnAddInsUpdate** → OnStartupComplete：
                // 若在启动期就从这里抢跑初始化，等于在 PowerPoint 说自己"还没就绪"的时候
                // 就去建 COM 会话和键盘钩子，一旦抛异常还会顺着这个回调传到 Office，
                // 换来一次静默禁用。启动期老老实实等 OnStartupComplete。
                if (_connectModeValue.HasValue && NeedsSelfInitialize(_connectModeValue.Value))
                    EnsureInitialized("OnAddInsUpdate");
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "OnAddInsUpdate 失败", ex);
            }
        }

        // ---------------- 初始化 / 卸载 ----------------

        private void Initialize()
        {
            if (_started) return;

            AppDomain.CurrentDomain.ProcessExit += OnProcessExit;
            AppDomain.CurrentDomain.DomainUnload += OnProcessExit;

            _session = new PowerPointSession(_application);
            _core = new ApplicationCore();
            _core.ConfigurationChanged += delegate
            {
                if (_dispatcher != null) _dispatcher.ApplySettings();
                InvalidateRibbon();
            };
            _core.Load();

            _dispatcher = new ShortcutDispatcher(_core, _session);
            // StateChanged 现在也可能从**键盘钩子线程**触发（每次按键判定变化时，
            // 用于刷新功能区的「最近判定」标签）。IRibbonUI.Invalidate 是 COM 调用，
            // 跨线程直调会失败或行为未定义，因此统一投递回 PowerPoint UI 线程。
            _dispatcher.StateChanged += delegate
            {
                // 这里绝不允许直接调 InvalidateRibbon()。StateChanged 会由**键盘钩子线程**触发，
                // 而 IRibbonUI.Invalidate 是跨线程 COM 调用，会等 PowerPoint 的 UI 线程来服务。
                // 一旦它等超过 LowLevelHooksTimeout（约 300ms），Windows 会**静默摘掉整个钩子**：
                // 句柄还在、线程还在泵消息、界面上仍显示"监听中"，但从此一个按键都收不到。
                // 原来的兜底分支正是这么写的，现在改成「没有 UI 调度器就跳过这次刷新」——
                // 标签晚一点刷新只是难看，摘掉钩子是功能全废。
                ShortcutDispatcher d = _dispatcher;
                if (d != null && d.Ui.IsCreated) d.Ui.Post(delegate { InvalidateRibbon(); });
                else
                    LogService.Instance.Debug(LogSource,
                        "UI 调度器还没就绪，跳过一次功能区刷新（不从钩子线程直调 COM）。");
            };

            // 命令库与执行器覆盖度自检（命令库和执行器分开维护，容易漂移）
            System.Collections.Generic.List<string> missing = _dispatcher.Executor.FindUnhandledCommandIds();
            if (missing.Count > 0)
            {
                LogService.Instance.Warning(LogSource,
                    "有 " + missing.Count + " 个命令缺少实现或 idMso：" + string.Join(", ", missing.ToArray()));
            }

            string error;
            if (!_dispatcher.Start(out error))
            {
                LogService.Instance.Error(LogSource, "快捷键引擎启动失败：" + error);
                SafeMessageBox("PPT Shortcut Master：键盘钩子启动失败。\r\n" + error +
                               "\r\n\r\n插件界面仍可使用，但快捷键不会生效。");
            }

            _started = true;

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "初始化完成。PowerPoint {0}（build {1}），进程 {2}，{3}",
                _session.GetVersion(), _session.GetBuild(),
                ForegroundWatcher.OwnProcessId, _core.GetStatusSummary()));

            ShowStartupNoticeOnce();
        }

        /// <summary>
        /// 首次成功加载时在 PowerPoint 里弹一次确认提示。
        ///
        /// 存在的理由：加载失败时 Office 是完全静默的（不报错、不弹窗，只改 LoadBehavior），
        /// 用户看到的现象——"功能区没有那个选项卡"——与"根本没加载"无法区分。
        /// 一个主动的成功提示把二义性消掉：看到它 = 确实加载成功；没看到 = 没走到这里。
        ///
        /// 只弹一次（由 settings.json 的 startupNoticeShown 记住），
        /// 之后可在功能区「加载状态」按钮里随时重新查看同样的信息。
        /// </summary>
        private void ShowStartupNoticeOnce()
        {
            try
            {
                AppSettings settings = _core != null ? _core.Settings : null;
                if (settings == null || !settings.ShowStartupNotice || settings.StartupNoticeShown) return;

                // 先记账，再投递弹窗。
                //
                // 不能在 OnStartupComplete 里直接弹模态框：PowerPoint 要等这个回调返回
                // 才会去构建功能区，于是 GetCustomUI 迟迟不被调用，提示框里写着
                // "选项卡已出现"而屏幕上其实还没有——实测正是如此。
                // 改成投递到 UI 线程后，回调立刻返回，功能区先建好，提示框随后由消息泵弹出。
                settings.StartupNoticeShown = true;
                _core.Store.SaveSettings(settings);

                if (_dispatcher != null && _dispatcher.Ui.IsCreated)
                {
                    _dispatcher.Ui.Post(delegate
                    {
                        SafeMessageBox(BuildLoadReport(), MessageBoxImage.Information);
                    });
                }
                else
                {
                    // 调度器没就绪时退回直接弹，宁可阻塞也不能让用户什么都看不到
                    SafeMessageBox(BuildLoadReport(), MessageBoxImage.Information);
                }

                LogService.Instance.Info(LogSource, "已安排首次加载确认提示。");
            }
            catch (Exception ex)
            {
                // 提示失败绝不能影响插件本体
                LogService.Instance.Warning(LogSource, "显示加载确认提示失败：" + ex.Message);
            }
        }

        /// <summary>
        /// 一份人类可读的"插件当前是否正常工作"报告。
        /// 首次加载提示、功能区「加载状态」按钮、诊断日志共用同一份内容，
        /// 避免出现几个口径不一致的状态描述。
        /// </summary>
        /// <summary>
        /// 同进程实例计数。出现在加载报告与诊断信息里，用来把「闸门计数与按键计数对不上」
        /// 这类现象直接归因：正常永远是一行「1 / 1」。
        /// </summary>
        internal static string DescribeInstances()
        {
            int created = System.Threading.Volatile.Read(ref _instanceCount);
            int inited = System.Threading.Volatile.Read(ref _initializedCount);
            return "实例：本进程创建 " + created.ToString(CultureInfo.InvariantCulture) +
                   " 个、完成初始化 " + inited.ToString(CultureInfo.InvariantCulture) + " 个" +
                   (created > 1 || inited > 1
                       ? " —— **异常**，会有多份键盘钩子"
                       : "（正常应为 1 / 1）");
        }

        private string BuildLoadReport()
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            sb.AppendLine("PPT Shortcut Master 加载成功");
            sb.AppendLine();
            sb.AppendLine("插件版本：" + PluginVersion);
            sb.AppendLine("PowerPoint：" + (_session != null
                ? _session.GetVersion() + "（build " + _session.GetBuild() + "）"
                : "未连接"));
            sb.AppendLine("连接方式：" + (_connectMode ?? "Office 还没回调 OnConnection") +
                "（ext_cm_Startup = 启动期加载；ext_cm_AfterStartup = PowerPoint 起来之后才加载，" +
                "**这种模式 Office 不会再调 OnStartupComplete**）");
            sb.AppendLine(DescribeInstances());
            // 这一行是专门用来暴露"半加载"的：选项卡建出来了、但命令库/钩子/调度器都没起来，
            // 现象与"根本没装好"完全一样，而日志里一条错误都不会有。
            sb.AppendLine(_started
                ? "初始化：已完成（触发点：" + (_initTrigger ?? "?") + "）"
                : "初始化：**尚未执行** —— 快捷键现在不会生效。点一下功能区任意按钮（含本按钮）即可自动拉起引擎；" +
                  "如果点了还没好，看日志里「推迟初始化」那一条。");
            // 如实说明功能区状态，不要在选项卡还没建出来时就断言它已经在那儿
            sb.AppendLine(_ribbon != null
                ? "功能区：「快捷键」选项卡已加载"
                : "功能区：尚未加载（PowerPoint 建好选项卡后才会出现；长时间不出现请看日志）");
            sb.AppendLine();
            if (_core != null) sb.AppendLine(_core.GetStatusSummary());
            if (_core != null && _core.LastMigration != null)
                sb.AppendLine("配置迁移：" + _core.LastMigration);
            sb.AppendLine();
            if (_dispatcher != null) sb.AppendLine(_dispatcher.GetDiagnostics());
            sb.AppendLine();
            sb.AppendLine("日志文件：" + LogService.CurrentFilePath);
            return sb.ToString();
        }

        /// <summary>插件版本号，用于状态栏与提示中区分"加载的是哪一次构建"。</summary>
        private static string PluginVersion
        {
            get
            {
                try
                {
                    Version v = typeof(Connect).Assembly.GetName().Version;
                    return v != null ? v.ToString() : "未知";
                }
                catch { return "未知"; }
            }
        }

        private void Teardown(string reason)
        {
            if (_tornDown) return;
            _tornDown = true;

            LogService.Instance.Info(LogSource, "开始卸载（" + reason + "）。");

            try { CloseWindow(); } catch { }

            // 先停钩子：保证不再有新的按键进来
            try { if (_dispatcher != null) _dispatcher.Dispose(); }
            catch (Exception ex) { LogService.Instance.Warning(LogSource, "释放调度器失败", ex); }
            _dispatcher = null;

            try
            {
                AppDomain.CurrentDomain.ProcessExit -= OnProcessExit;
                AppDomain.CurrentDomain.DomainUnload -= OnProcessExit;
            }
            catch { }

            _core = null;
            _session = null;
            _ribbon = null;
            _application = null;
            _started = false;

            LogService.Instance.Info(LogSource, "卸载完成。");
            // 只刷盘，不 Dispose：LogService 是进程级单例，
            // 用户在 PowerPoint 里禁用再启用加载项会新建 Connect 实例，
            // 若在此销毁日志线程，重新启用后的日志会全部静默丢失。
            LogService.Instance.FlushSync();
        }

        private void OnProcessExit(object sender, EventArgs e)
        {
            // 兜底：即使 PowerPoint 异常退出，也要尽量摘掉钩子（规划 §12.2）
            try { Teardown("ProcessExit"); } catch { }
        }

        // ---------------- IRibbonExtensibility ----------------

        public string GetCustomUI(string RibbonID)
        {
            try
            {
                // 入口就记一条：Office 是否走到"要功能区 XML"这一步，
                // 是判断 IDTExtensibility2 回调链有没有通的关键分水岭
                LogService.Instance.Info(LogSource, "GetCustomUI, RibbonID=" + RibbonID);
                string xml = RibbonController.GetCustomUI();
                LogService.Instance.Info(LogSource,
                    "GetCustomUI 返回 " + (xml != null ? xml.Length : 0) + " 字节功能区 XML。");
                return xml;
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "GetCustomUI 失败", ex);
                return string.Empty;
            }
        }

        public void OnRibbonLoad(object ribbonUI)
        {
            try
            {
                _ribbon = ribbonUI as IRibbonUI;
                LogService.Instance.Info(LogSource,
                    "功能区已加载，IRibbonUI " + (_ribbon != null ? "可用" : "不可用"));
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, "OnRibbonLoad 失败：" + ex.Message);
            }
        }

        /// <summary>
        /// 刷新功能区。IRibbonUI 的 DispId 需与 Office 类型库一致，
        /// 若调用失败只影响标签实时更新，不影响快捷键功能，因此降级为日志警告。
        /// </summary>
        private void InvalidateRibbon()
        {
            IRibbonUI ribbon = _ribbon;
            if (ribbon == null) return;
            try
            {
                ribbon.Invalidate();
            }
            catch (Exception ex)
            {
                LogService.Instance.Debug(LogSource, "Invalidate 失败（不影响功能）：" + ex.Message);
                _ribbon = null;   // 不再重复尝试
            }
        }

        // ---------------- 功能区回调 ----------------

        public bool GetPausePressed(object control)
        {
            try { return _core != null && _core.IsPaused; }
            catch { return false; }
        }

        public string GetStatusLabel(object control)
        {
            try
            {
                if (_core == null)
                {
                    // 这条分支就是"半加载"：选项卡在、引擎不在。把它写成可执行的指示，
                    // 而不是让人回去翻日志。
                    return "⚠ 未初始化（" + (_connectMode ?? "未连接") + "）— 点一下本选项卡的按钮即可修复";
                }
                string status = _core.IsPaused ? "已暂停" : "监听中";
                int enabled = 0, total = 0;
                if (_core.ActiveProfile != null)
                {
                    foreach (Core.Shortcuts.ShortcutBinding b in _core.ActiveProfile.Shortcuts)
                    {
                        if (b == null) continue;
                        total++;
                        if (b.Enabled) enabled++;
                    }
                }
                return string.Format(CultureInfo.InvariantCulture,
                    "v{0} | {1} | 方案 {2} | 启用 {3}/{4}", PluginVersion, status,
                    _core.ActiveProfile != null ? _core.ActiveProfile.Name : "-", enabled, total);
            }
            catch { return "状态不可用"; }
        }

        /// <summary>
        /// 功能区「最近判定」标签。
        ///
        /// 存在的理由：快捷键"没反应"时，原因可能是没收到按键、没匹配上、
        /// 或匹配上了但被上下文规则挡住（正在编辑文本 / 选中对象数量不够 /
        /// 命令未验证 / 快照过期）。这些信息原来只写在 Debug 级日志里，
        /// 而 Debug 默认关闭——用户按了半天什么都没发生，也什么都看不到。
        /// 现在按一次键，原因就直接显示在功能区上。
        /// </summary>
        public string GetLastKeyLabel(object control)
        {
            try
            {
                string text = _dispatcher != null ? _dispatcher.LastDecisionText : null;
                return string.IsNullOrEmpty(text) ? "最近判定：尚未收到按键" : "最近判定：" + text;
            }
            catch
            {
                return "最近判定：不可用";
            }
        }

        public void OnPauseToggle(object control, bool pressed)
        {
            try
            {
                EnsureReady("暂停/恢复");
                if (_core == null) return;
                _core.SetPaused(pressed);
                InvalidateRibbon();
            }
            catch (Exception ex) { LogService.Instance.Error(LogSource, "切换暂停状态失败", ex); }
        }

        /// <summary>
        /// 功能区按钮的统一前置。正常情况下生命周期回调早已完成初始化，
        /// 这里只是快路径返回；但在「Office 用非启动期方式连接、且 OnStartupComplete 永远不会来」
        /// 的场合，**点一下按钮就是自愈**——否则用户只会看到选项卡在、快捷键全废，
        /// 而且日志里一个错误都没有。
        /// </summary>
        private void EnsureReady(string what)
        {
            try { EnsureInitialized("功能区/" + what); }
            catch (Exception ex) { LogService.Instance.Error(LogSource, "功能区按钮触发初始化失败：" + what, ex); }
        }

        public void OnSettingsClick(object control)
        {
            try { EnsureReady("快捷键设置"); ShowWindow(MainWindowTab.Commands); }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "打开设置窗口失败", ex);
                SafeMessageBox("打开设置窗口失败：\r\n" + ex.Message);
            }
        }

        public void OnCheatsheetClick(object control)
        {
            try { EnsureReady("速查表"); ShowWindow(MainWindowTab.Cheatsheet); }
            catch (Exception ex) { LogService.Instance.Error(LogSource, "打开速查表失败", ex); }
        }

        /// <summary>
        /// 2.0 命令管理器入口：统一管理 Office 原生命令、第三方 QAT/COM 命令与用户自定义组合。
        /// </summary>
        public void OnCommandManagerClick(object control)
        {
            try { EnsureReady("命令管理器"); ShowWindow(MainWindowTab.External); }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "打开命令管理器失败", ex);
                SafeMessageBox("打开命令管理器失败：\r\n" + ex.Message);
            }
        }

        public void OnReloadClick(object control)
        {
            try
            {
                EnsureReady("重载配置");
                if (_core == null)
                {
                    SafeMessageBox("配置重载失败：插件仍未初始化（connect mode=" +
                                   (_connectMode ?? "未知") + "）。请重启 PowerPoint。");
                    return;
                }
                _core.Load();
                if (_dispatcher != null) _dispatcher.ApplySettings();
                InvalidateRibbon();
                LogService.Instance.Info(LogSource, "配置已重载。" + _core.GetStatusSummary());
                SafeMessageBox("配置已重新加载。\r\n\r\n" + _core.GetStatusSummary());
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "重载配置失败", ex);
                SafeMessageBox("重载配置失败：" + ex.Message);
            }
        }

        public void OnOpenConfigClick(object control)
        {
            try
            {
                AppPaths.EnsureDirectories();
                Process.Start(AppPaths.Root);
            }
            catch (Exception ex) { LogService.Instance.Warning(LogSource, "打开配置目录失败：" + ex.Message); }
        }

        public void OnDiagnosticsClick(object control)
        {
            try
            {
                EnsureReady("写入诊断日志");
                string diag = BuildDiagnostics();
                LogService.Instance.Info(LogSource, "诊断信息：\r\n" + diag);
                SafeMessageBox(diag);
            }
            catch (Exception ex) { LogService.Instance.Warning(LogSource, "生成诊断信息失败：" + ex.Message); }
        }

        /// <summary>
        /// 重新弹出首次加载时的那份确认报告。
        /// 首次提示只出现一次，用户之后想再确认"插件到底活着没有"就点这个。
        /// </summary>
        public void OnLoadStatusClick(object control)
        {
            try
            {
                EnsureReady("加载状态");
                string report = BuildLoadReport();
                LogService.Instance.Info(LogSource, "加载状态：\r\n" + report);
                SafeMessageBox(report);
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "生成加载状态失败", ex);
                SafeMessageBox("生成加载状态失败：\r\n" + ex.Message);
            }
        }

        private string BuildDiagnostics()
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            sb.AppendLine("PPT Shortcut Master 诊断信息");
            sb.AppendLine("插件版本：" + PluginVersion);
            sb.AppendLine("日志文件：" + LogService.CurrentFilePath);
            sb.AppendLine("插件目录：" + AssemblyResolver.BaseDirectory);
            sb.AppendLine("PowerPoint：" + (_session != null ? _session.GetVersion() + " (build " + _session.GetBuild() + ")" : "未连接"));
            sb.AppendLine("连接方式：" + (_connectMode ?? "Office 还没回调 OnConnection") +
                "；初始化：" + (_started ? "已完成（" + (_initTrigger ?? "?") + "）" : "**未执行**"));
            sb.AppendLine("进程 ID：" + ForegroundWatcher.OwnProcessId);
            sb.AppendLine(DescribeInstances());
            sb.AppendLine();
            if (_core != null) sb.AppendLine(_core.GetStatusSummary());
            if (_core != null)
            {
                sb.AppendLine("外部命令文件：" + _core.External.FilePath);
                if (_core.LastMigration != null) sb.AppendLine("配置迁移：" + _core.LastMigration);
            }
            sb.AppendLine();
            if (_dispatcher != null) sb.AppendLine(_dispatcher.GetDiagnostics());
            else sb.AppendLine("调度器未启动。");
            return sb.ToString();
        }

        // ---------------- 窗口 ----------------

        private void ShowWindow(MainWindowTab tab)
        {
            if (_core == null || _dispatcher == null)
            {
                SafeMessageBox("插件尚未完成初始化。");
                return;
            }

            if (_window == null || !_window.IsLoaded)
            {
                _window = new MainWindow(_core, _dispatcher);
                _window.Closed += delegate
                {
                    if (_window != null)
                    {
                        ForegroundWatcher.SetOwnUiWindow(IntPtr.Zero);
                        _window = null;
                    }
                };
                _window.SourceInitialized += delegate
                {
                    // 设置窗口也属于 POWERPNT 进程，必须登记，
                    // 否则在窗口里输入会触发自定义快捷键
                    System.Windows.Interop.WindowInteropHelper helper =
                        new System.Windows.Interop.WindowInteropHelper(_window);
                    ForegroundWatcher.SetOwnUiWindow(helper.Handle);
                };
                _window.Show();
            }
            else
            {
                if (_window.WindowState == WindowState.Minimized) _window.WindowState = WindowState.Normal;
                _window.Activate();
            }
            _window.SelectTab(tab);
        }

        private void CloseWindow()
        {
            try
            {
                if (_window != null)
                {
                    _window.Close();
                    _window = null;
                }
                ForegroundWatcher.SetOwnUiWindow(IntPtr.Zero);
            }
            catch { }
        }

        private static void SafeMessageBox(string text)
        {
            SafeMessageBox(text, MessageBoxImage.Information);
        }

        private static void SafeMessageBox(string text, MessageBoxImage icon)
        {
            try
            {
                System.Windows.MessageBox.Show(text, "PPT Shortcut Master",
                    MessageBoxButton.OK, icon);
            }
            catch
            {
                // 界面不可用时退回系统对话框
                try { System.Windows.Forms.MessageBox.Show(text, "PPT Shortcut Master"); } catch { }
            }
        }
    }
}
