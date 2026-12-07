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

        // ---------------- IDTExtensibility2 ----------------

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _application = Application;
            LogService.Instance.Info(LogSource, "OnConnection, mode=" + ConnectMode);
        }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                LogService.Instance.Info(LogSource, "OnStartupComplete，开始初始化。");
                Initialize();
            }
            catch (Exception ex)
            {
                // Office 会把加载期抛异常的加载项标记为「已禁用」，因此必须吞掉并记录
                LogService.Instance.Error(LogSource, "初始化失败，插件将处于未启用状态", ex);
                SafeMessageBox("PPT Shortcut Master 初始化失败：\r\n" + ex.Message +
                               "\r\n\r\n详细日志见 " + AppPaths.LogsDir);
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
            LogService.Instance.Debug(LogSource, "OnAddInsUpdate。");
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
            _dispatcher.StateChanged += delegate { InvalidateRibbon(); };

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
                return RibbonController.GetCustomUI();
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
                if (_core == null) return "未初始化";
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
                    "{0} | 方案 {1} | 启用 {2}/{3}", status, _core.ActiveProfile != null ? _core.ActiveProfile.Name : "-", enabled, total);
            }
            catch { return "状态不可用"; }
        }

        public void OnPauseToggle(object control, bool pressed)
        {
            try
            {
                if (_core == null) return;
                _core.SetPaused(pressed);
                InvalidateRibbon();
            }
            catch (Exception ex) { LogService.Instance.Error(LogSource, "切换暂停状态失败", ex); }
        }

        public void OnSettingsClick(object control)
        {
            try { ShowWindow(MainWindowTab.Commands); }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "打开设置窗口失败", ex);
                SafeMessageBox("打开设置窗口失败：\r\n" + ex.Message);
            }
        }

        public void OnCheatsheetClick(object control)
        {
            try { ShowWindow(MainWindowTab.Cheatsheet); }
            catch (Exception ex) { LogService.Instance.Error(LogSource, "打开速查表失败", ex); }
        }

        public void OnReloadClick(object control)
        {
            try
            {
                if (_core == null) return;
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
                string diag = BuildDiagnostics();
                LogService.Instance.Info(LogSource, "诊断信息：\r\n" + diag);
                SafeMessageBox(diag);
            }
            catch (Exception ex) { LogService.Instance.Warning(LogSource, "生成诊断信息失败：" + ex.Message); }
        }

        private string BuildDiagnostics()
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            sb.AppendLine("PPT Shortcut Master 诊断信息");
            sb.AppendLine("日志文件：" + LogService.CurrentFilePath);
            sb.AppendLine("插件目录：" + AssemblyResolver.BaseDirectory);
            sb.AppendLine("PowerPoint：" + (_session != null ? _session.GetVersion() + " (build " + _session.GetBuild() + ")" : "未连接"));
            sb.AppendLine("进程 ID：" + ForegroundWatcher.OwnProcessId);
            sb.AppendLine();
            if (_core != null) sb.AppendLine(_core.GetStatusSummary());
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
            try
            {
                System.Windows.MessageBox.Show(text, "PPT Shortcut Master",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch
            {
                // 界面不可用时退回系统对话框
                try { System.Windows.Forms.MessageBox.Show(text, "PPT Shortcut Master"); } catch { }
            }
        }
    }
}
