using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Threading;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Threading;
using PPTShortcutMaster.Office;
using PPTShortcutMaster.Office.External;

namespace PPTShortcutMaster.AddIn.UI
{
    public enum ExternalCommandKind
    {
        Qat = 0,
        Com = 1,
        UserComposite = 2
    }

    /// <summary>
    /// 外部命令添加/编辑对话框（2.0 规划 §9）。
    /// 支持三种来源：第三方 QAT 按钮、第三方 COM 自动化、用户自定义组合命令。
    /// 对话框只负责收集与验证，保存统一走 ApplicationCore，保证命令库与配置文件同步。
    /// </summary>
    public partial class ExternalCommandDialog : Window
    {
        private const string LogSource = "UI/External";

        private readonly ApplicationCore _core;
        private readonly ShortcutDispatcher _dispatcher;
        private readonly ExternalCommandKind _kind;
        private readonly string _commandId;

        private string _lastValidationMessage;
        private string _lastVerifiedUtc;

        public ExternalCommandDialog(
            ApplicationCore core,
            ShortcutDispatcher dispatcher,
            ExternalCommandKind kind,
            string commandId)
        {
            InitializeComponent();
            _core = core;
            _dispatcher = dispatcher;
            _kind = kind;
            _commandId = commandId;

            switch (kind)
            {
                case ExternalCommandKind.Qat:
                    TxtKind.Text = "第三方 QAT 按钮（快速访问工具栏）";
                    PanelCom.Visibility = Visibility.Collapsed;
                    PanelUser.Visibility = Visibility.Collapsed;
                    break;
                case ExternalCommandKind.Com:
                    TxtKind.Text = "第三方 COM 自动化";
                    PanelQat.Visibility = Visibility.Collapsed;
                    PanelUser.Visibility = Visibility.Collapsed;
                    break;
                default:
                    TxtKind.Text = "用户自定义组合命令";
                    PanelQat.Visibility = Visibility.Collapsed;
                    PanelCom.Visibility = Visibility.Collapsed;
                    break;
            }

            LoadExisting();
        }

        private void LoadExisting()
        {
            if (string.IsNullOrWhiteSpace(_commandId)) return;

            if (_kind == ExternalCommandKind.Qat)
            {
                QatCommandConfig c = _core.External.FindQat(_commandId);
                if (c == null) return;
                TxtName.Text = c.DisplayName;
                TxtKeyTip.Text = c.KeyTip;
                TxtExpectedLabel.Text = c.ExpectedLabel;
                TxtSourceAddIn.Text = c.SourceAddIn;
                TxtNotes.Text = c.Notes;
                ChkEnabled.IsChecked = c.Enabled;
                _lastValidationMessage = c.LastValidationMessage;
                _lastVerifiedUtc = c.LastVerifiedUtc;
            }
            else if (_kind == ExternalCommandKind.Com)
            {
                ComCommandConfig c = _core.External.FindCom(_commandId);
                if (c == null) return;
                TxtName.Text = c.DisplayName;
                CmbProgId.Text = c.ProgId;
                TxtMethod.Text = c.MethodName;
                TxtArguments.Text = c.ArgumentsJson;
                TxtNotes.Text = c.Notes;
                ChkEnabled.IsChecked = c.Enabled;
                _lastValidationMessage = c.LastValidationMessage;
                _lastVerifiedUtc = c.LastVerifiedUtc;
            }
            else
            {
                UserCompositeCommandConfig c = _core.External.FindUser(_commandId);
                if (c == null) return;
                TxtName.Text = c.DisplayName;
                TxtSteps.Text = string.Join(Environment.NewLine, c.Steps.ToArray());
                TxtNotes.Text = c.Notes;
                ChkEnabled.IsChecked = c.Enabled;
            }

            if (!string.IsNullOrEmpty(_lastValidationMessage))
                TxtStatus.Text = "上次验证：" + _lastValidationMessage;
        }

        // ---------------- 发现与验证 ----------------

        private void BtnDiscover_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                ComAddInDiscovery discovery = new ComAddInDiscovery(_dispatcher.Session);
                List<PowerPointSession.ComAddInInfo> all = discovery.List();
                CmbProgId.Items.Clear();
                int capable = 0;
                foreach (PowerPointSession.ComAddInInfo info in all)
                {
                    CmbProgId.Items.Add(info.ProgId);
                    if (info.ExposesAutomationObject) capable++;
                }
                StringBuilder sb = new StringBuilder(discovery.Describe());
                sb.Append("\r\n\r\n可调用 Automation Object 的加载项：").Append(capable).Append(" 个。");
                if (capable == 0)
                    sb.Append("\r\n没有可用对象时请改用 QAT 方式绑定按钮。");
                TxtStatus.Text = sb.ToString();
            }
            catch (Exception ex)
            {
                TxtStatus.Text = "发现加载项失败：" + ex.Message;
            }
        }

        private void BtnValidate_Click(object sender, RoutedEventArgs e)
        {
            string message;
            bool ok = ValidateInputs(out message);
            _lastValidationMessage = message;
            TxtStatus.Text = (ok ? "验证通过：" : "验证未通过：") + message;
            if (ok) _lastVerifiedUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
        }

        private bool ValidateInputs(out string message)
        {
            message = null;
            if (string.IsNullOrWhiteSpace(TxtName.Text))
            {
                message = "显示名称不能为空。";
                return false;
            }

            if (_kind == ExternalCommandKind.Qat)
            {
                string keyTip = QatCommandConfig.NormalizeKeyTip(TxtKeyTip.Text);
                string reason;
                if (!QatCommandConfig.IsValidKeyTip(keyTip, out reason))
                {
                    message = reason;
                    return false;
                }
                CommandValidationResult r = QatBindingValidator.ValidateKeyTip(
                    keyTip, TxtExpectedLabel.Text, _dispatcher.Session);
                if (!r.Ok)
                {
                    message = r.Message;
                    return false;
                }
                message = r.Skipped ? "KeyTip 格式有效；" + r.Message : "KeyTip 与预期按钮匹配。";
                return true;
            }

            if (_kind == ExternalCommandKind.Com)
            {
                string progId = (CmbProgId.Text ?? string.Empty).Trim();
                string method = (TxtMethod.Text ?? string.Empty).Trim();
                if (progId.Length == 0 || method.Length == 0)
                {
                    message = "ProgID 与方法名都不能为空。";
                    return false;
                }
                object[] args;
                string argError;
                if (!ComAutomationInvoker.TryParseArguments(TxtArguments.Text, out args, out argError))
                {
                    message = argError;
                    return false;
                }

                object target;
                string how;
                string resolveError;
                if (!ComAutomationInvoker.TryResolveObject(_dispatcher.Session, progId, out target, out how, out resolveError))
                {
                    message = resolveError;
                    return false;
                }

                bool inspectable;
                string probeError;
                ComAutomationInvoker.TryProbeMethod(target, method, out inspectable, out probeError);
                if (!inspectable)
                {
                    message = "对象可访问（" + how + "），但无法静态验证方法：" + probeError;
                    return true;
                }
                if (!string.IsNullOrEmpty(probeError))
                {
                    message = probeError;
                    return false;
                }
                message = "对象与方法均可访问（" + how + "）。";
                return true;
            }

            List<string> steps = ParseSteps();
            if (steps.Count == 0)
            {
                message = "请至少填写一个组合步骤（命令 ID）。";
                return false;
            }
            List<string> missing = new List<string>();
            foreach (string step in steps)
                if (!_core.Commands.Contains(step)) missing.Add(step);
            if (missing.Count > 0)
            {
                message = "以下命令 ID 不存在：" + string.Join(", ", missing.ToArray());
                return false;
            }
            message = "组合步骤全部存在（" + steps.Count + " 步）。";
            return true;
        }

        private void BtnTest_Click(object sender, RoutedEventArgs e)
        {
            string message;
            if (!ValidateInputs(out message))
            {
                TxtStatus.Text = "测试前验证失败：" + message;
                return;
            }

            if (MessageBox.Show(this,
                    "将真正执行一次该外部命令。\r\n\r\n" +
                    (_kind == ExternalCommandKind.Qat
                        ? "QAT 测试会把 PowerPoint 主窗口切到前台并发送 Alt+KeyTip，请勿在此期间输入。\r\n\r\n"
                        : string.Empty) +
                    "继续？", "测试执行", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;

            try
            {
                if (_kind == ExternalCommandKind.Qat)
                {
                    TestQat();
                    return;
                }
                if (_kind == ExternalCommandKind.Com)
                {
                    TestCom();
                    return;
                }
                TestUserComposite();
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "测试外部命令失败", ex);
                TxtStatus.Text = "测试执行失败：" + ex.Message;
            }
        }

        private void TestQat()
        {
            int timeout = _core.Settings != null
                ? _core.Settings.QatSimulationTimeoutMs
                : SyntheticInputGuard.DefaultTimeoutMs;

            // 本对话框属于 PowerPoint 进程，直接 SendInput 会把 Alt 发给对话框。
            // 先最小化对话框并把主窗口切到前台，再注入；500ms 后恢复对话框。
            WindowState = WindowState.Minimized;
            IntPtr frame = Process.GetCurrentProcess().MainWindowHandle;
            if (frame != IntPtr.Zero) NativeForeground.TryActivate(frame);

            string error;
            bool ok = _dispatcher.Executor.QatSimulator.Simulate(
                TxtKeyTip.Text, "界面测试 QAT 命令", timeout, out error);
            TxtStatus.Text = ok
                ? "已发送 KeyTip " + QatCommandConfig.NormalizeKeyTip(TxtKeyTip.Text) + "。若按钮没有执行，请检查 QAT 中按钮的 KeyTip 是否变化。"
                : "模拟输入失败：" + error;
            _lastValidationMessage = TxtStatus.Text;
            _lastVerifiedUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);

            DispatcherTimer timer = new DispatcherTimer();
            timer.Interval = TimeSpan.FromMilliseconds(600);
            timer.Tick += delegate
            {
                timer.Stop();
                WindowState = WindowState.Normal;
                Activate();
            };
            timer.Start();
        }

        private void TestCom()
        {
            object[] args;
            string argError;
            if (!ComAutomationInvoker.TryParseArguments(TxtArguments.Text, out args, out argError))
            {
                TxtStatus.Text = argError;
                return;
            }

            object target;
            string how;
            string resolveError;
            if (!ComAutomationInvoker.TryResolveObject(_dispatcher.Session,
                    (CmbProgId.Text ?? string.Empty).Trim(), out target, out how, out resolveError))
            {
                TxtStatus.Text = "无法取得 Automation Object：" + resolveError;
                return;
            }

            object returnValue;
            string invokeError;
            bool ok = ComAutomationInvoker.TryInvoke(target, (TxtMethod.Text ?? string.Empty).Trim(),
                args, out invokeError, out returnValue);
            TxtStatus.Text = ok
                ? "调用成功（" + how + "）" + (returnValue != null ? "，返回 " + returnValue : string.Empty)
                : "调用失败：" + invokeError;
            _lastValidationMessage = TxtStatus.Text;
            if (ok) _lastVerifiedUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
        }

        private void TestUserComposite()
        {
            CommandDefinition temp = new CommandDefinition("__dialog_test__");
            temp.Name = TxtName.Text;
            temp.ExecutionType = ExecutionType.Composite;
            temp.Source = CommandSource.UserDefined;
            temp.ProviderId = CommandProviders.Composite;
            temp.SubCommands = ParseSteps();
            temp.IsEnabled = true;
            temp.Availability = Availability.Verified;
            temp.AllowedContexts = ContextMask.Any;

            CommandExecutionResult result = _dispatcher.Executor.ExecuteCore(
                temp, CommandContext.FromSnapshot(_dispatcher.Tracker.Current));
            TxtStatus.Text = (result.Success ? "组合命令执行成功：" : "组合命令执行失败：") + result.Message;
            _lastValidationMessage = TxtStatus.Text;
            if (result.Success) _lastVerifiedUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
        }

        private List<string> ParseSteps()
        {
            List<string> result = new List<string>();
            string text = TxtSteps.Text ?? string.Empty;
            string[] parts = text.Split(new[] { '\r', '\n', ',', ';', '、' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string p in parts)
            {
                string s = p.Trim();
                if (s.Length == 0) continue;
                if (result.IndexOf(s) < 0) result.Add(s);
            }
            return result;
        }

        // ---------------- 保存 ----------------

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            string message;
            if (!ValidateInputs(out message))
            {
                TxtStatus.Text = "无法保存：" + message;
                MessageBox.Show(this, message, "无法保存", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                if (_kind == ExternalCommandKind.Qat)
                {
                    QatCommandConfig c = new QatCommandConfig();
                    c.CommandId = _commandId;
                    c.DisplayName = TxtName.Text.Trim();
                    c.KeyTip = QatCommandConfig.NormalizeKeyTip(TxtKeyTip.Text);
                    c.ExpectedLabel = (TxtExpectedLabel.Text ?? string.Empty).Trim();
                    c.SourceAddIn = (TxtSourceAddIn.Text ?? string.Empty).Trim();
                    c.Notes = TxtNotes.Text ?? string.Empty;
                    c.Enabled = ChkEnabled.IsChecked != false;
                    c.LastValidationMessage = string.IsNullOrEmpty(_lastValidationMessage) ? message : _lastValidationMessage;
                    c.LastVerifiedUtc = _lastVerifiedUtc;
                    _core.SaveQatCommand(c);
                }
                else if (_kind == ExternalCommandKind.Com)
                {
                    ComCommandConfig c = new ComCommandConfig();
                    c.CommandId = _commandId;
                    c.ProgId = (CmbProgId.Text ?? string.Empty).Trim();
                    c.MethodName = (TxtMethod.Text ?? string.Empty).Trim();
                    c.ArgumentsJson = (TxtArguments.Text ?? string.Empty).Trim();
                    c.DisplayName = TxtName.Text.Trim();
                    c.Notes = TxtNotes.Text ?? string.Empty;
                    c.Enabled = ChkEnabled.IsChecked != false;
                    c.LastValidationMessage = string.IsNullOrEmpty(_lastValidationMessage) ? message : _lastValidationMessage;
                    c.LastVerifiedUtc = _lastVerifiedUtc;
                    _core.SaveComCommand(c);
                }
                else
                {
                    UserCompositeCommandConfig c = new UserCompositeCommandConfig();
                    c.CommandId = _commandId;
                    c.DisplayName = TxtName.Text.Trim();
                    c.Steps = ParseSteps();
                    c.Notes = TxtNotes.Text ?? string.Empty;
                    c.Enabled = ChkEnabled.IsChecked != false;
                    _core.SaveUserCommand(c);
                }

                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "保存外部命令失败", ex);
                TxtStatus.Text = "保存失败：" + ex.Message;
                MessageBox.Show(this, "保存失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }

    /// <summary>把 PowerPoint 主窗口切到前台，供 QAT 自测使用。</summary>
    internal static class NativeForeground
    {
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int SW_RESTORE = 9;

        public static bool TryActivate(IntPtr hWnd)
        {
            try
            {
                if (hWnd == IntPtr.Zero) return false;
                ShowWindow(hWnd, SW_RESTORE);
                return SetForegroundWindow(hWnd);
            }
            catch { return false; }
        }
    }
}
