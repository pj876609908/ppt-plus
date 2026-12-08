using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Providers;
using PPTShortcutMaster.Core.Threading;
using PPTShortcutMaster.Office.External;

namespace PPTShortcutMaster.Office.Execution
{
    /// <summary>
    /// 第三方 QAT 按钮 Provider（2.0 规划 §4.4）。
    /// 通过模拟 Alt + KeyTip 触发用户手动添加到 QAT 的第三方按钮。
    /// </summary>
    public sealed class QatCommandProvider : ICommandProvider
    {
        private const string LogSource = "Provider/Qat";

        private readonly PowerPointSession _session;
        private readonly ExternalCommandStore _store;
        private readonly QatInputSimulator _simulator;
        private readonly Func<int> _timeoutMs;
        private readonly Func<bool> _verifyBeforeExecute;
        private static readonly Dictionary<string, CachedValidation> Cache =
            new Dictionary<string, CachedValidation>(StringComparer.OrdinalIgnoreCase);
        private static readonly object CacheLock = new object();

        private sealed class CachedValidation
        {
            public long Tick;
            public CommandValidationResult Result;
        }

        public QatCommandProvider(
            PowerPointSession session,
            ExternalCommandStore store,
            QatInputSimulator simulator,
            Func<int> timeoutMs,
            Func<bool> verifyBeforeExecute)
        {
            _session = session;
            _store = store;
            _simulator = simulator ?? new QatInputSimulator(new SyntheticInputGuard());
            _timeoutMs = timeoutMs;
            _verifyBeforeExecute = verifyBeforeExecute;
        }

        public string ProviderId { get { return CommandProviders.Qat; } }
        public string DisplayName { get { return "第三方 QAT 按钮"; } }

        public SyntheticInputGuard Guard { get { return _simulator.Guard; } }

        public bool CanHandle(CommandDefinition command)
        {
            if (command == null) return false;
            if (string.Equals(command.ProviderId, ProviderId, StringComparison.OrdinalIgnoreCase)) return true;
            return command.ExecutionType == ExecutionType.Qat;
        }

        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            if (_store == null)
                return CommandValidationResult.Invalid("外部命令库未加载。");

            QatCommandConfig config = _store.FindQat(command.Id);
            if (config == null)
                return CommandValidationResult.Invalid(
                    "命令管理器里找不到该 QAT 命令的配置。它可能已被删除，请重新添加。");

            bool verify = _verifyBeforeExecute == null || _verifyBeforeExecute();
            if (!verify) return CommandValidationResult.Valid();

            // 枚举 CommandBars 是 COM 调用，放在每次按键的执行路径上可能卡住 UI 线程。
            // 5 分钟内复用上次结论；用户点「验证」或修改配置后保存会重新建立命令对象，
            // 这里仍然按 commandId 缓存，最坏情况是晚 5 分钟发现 QAT 被重排。
            lock (CacheLock)
            {
                CachedValidation cached;
                if (Cache.TryGetValue(command.Id, out cached) &&
                    unchecked(Environment.TickCount - cached.Tick) >= 0 &&
                    unchecked(Environment.TickCount - cached.Tick) < 300000)
                {
                    return cached.Result;
                }
            }

            CommandValidationResult result = QatBindingValidator.Validate(command, config, _session);
            lock (CacheLock)
            {
                Cache[command.Id] = new CachedValidation { Tick = Environment.TickCount, Result = result };
            }
            return result;
        }

        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandExecutionResult.Fail("(null)", ProviderId, "命令为空。");
            QatCommandConfig config = _store != null ? _store.FindQat(command.Id) : null;
            if (config == null)
                return CommandExecutionResult.Fail(command.Id, ProviderId,
                    "找不到 QAT 配置（可能已被删除）。");

            int timeout = _timeoutMs != null ? _timeoutMs() : SyntheticInputGuard.DefaultTimeoutMs;
            string error;
            string reason = "快捷键执行 QAT 命令 " + command.Id + "（" + config.DisplayName + "）";
            if (!_simulator.Simulate(config.KeyTip, reason, timeout, out error))
                return CommandExecutionResult.Fail(command.Id, ProviderId, error);

            // 模拟输入是异步生效的：PowerPoint 要等 UI 线程返回后才处理 KeyTip。
            // 因此这里只报告「已投递」，真正结果看第三方按钮是否执行。
            return CommandExecutionResult.Ok(command.Id, ProviderId,
                "已向快速访问工具栏发送 KeyTip \"" + QatCommandConfig.NormalizeKeyTip(config.KeyTip) +
                "\"（" + config.DisplayName + "）。若按钮未执行，请用「测试执行」确认 KeyTip 是否仍然有效。");
        }
    }

    /// <summary>
    /// 第三方 COM Automation Provider（2.0 规划 §4.5）。
    /// 只调用插件公开的 Automation Object 方法，不做私有接口猜测。
    /// </summary>
    public sealed class ComAutomationProvider : ICommandProvider
    {
        private const string LogSource = "Provider/Com";

        private readonly PowerPointSession _session;
        private readonly ExternalCommandStore _store;

        public ComAutomationProvider(PowerPointSession session, ExternalCommandStore store)
        {
            _session = session;
            _store = store;
        }

        public string ProviderId { get { return CommandProviders.Com; } }
        public string DisplayName { get { return "第三方 COM 自动化"; } }

        public bool CanHandle(CommandDefinition command)
        {
            if (command == null) return false;
            if (string.Equals(command.ProviderId, ProviderId, StringComparison.OrdinalIgnoreCase)) return true;
            return command.ExecutionType == ExecutionType.Com;
        }

        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            if (_store == null)
                return CommandValidationResult.Invalid("外部命令库未加载。");

            ComCommandConfig config = _store.FindCom(command.Id);
            if (config == null)
                return CommandValidationResult.Invalid(
                    "命令管理器里找不到该 COM 命令的配置。它可能已被删除，请重新添加。");

            string reason;
            if (!config.Validate(out reason)) return CommandValidationResult.Invalid(reason);
            if (!config.Enabled) return CommandValidationResult.Invalid("该 COM 命令已被禁用。");

            object target;
            string how;
            string error;
            if (!ComAutomationInvoker.TryResolveObject(_session, config.ProgId, out target, out how, out error))
                return CommandValidationResult.Invalid(error);

            bool inspectable;
            bool found;
            string probeError;
            found = ComAutomationInvoker.TryProbeMethod(target, config.MethodName, out inspectable, out probeError);
            if (!found)
            {
                if (!inspectable)
                {
                    // 纯 IDispatch：无法静态验证，但允许用户通过「测试执行」确认
                    LogService.Instance.Debug(LogSource, "COM 命令 " + command.Id + "：" + probeError);
                    return CommandValidationResult.Unknown(probeError);
                }
                return CommandValidationResult.Invalid(probeError);
            }
            return CommandValidationResult.Valid();
        }

        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandExecutionResult.Fail("(null)", ProviderId, "命令为空。");
            ComCommandConfig config = _store != null ? _store.FindCom(command.Id) : null;
            if (config == null)
                return CommandExecutionResult.Fail(command.Id, ProviderId,
                    "找不到 COM 配置（可能已被删除）。");

            object[] args;
            string argError;
            if (!ComAutomationInvoker.TryParseArguments(config.ArgumentsJson, out args, out argError))
                return CommandExecutionResult.Fail(command.Id, ProviderId, argError);

            object target;
            string how;
            string resolveError;
            if (!ComAutomationInvoker.TryResolveObject(_session, config.ProgId, out target, out how, out resolveError))
                return CommandExecutionResult.Fail(command.Id, ProviderId, resolveError);

            object returnValue;
            string invokeError;
            if (!ComAutomationInvoker.TryInvoke(target, config.MethodName, args, out invokeError, out returnValue))
                return CommandExecutionResult.Fail(command.Id, ProviderId, invokeError);

            string returnText = returnValue != null
                ? "，返回 " + Convert.ToString(returnValue, CultureInfo.InvariantCulture)
                : string.Empty;
            LogService.Instance.Info(LogSource,
                "COM 命令 " + command.Id + " 执行成功（" + config.ProgId + "." + config.MethodName +
                "，通过 " + how + "）" + returnText);
            return CommandExecutionResult.Ok(command.Id, ProviderId,
                "已调用 " + config.ProgId + "." + config.MethodName + "（" + how + "）" + returnText + "。");
        }
    }

    /// <summary>
    /// 第三方功能区按钮 Provider（2.0.1）。通过 UI Automation 选中选项卡并 Invoke 按钮，
    /// 等价于用户用鼠标点一下；不需要按钮在 QAT 中，也不需要插件公开 COM 对象。
    /// </summary>
    public sealed class UiaCommandProvider : ICommandProvider
    {
        private readonly ExternalCommandStore _store;

        public UiaCommandProvider(ExternalCommandStore store)
        {
            _store = store;
        }

        public string ProviderId { get { return CommandProviders.Uia; } }
        public string DisplayName { get { return "第三方功能区按钮"; } }

        public bool CanHandle(CommandDefinition command)
        {
            if (command == null) return false;
            if (string.Equals(command.ProviderId, ProviderId, StringComparison.OrdinalIgnoreCase)) return true;
            return command.ExecutionType == ExecutionType.Uia;
        }

        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            if (_store == null) return CommandValidationResult.Invalid("外部命令库未加载。");

            UiaCommandConfig config = _store.FindUia(command.Id);
            if (config == null)
                return CommandValidationResult.Invalid(
                    "命令管理器里找不到该功能区按钮的配置。它可能已被删除，请重新扫描。");

            string reason;
            if (!config.Validate(out reason)) return CommandValidationResult.Invalid(reason);
            if (!config.Enabled) return CommandValidationResult.Invalid("该功能区按钮命令已被禁用。");

            // 按钮是否存在/可用要在执行时判断：验证阶段切换选项卡会改变用户界面，
            // 且部分按钮只在特定上下文出现（例如“组合”需要先选中多个对象）。
            return CommandValidationResult.Valid();
        }

        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandExecutionResult.Fail("(null)", ProviderId, "命令为空。");
            UiaCommandConfig config = _store != null ? _store.FindUia(command.Id) : null;
            if (config == null)
                return CommandExecutionResult.Fail(command.Id, ProviderId,
                    "找不到功能区按钮配置（可能已被删除）。");

            string error;
            if (!UiaRibbonAutomation.TryInvoke(config.TabName, config.ButtonName, config.AutomationId, out error))
                return CommandExecutionResult.Fail(command.Id, ProviderId, error);

            return CommandExecutionResult.Ok(command.Id, ProviderId,
                "已通过 UI Automation 点击「" + config.TabName + " / " + config.ButtonName + "」。");
        }
    }
}
