using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Providers;
using PPTShortcutMaster.Core.Threading;
using PPTShortcutMaster.Office.External;
using PPTShortcutMaster.Office.Execution;

namespace PPTShortcutMaster.Office
{
    /// <summary>
    /// 统一命令执行入口（2.0 规划 §2.3 统一命令中心、§4 Provider 体系）。
    ///
    /// 2.0 起不再用 switch 硬编码执行方式，而是把命令交给 ProviderRegistry：
    ///   Mso       -> OfficeCommandProvider（CommandBars.ExecuteMso）
    ///   Interop   -> InternalCommandProvider（对象模型几何计算）
    ///   Custom    -> InternalCommandProvider（插件自有功能）
    ///   Composite -> CompositeCommandProvider（递归分派子命令）
    ///   Qat       -> QatCommandProvider（SendInput + 防递归闸门）
    ///   Com       -> ComAutomationProvider（COMAddIn.Object）
    ///
    /// 本类只在 PowerPoint UI 线程被调用。为兼容 1.x 的调用点，仍保留
    /// <see cref="Execute(CommandDefinition)"/> 与 <see cref="CommandResult"/> 返回值。
    /// </summary>
    public sealed class CommandExecutor
    {
        private const string LogSource = "Exec";

        private readonly PowerPointSession _session;
        private readonly CommandRegistry _registry;
        private readonly ExternalCommandStore _external;
        private readonly Func<AppSettings> _settingsProvider;

        private readonly ProviderRegistry _providers = new ProviderRegistry();
        private readonly InternalCommandProvider _internal;
        private readonly OfficeCommandProvider _office;
        private readonly CompositeCommandProvider _composite;
        private readonly QatCommandProvider _qat;
        private readonly ComAutomationProvider _com;
        private readonly UiaCommandProvider _uia;
        private readonly SyntheticInputGuard _syntheticGuard = new SyntheticInputGuard();
        private readonly QatInputSimulator _qatSimulator;

        /// <summary>兼容 1.x 的构造方式（单元测试 / 覆盖度自检用，没有外部命令库）。</summary>
        public CommandExecutor(PowerPointSession session, CommandRegistry registry)
            : this(session, registry, null, null)
        {
        }

        public CommandExecutor(
            PowerPointSession session,
            CommandRegistry registry,
            ExternalCommandStore external,
            Func<AppSettings> settingsProvider)
        {
            _session = session;
            _registry = registry;
            _external = external ?? new ExternalCommandStore();
            _settingsProvider = settingsProvider;

            _internal = new InternalCommandProvider(session);
            _office = new OfficeCommandProvider(session);
            _qatSimulator = new QatInputSimulator(_syntheticGuard);
            _qat = new QatCommandProvider(
                session,
                _external,
                _qatSimulator,
                delegate { AppSettings s = CurrentSettings(); return s != null ? s.QatSimulationTimeoutMs : SyntheticInputGuard.DefaultTimeoutMs; },
                delegate { AppSettings s = CurrentSettings(); return s == null || s.QatVerifyBeforeExecute; });
            _com = new ComAutomationProvider(session, _external);
            _uia = new UiaCommandProvider(_external);
            _composite = new CompositeCommandProvider(registry, subId => ExecuteByIdToCore(subId, CommandContext.Unknown));

            _providers.Register(_internal);
            _providers.Register(_office);
            _providers.Register(_qat);
            _providers.Register(_com);
            _providers.Register(_uia);
            _providers.Register(_composite);

            if (settingsProvider != null && settingsProvider() != null)
                _internal.NudgeStepPoints = settingsProvider().NudgeStepPoints;
        }

        public ProviderRegistry Providers { get { return _providers; } }
        public InternalCommandProvider InternalProvider { get { return _internal; } }
        public QatCommandProvider QatProvider { get { return _qat; } }
        public ComAutomationProvider ComProvider { get { return _com; } }
        public UiaCommandProvider UiaProvider { get { return _uia; } }
        public SyntheticInputGuard SyntheticGuard { get { return _syntheticGuard; } }
        public QatInputSimulator QatSimulator { get { return _qatSimulator; } }
        public Layout.LayoutEngine Layout { get { return _internal.Layout; } }

        public float NudgeStepPoints
        {
            get { return _internal.NudgeStepPoints; }
            set { _internal.NudgeStepPoints = value; }
        }

        private AppSettings CurrentSettings()
        {
            try { return _settingsProvider != null ? _settingsProvider() : null; }
            catch { return null; }
        }

        /// <summary>
        /// 覆盖度自检：找出命令库里声明为 Interop/Custom/Composite/Qat/Com 但没有实现的命令。
        /// 命令库与执行器分离维护，容易漂移，因此在启动和测试中都要检查。
        /// </summary>
        public List<string> FindUnhandledCommandIds()
        {
            List<string> missing = new List<string>();
            if (_registry == null) return missing;
            foreach (CommandDefinition c in _registry.All)
            {
                switch (c.ExecutionType)
                {
                    case ExecutionType.Interop:
                    case ExecutionType.Custom:
                        if (!_internal.HasHandler(c.Id)) missing.Add(c.Id);
                        break;
                    case ExecutionType.Composite:
                        if (c.SubCommands == null || c.SubCommands.Count == 0) missing.Add(c.Id);
                        break;
                    case ExecutionType.Mso:
                        if (string.IsNullOrWhiteSpace(c.IdMso)) missing.Add(c.Id);
                        break;
                    case ExecutionType.Qat:
                    case ExecutionType.Com:
                    case ExecutionType.Uia:
                        // 外部命令由 external-commands.json 提供；没有配置时才视为缺失。
                        if (_external.Count > 0 && !_external.Contains(c.Id)) missing.Add(c.Id);
                        break;
                }
            }
            return missing;
        }

        public CommandResult ExecuteById(string commandId)
        {
            return ExecuteById(commandId, CommandContext.Unknown);
        }

        public CommandResult ExecuteById(string commandId, CommandContext context)
        {
            CommandDefinition cmd = _registry != null ? _registry.Get(commandId) : null;
            if (cmd == null)
                return CommandResult.Fail(commandId ?? "(null)", "命令库中不存在该命令。");
            return Execute(cmd, context);
        }

        private CommandExecutionResult ExecuteByIdToCore(string commandId, CommandContext context)
        {
            CommandDefinition cmd = _registry != null ? _registry.Get(commandId) : null;
            if (cmd == null)
                return CommandExecutionResult.Fail(commandId ?? "(null)", "(none)", "命令库中不存在该命令。");
            return ExecuteCore(cmd, context);
        }

        public CommandResult Execute(CommandDefinition cmd)
        {
            return Execute(cmd, CommandContext.Unknown);
        }

        public CommandResult Execute(CommandDefinition cmd, CommandContext context)
        {
            CommandExecutionResult result = ExecuteCore(cmd, context);
            if (result.Success) return CommandResult.Ok(result.CommandId, result.Message);
            return CommandResult.Fail(result.CommandId, result.Message);
        }

        /// <summary>2.0：返回结构化结果，供 Provider 链与界面「测试执行」使用。</summary>
        public CommandExecutionResult ExecuteCore(CommandDefinition cmd, CommandContext context)
        {
            if (cmd == null) return CommandExecutionResult.Fail("(null)", "(none)", "命令为空。");

            if (_session == null || !_session.IsConnected)
                return CommandExecutionResult.Fail(cmd.Id, cmd.EffectiveProviderId, "PowerPoint 会话不可用。");

            return _providers.Execute(cmd, context ?? CommandContext.Unknown);
        }

        /// <summary>执行前验证（命令管理器「测试」按钮先验证再执行）。</summary>
        public CommandValidationResult Validate(CommandDefinition cmd, CommandContext context)
        {
            if (cmd == null) return CommandValidationResult.Invalid("命令为空。");
            if (_session == null || !_session.IsConnected)
                return CommandValidationResult.Invalid("PowerPoint 会话不可用。");
            return _providers.Validate(cmd, context ?? CommandContext.Unknown);
        }

        /// <summary>诊断：各 Provider 的注册情况。</summary>
        public string DescribeProviders()
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            sb.Append("Provider：");
            foreach (ICommandProvider p in _providers.All)
                sb.Append(' ').Append(p.ProviderId).Append('(').Append(p.DisplayName).Append(')');
            sb.Append("；QAT 闸门：").Append(_syntheticGuard.Describe());
            return sb.ToString();
        }

        /// <summary>把命令执行结果写成一行结构化日志，供调度器与界面共用。</summary>
        public static string DescribeResult(CommandExecutionResult result)
        {
            if (result == null) return "无结果";
            return string.Format(CultureInfo.InvariantCulture, "{0} [{1}] {2}",
                result.Success ? "成功" : "失败", result.ProviderId, result.Message);
        }
    }
}
