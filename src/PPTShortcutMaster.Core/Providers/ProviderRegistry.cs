using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Core.Providers
{
    /// <summary>
    /// Provider 注册表（2.0 规划 §2.3、§4.1）。
    /// 按命令的 <see cref="CommandDefinition.EffectiveProviderId"/> 分派；
    /// 找不到时退化为「第一个 CanHandle 的 Provider」，便于渐进式迁移旧命令。
    /// </summary>
    public sealed class ProviderRegistry
    {
        private const string LogSource = "Provider";

        private readonly Dictionary<string, ICommandProvider> _byId =
            new Dictionary<string, ICommandProvider>(StringComparer.OrdinalIgnoreCase);
        private readonly List<ICommandProvider> _ordered = new List<ICommandProvider>();

        public int Count { get { return _ordered.Count; } }

        public IReadOnlyList<ICommandProvider> All { get { return _ordered; } }

        public void Register(ICommandProvider provider)
        {
            if (provider == null) throw new ArgumentNullException("provider");
            string id = provider.ProviderId;
            if (string.IsNullOrWhiteSpace(id)) throw new ArgumentException("ProviderId 不能为空。", "provider");

            if (_byId.ContainsKey(id))
            {
                // 覆盖注册：允许测试用假 Provider 替换真实实现
                _byId[id] = provider;
                for (int i = 0; i < _ordered.Count; i++)
                {
                    if (string.Equals(_ordered[i].ProviderId, id, StringComparison.OrdinalIgnoreCase))
                    {
                        _ordered[i] = provider;
                        return;
                    }
                }
                _ordered.Add(provider);
                return;
            }

            _byId[id] = provider;
            _ordered.Add(provider);
        }

        public ICommandProvider Get(string providerId)
        {
            if (string.IsNullOrEmpty(providerId)) return null;
            ICommandProvider p;
            return _byId.TryGetValue(providerId, out p) ? p : null;
        }

        /// <summary>为命令选择 Provider。</summary>
        public ICommandProvider Resolve(CommandDefinition command)
        {
            if (command == null) return null;
            ICommandProvider byId = Get(command.EffectiveProviderId);
            if (byId != null && byId.CanHandle(command)) return byId;

            foreach (ICommandProvider p in _ordered)
                if (p.CanHandle(command)) return p;
            return null;
        }

        /// <summary>
        /// 统一的执行入口：选择 Provider → 验证 → 执行 → 计时。
        /// 验证失败时**不**执行，并返回明确原因（规划 §4.1）。
        /// </summary>
        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            if (command == null)
                return CommandExecutionResult.Fail("(null)", "(none)", "命令为空。");
            if (context == null) context = CommandContext.Unknown;

            ICommandProvider provider = Resolve(command);
            if (provider == null)
            {
                return CommandExecutionResult.Fail(command.Id, command.EffectiveProviderId,
                    "找不到能执行该命令的 Provider（" + command.EffectiveProviderId + "）。" +
                    "请确认插件版本与外部命令配置是否匹配。");
            }

            Stopwatch watch = Stopwatch.StartNew();
            try
            {
                CommandValidationResult validation = provider.Validate(command, context);
                if (validation != null && !validation.Ok)
                {
                    watch.Stop();
                    CommandExecutionResult invalid = CommandExecutionResult.Fail(
                        command.Id, provider.ProviderId, validation.Message);
                    invalid.ElapsedMs = watch.ElapsedMilliseconds;
                    LogService.Instance.Warning(LogSource,
                        "命令 " + command.Id + " 验证未通过：" + validation.Message);
                    return invalid;
                }

                CommandExecutionResult result = provider.Execute(command, context);
                watch.Stop();
                if (result == null)
                {
                    result = CommandExecutionResult.Fail(command.Id, provider.ProviderId,
                        "Provider 未返回结果。");
                }
                if (string.IsNullOrEmpty(result.CommandId)) result.CommandId = command.Id;
                if (string.IsNullOrEmpty(result.ProviderId)) result.ProviderId = provider.ProviderId;
                result.ElapsedMs = watch.ElapsedMilliseconds;

                if (result.Success)
                    LogService.Instance.Debug(LogSource, string.Format(CultureInfo.InvariantCulture,
                        "命令 {0} 由 {1} 执行成功（{2}ms）。", command.Id, provider.ProviderId, result.ElapsedMs));
                return result;
            }
            catch (Exception ex)
            {
                watch.Stop();
                // Provider 的异常绝不允许穿透到键盘钩子 / PowerPoint 消息循环
                LogService.Instance.Error(LogSource,
                    "Provider " + provider.ProviderId + " 执行命令 " + command.Id + " 时异常", ex);
                CommandExecutionResult failed = CommandExecutionResult.FromException(
                    command.Id, provider.ProviderId, ex);
                failed.ElapsedMs = watch.ElapsedMilliseconds;
                return failed;
            }
        }

        /// <summary>执行前验证（供界面「测试」按钮使用）。</summary>
        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            ICommandProvider provider = Resolve(command);
            if (provider == null)
                return CommandValidationResult.Invalid(
                    "找不到能执行该命令的 Provider（" + command.EffectiveProviderId + "）。");
            try
            {
                return provider.Validate(command, context ?? CommandContext.Unknown)
                       ?? CommandValidationResult.Invalid("Provider 未返回验证结果。");
            }
            catch (Exception ex)
            {
                return CommandValidationResult.Invalid("验证异常：" + ex.Message);
            }
        }
    }
}
