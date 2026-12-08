using System;
using System.Collections.Generic;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Conflicts
{
    /// <summary>一次冲突检查的汇总（2.0 规划 §5）。</summary>
    public sealed class ConflictCheckResult
    {
        public ConflictCheckResult()
        {
            Conflicts = new List<ConflictInfo>();
        }

        public List<ConflictInfo> Conflicts { get; private set; }
        public ConflictPolicy Policy { get; set; }

        public bool Blocking { get { return ConflictDetector.HasBlockingConflict(Conflicts); } }
        public bool HasWarning { get { return ConflictDetector.HasWarning(Conflicts); } }

        public string Describe()
        {
            if (Conflicts.Count == 0) return "未发现冲突。";
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            foreach (ConflictInfo c in Conflicts)
            {
                if (c.Severity == ConflictSeverity.Info) continue;
                sb.Append('[').Append(c.Source).Append("] ").Append(c.Message).Append('\n');
            }
            if (sb.Length == 0) return "未发现需要处理的冲突。";
            return sb.ToString().TrimEnd();
        }
    }

    /// <summary>
    /// 冲突管理器（2.0 规划 §5）：在 1.x 的 <see cref="ConflictDetector"/> 之上
    /// 引入 <see cref="ConflictPolicy"/>，把「检测到什么」与「用户想怎么处理」分开。
    ///
    /// 检测能力边界（规划 §5 明确要求如实告知）：
    /// - 插件内部重复：可靠；
    /// - PowerPoint 原生快捷键：基于内置简表，**不完整**；
    /// - Windows 系统保留：基于内置简表；
    /// - 第三方插件 / 其他软件：技术上无法可靠探测，只给提示。
    /// </summary>
    public sealed class ConflictManager
    {
        private readonly CommandRegistry _registry;

        public ConflictManager(CommandRegistry registry)
        {
            _registry = registry;
            AllowSingleKeyShortcuts = false;
        }

        public bool AllowSingleKeyShortcuts { get; set; }

        public ConflictCheckResult Check(
            ShortcutBinding candidate,
            IEnumerable<ShortcutBinding> existingBindings,
            string ignoreBindingId)
        {
            ConflictCheckResult result = new ConflictCheckResult();
            if (candidate == null) return result;
            result.Policy = candidate.Policy;

            ConflictDetector detector = new ConflictDetector(existingBindings);
            detector.AllowSingleKeyShortcuts = AllowSingleKeyShortcuts;
            List<ConflictInfo> raw = detector.Check(candidate, ignoreBindingId);

            foreach (ConflictInfo info in raw)
            {
                // Replace：用户已决定覆盖原生快捷键，把提示降级为信息，不再要求确认
                if (candidate.Policy == ConflictPolicy.Replace &&
                    string.Equals(info.Source, "PowerPoint 原生", StringComparison.Ordinal))
                {
                    result.Conflicts.Add(new ConflictInfo
                    {
                        Severity = ConflictSeverity.Info,
                        Source = info.Source,
                        Message = "已选择覆盖策略：" + info.Message,
                        CanOverride = true
                    });
                    continue;
                }
                result.Conflicts.Add(info);
            }

            // PassThrough：保留绑定但不拦截按键，需要明确告诉用户它不会执行
            if (candidate.Policy == ConflictPolicy.PassThrough)
            {
                result.Conflicts.Add(new ConflictInfo
                {
                    Severity = ConflictSeverity.Warning,
                    Source = "放行策略",
                    Message = "该绑定设为「放行（PassThrough）」：按键将交给 PowerPoint/系统处理，插件的命令不会执行。",
                    CanOverride = true
                });
            }

            // 第三方来源：补充能力边界提示（规划 §4.4、§4.5）
            if (_registry != null)
            {
                CommandDefinition cmd = _registry.Get(candidate.CommandId);
                if (cmd != null && cmd.Source == CommandSource.ThirdParty)
                {
                    result.Conflicts.Add(new ConflictInfo
                    {
                        Severity = ConflictSeverity.Info,
                        Source = "第三方命令",
                        Message = cmd.EffectiveProviderId == CommandProviders.Com
                            ? "COM 调用依赖第三方插件公开 Automation Object；插件未加载时会明确报告，可改用 QAT 方式。"
                            : "QAT 按钮依赖快速访问工具栏的 KeyTip；QAT 顺序变化后需要重新验证绑定。",
                        CanOverride = true
                    });
                }
            }

            return result;
        }
    }
}
