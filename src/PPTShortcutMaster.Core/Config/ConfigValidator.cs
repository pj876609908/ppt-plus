using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Config
{
    /// <summary>配置校验报告（2.0 规划 §8：配置校验）。</summary>
    public sealed class ConfigValidationReport
    {
        public ConfigValidationReport()
        {
            Errors = new List<string>();
            Warnings = new List<string>();
        }

        public List<string> Errors { get; private set; }
        public List<string> Warnings { get; private set; }

        public bool IsClean { get { return Errors.Count == 0 && Warnings.Count == 0; } }
        public bool HasErrors { get { return Errors.Count > 0; } }

        public string Describe()
        {
            if (IsClean) return "配置校验通过。";
            StringBuilder sb = new StringBuilder();
            sb.Append("配置校验：错误 ").Append(Errors.Count)
              .Append(" 条，警告 ").Append(Warnings.Count).Append(" 条。");
            foreach (string e in Errors) sb.Append("\r\n  [错误] ").Append(e);
            foreach (string w in Warnings) sb.Append("\r\n  [警告] ").Append(w);
            return sb.ToString();
        }
    }

    /// <summary>
    /// 配置校验器（2.0 规划 §8）。
    /// 只报告问题，不修改用户配置——无法识别的命令 ID、格式错误的快捷键都要保留，
    /// 由用户在命令管理器里修复（1.x 的既定行为，规划 §8.4 明确要求）。
    /// </summary>
    public static class ConfigValidator
    {
        public static ConfigValidationReport Validate(
            CommandRegistry registry,
            ProfileSet profiles,
            ExternalCommandStore external)
        {
            ConfigValidationReport report = new ConfigValidationReport();
            if (profiles == null || profiles.Profiles == null || profiles.Profiles.Count == 0)
            {
                report.Errors.Add("没有任何快捷键方案。");
                return report;
            }

            HashSet<string> profileIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Profile p in profiles.Profiles)
            {
                if (p == null) continue;
                if (string.IsNullOrWhiteSpace(p.Id))
                {
                    report.Errors.Add("存在没有 ID 的方案。");
                    continue;
                }
                if (!profileIds.Add(p.Id)) report.Errors.Add("方案 ID 重复：" + p.Id);
                ValidateProfile(registry, p, report);
            }

            ValidateExternal(external, registry, report);
            return report;
        }

        private static void ValidateProfile(CommandRegistry registry, Profile p, ConfigValidationReport report)
        {
            HashSet<string> bindingIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> chords = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (ShortcutBinding b in p.Shortcuts)
            {
                if (b == null) continue;
                if (string.IsNullOrWhiteSpace(b.Id)) report.Warnings.Add("方案 " + p.Id + " 中存在没有 ID 的绑定。");
                else if (!bindingIds.Add(b.Id)) report.Errors.Add("方案 " + p.Id + " 中绑定 ID 重复：" + b.Id);

                if (!b.HasValidChord)
                {
                    report.Warnings.Add("方案 " + p.Id + " 的绑定 " + b.Id + " 快捷键无效（" +
                                        (b.ParseError ?? b.Key) + "），已保留但不会生效。");
                    continue;
                }

                if (!chords.Add(b.Chord.ToDisplayString()))
                    report.Errors.Add("方案 " + p.Id + " 中组合键重复：" + b.Chord.ToDisplayString());

                if (registry == null) continue;
                CommandDefinition c = registry.Get(b.CommandId);
                if (c == null)
                {
                    report.Warnings.Add("方案 " + p.Id + " 的绑定 " + b.Id + " 指向不存在的命令：" +
                                        (b.CommandId ?? "(空)") + "（已保留）。");
                    continue;
                }
                if (!c.IsEnabled)
                    report.Warnings.Add("命令 " + c.Id + " 已被禁用，绑定 " + b.Id + " 不会执行。");
                if (c.Availability == Availability.Unsupported)
                    report.Warnings.Add("命令 " + c.Id + " 在当前 Office 不受支持，绑定 " + b.Id + " 不会执行。");
            }
        }

        private static void ValidateExternal(ExternalCommandStore external, CommandRegistry registry, ConfigValidationReport report)
        {
            if (external == null) return;
            HashSet<string> ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (QatCommandConfig c in external.QatCommands)
            {
                if (!ids.Add(c.CommandId)) report.Errors.Add("外部命令 ID 重复：" + c.CommandId);
                string reason;
                if (!QatCommandConfig.IsValidKeyTip(c.KeyTip, out reason))
                    report.Errors.Add("QAT 命令 " + c.CommandId + "：" + reason);
            }

            foreach (ComCommandConfig c in external.ComCommands)
            {
                if (!ids.Add(c.CommandId)) report.Errors.Add("外部命令 ID 重复：" + c.CommandId);
                string reason;
                if (!c.Validate(out reason))
                    report.Errors.Add("COM 命令 " + c.CommandId + "：" + reason);
            }

            foreach (UiaCommandConfig c in external.UiaCommands)
            {
                if (!ids.Add(c.CommandId)) report.Errors.Add("外部命令 ID 重复：" + c.CommandId);
                string reason;
                if (!c.Validate(out reason))
                    report.Errors.Add("功能区按钮 " + c.CommandId + "：" + reason);
            }

            foreach (UserCompositeCommandConfig c in external.UserCommands)
            {
                if (!ids.Add(c.CommandId)) report.Errors.Add("外部命令 ID 重复：" + c.CommandId);
                if (c.Steps == null || c.Steps.Count == 0)
                {
                    report.Errors.Add("自定义组合命令 " + c.CommandId + " 没有步骤。");
                    continue;
                }
                if (registry == null) continue;
                foreach (string step in c.Steps)
                {
                    if (string.IsNullOrWhiteSpace(step)) continue;
                    if (!registry.Contains(step.Trim()))
                        report.Warnings.Add("自定义组合命令 " + c.CommandId + " 引用了不存在的步骤：" + step);
                }
            }

            // 收藏项是否指向存在的命令由 ApplicationCore 在命令库合并完成后校验，
            // 这里只校验外部命令本身；不要在迁移阶段替用户删除配置。
        }

        public static string DescribeCounts(CommandRegistry registry, ExternalCommandStore external)
        {
            if (registry == null) return "命令库未加载。";
            return string.Format(CultureInfo.InvariantCulture,
                "命令库 {0} 条（Verified {1} / Conditional {2} / Unverified {3} / Unsupported {4}）；{5}",
                registry.Count,
                registry.CountByAvailability(Availability.Verified),
                registry.CountByAvailability(Availability.Conditional),
                registry.CountByAvailability(Availability.Unverified),
                registry.CountByAvailability(Availability.Unsupported),
                external != null ? external.DescribeCounts() : "外部命令未加载。");
        }
    }
}
