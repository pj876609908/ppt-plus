using System;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Office.External
{
    /// <summary>
    /// QAT 绑定验证（2.0 规划 §4.4、§6）。
    ///
    /// 能力边界必须说清楚：Office 没有公开枚举 QAT 按钮及其 KeyTip 的 API。
    /// 因此验证分三级：
    /// - 配置/KeyTip 格式错误：硬失败；
    /// - 填了 ExpectedLabel 且能枚举 CommandBars：找到则确认存在；找不到只降级为提示，
    ///   因为第三方 QAT 按钮通常根本不在 CommandBars 里，不能据此误杀；
    /// - 无法枚举：降级为「跳过验证」，不阻止执行，但界面提示需要用户自己按一次测试。
    /// </summary>
    public static class QatBindingValidator
    {
        private const string LogSource = "QatValidator";

        public static CommandValidationResult Validate(
            CommandDefinition command,
            QatCommandConfig config,
            PowerPointSession session)
        {
            if (config == null)
                return CommandValidationResult.Invalid(
                    "命令管理器里找不到该 QAT 命令的配置。它可能已被删除，请在命令管理器中重新添加。");

            string reason;
            if (!QatCommandConfig.IsValidKeyTip(config.KeyTip, out reason))
                return CommandValidationResult.Invalid(reason);
            if (!config.Enabled)
                return CommandValidationResult.Invalid("该 QAT 命令已被禁用。");
            if (session == null || !session.IsConnected)
                return CommandValidationResult.Invalid("PowerPoint 会话不可用。");

            if (string.IsNullOrWhiteSpace(config.ExpectedLabel))
            {
                return CommandValidationResult.Unknown(
                    "未填写「预期按钮文字」，无法静态验证 KeyTip 是否仍指向该按钮；请用「测试执行」确认。");
            }

            if (!session.CanEnumerateCommandBars())
            {
                return CommandValidationResult.Unknown(
                    "当前 Office 不允许枚举功能区控件，无法验证 QAT 顺序；请用「测试执行」确认。");
            }

            string found;
            if (!session.TryFindCommandBarControlByCaption(config.ExpectedLabel, out found))
            {
                // 找不到「不能证明」绑定失效：Office 不公开 QAT 枚举，CommandBars 里通常
                // 根本不包含第三方 QAT 按钮。这里必须降级为跳过，否则会把正常绑定全部误杀。
                string message = "在可枚举的功能区控件中没有找到预期按钮「" + config.ExpectedLabel +
                                 "」。Office 不公开 QAT 枚举，无法据此判定失效；请用「测试执行」确认。";
                LogService.Instance.Info(LogSource, "QAT 命令 " + command.Id + "：" + message);
                return CommandValidationResult.Unknown(message);
            }

            LogService.Instance.Debug(LogSource,
                "QAT 命令 " + command.Id + " 验证通过（" + found + "）。");
            return CommandValidationResult.Valid();
        }

        /// <summary>验证 KeyTip 是否可用（不依赖已保存配置，供「添加命令」界面使用）。</summary>
        public static CommandValidationResult ValidateKeyTip(
            string keyTip, string expectedLabel, PowerPointSession session)
        {
            string reason;
            if (!QatCommandConfig.IsValidKeyTip(keyTip, out reason))
                return CommandValidationResult.Invalid(reason);
            if (string.IsNullOrWhiteSpace(expectedLabel))
                return CommandValidationResult.Unknown("未填写预期按钮文字，无法静态验证。");

            if (session == null || !session.IsConnected)
                return CommandValidationResult.Invalid("PowerPoint 会话不可用。");
            if (!session.CanEnumerateCommandBars())
                return CommandValidationResult.Unknown("当前 Office 不允许枚举功能区控件。");

            string found;
            if (!session.TryFindCommandBarControlByCaption(expectedLabel, out found))
                return CommandValidationResult.Unknown(
                    "在可枚举的功能区控件中没有找到「" + expectedLabel +
                    "」。Office 不公开 QAT 枚举，无法据此判定失效；保存后请用「测试执行」确认。");
            return CommandValidationResult.Valid();
        }
    }
}
