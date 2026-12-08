using System;
using PPTShortcutMaster.Core.Commands;

namespace PPTShortcutMaster.Core.Providers
{
    /// <summary>
    /// 统一命令执行接口（2.0 规划 §4.1）。
    ///
    /// 约束：
    /// - <see cref="Execute"/> 必须由 PowerPoint UI/STA 线程调用（Office 对象模型是 STA）；
    ///   线程调度由宿主的 UiThreadDispatcher 负责，Provider 自身不要跨线程调用 COM。
    /// - 任何异常都不得穿透到键盘钩子或 PowerPoint 消息循环，统一返回失败结果。
    /// - 新增一种命令来源时，只需新增 Provider 并注册到 <see cref="ProviderRegistry"/>，
    ///   快捷键引擎不需要改动（规划 §13 工程原则 1、2）。
    /// </summary>
    public interface ICommandProvider
    {
        /// <summary>稳定标识，见 <see cref="CommandProviders"/>。</summary>
        string ProviderId { get; }

        /// <summary>界面显示名。</summary>
        string DisplayName { get; }

        /// <summary>本 Provider 是否负责执行该命令。</summary>
        bool CanHandle(CommandDefinition command);

        /// <summary>执行前验证（命令是否存在、第三方对象是否可用等）。</summary>
        CommandValidationResult Validate(CommandDefinition command, CommandContext context);

        /// <summary>执行命令。</summary>
        CommandExecutionResult Execute(CommandDefinition command, CommandContext context);
    }
}
