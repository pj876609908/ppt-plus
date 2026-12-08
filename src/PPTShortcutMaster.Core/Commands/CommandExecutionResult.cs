using System;
using System.Globalization;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>
    /// Provider 的执行结果（规划 §4.1）。Core 层不引用 Office，因此用它作为
    /// 统一返回类型；Office 侧的 <c>CommandResult</c> 在 <c>CommandExecutor</c> 里转换。
    /// </summary>
    public sealed class CommandExecutionResult
    {
        public string CommandId { get; set; }
        public string ProviderId { get; set; }
        public bool Success { get; set; }
        public string Message { get; set; }
        /// <summary>执行耗时（毫秒），用于诊断与 UI 提示。</summary>
        public long ElapsedMs { get; set; }

        /// <summary>失败时的异常类型（不含堆栈），仅用于诊断日志。</summary>
        public string FailureKind { get; set; }

        public static CommandExecutionResult Ok(string commandId, string providerId, string message)
        {
            return new CommandExecutionResult
            {
                CommandId = commandId,
                ProviderId = providerId,
                Success = true,
                Message = message ?? string.Empty
            };
        }

        public static CommandExecutionResult Fail(string commandId, string providerId, string message)
        {
            return new CommandExecutionResult
            {
                CommandId = commandId,
                ProviderId = providerId,
                Success = false,
                Message = message ?? string.Empty
            };
        }

        public static CommandExecutionResult FromException(string commandId, string providerId, Exception ex)
        {
            return new CommandExecutionResult
            {
                CommandId = commandId,
                ProviderId = providerId,
                Success = false,
                FailureKind = ex != null ? ex.GetType().Name : "Exception",
                Message = ex != null ? ex.Message : "未知异常"
            };
        }

        public override string ToString()
        {
            return string.Format(CultureInfo.InvariantCulture, "{0} [{1}] {2}: {3}",
                Success ? "OK" : "FAIL", ProviderId, CommandId, Message);
        }
    }

    /// <summary>Provider 的执行前验证结果（规划 §4.1）。</summary>
    public sealed class CommandValidationResult
    {
        public bool Ok { get; set; }
        public bool Skipped { get; set; }
        public string Message { get; set; }

        public static CommandValidationResult Valid()
        {
            return new CommandValidationResult { Ok = true, Message = string.Empty };
        }

        public static CommandValidationResult Invalid(string message)
        {
            return new CommandValidationResult { Ok = false, Message = message ?? string.Empty };
        }

        /// <summary>无法验证（例如缺少运行时对象），但允许继续尝试执行。</summary>
        public static CommandValidationResult Unknown(string message)
        {
            return new CommandValidationResult { Ok = true, Skipped = true, Message = message ?? string.Empty };
        }
    }
}
