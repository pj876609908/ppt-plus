using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Providers;
using PPTShortcutMaster.Office.Layout;

namespace PPTShortcutMaster.Office.Execution
{
    /// <summary>
    /// 插件内置功能 Provider（2.0 规划 §4.3）。
    /// 直接复用 1.x 的 LayoutEngine 与处理器表，保证旧命令执行结果不变。
    /// </summary>
    public sealed class InternalCommandProvider : ICommandProvider
    {
        private const string LogSource = "Provider/Internal";

        private readonly PowerPointSession _session;
        private readonly LayoutEngine _layout;
        private readonly Dictionary<string, Func<CommandResult>> _handlers =
            new Dictionary<string, Func<CommandResult>>(StringComparer.OrdinalIgnoreCase);

        public InternalCommandProvider(PowerPointSession session)
        {
            _session = session;
            _layout = new LayoutEngine(session);
            RegisterHandlers();
        }

        public string ProviderId { get { return CommandProviders.Internal; } }
        public string DisplayName { get { return "插件内置功能"; } }

        public LayoutEngine Layout { get { return _layout; } }

        public float NudgeStepPoints
        {
            get { return _layout.NudgeStepPoints; }
            set { _layout.NudgeStepPoints = value; }
        }

        public bool CanHandle(CommandDefinition command)
        {
            if (command == null) return false;
            // 组合命令由 CompositeCommandProvider 负责；即便它的 ProviderId 也是 internal，
            // 也不能在这里抢先接走，否则会被判成「没有处理器」。
            if (command.ExecutionType == ExecutionType.Composite) return false;
            if (string.Equals(command.ProviderId, ProviderId, StringComparison.OrdinalIgnoreCase)) return true;
            return command.ExecutionType == ExecutionType.Interop || command.ExecutionType == ExecutionType.Custom;
        }

        public bool HasHandler(string commandId)
        {
            return !string.IsNullOrEmpty(commandId) && _handlers.ContainsKey(commandId);
        }

        public IEnumerable<string> HandlerIds { get { return _handlers.Keys; } }

        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            if (!_handlers.ContainsKey(command.Id))
                return CommandValidationResult.Invalid("该命令尚未实现处理器（命令库与执行器不同步）。");

            if (context != null && context.State != ContextState.Unknown)
            {
                string shapeReason;
                if (!command.CheckShapeCount(context.SelectedShapeCount, out shapeReason))
                    return CommandValidationResult.Invalid(shapeReason);
            }
            return CommandValidationResult.Valid();
        }

        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            Func<CommandResult> handler;
            if (command == null || !_handlers.TryGetValue(command.Id, out handler))
                return CommandExecutionResult.Fail(command != null ? command.Id : "(null)",
                    ProviderId, "该命令尚未实现处理器。");

            try
            {
                CommandResult result = handler();
                if (result == null)
                    return CommandExecutionResult.Fail(command.Id, ProviderId, "执行器未返回结果。");
                if (result.Success)
                    return CommandExecutionResult.Ok(command.Id, ProviderId, result.Message);
                return CommandExecutionResult.Fail(command.Id, ProviderId, result.Message);
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "执行内置命令 " + command.Id + " 异常", ex);
                return CommandExecutionResult.FromException(command.Id, ProviderId, ex);
            }
        }

        private void RegisterHandlers()
        {
            // A01–A06 对象间对齐
            _handlers["align_left"] = () => _layout.AlignShapes(PptEnums.msoAlignLefts, "左对齐");
            _handlers["align_right"] = () => _layout.AlignShapes(PptEnums.msoAlignRights, "右对齐");
            _handlers["align_top"] = () => _layout.AlignShapes(PptEnums.msoAlignTops, "顶端对齐");
            _handlers["align_bottom"] = () => _layout.AlignShapes(PptEnums.msoAlignBottoms, "底端对齐");
            _handlers["align_center_horizontal"] = () => _layout.AlignShapes(PptEnums.msoAlignCenters, "水平居中");
            _handlers["align_center_vertical"] = () => _layout.AlignShapes(PptEnums.msoAlignMiddles, "垂直居中");

            // A07–A08 分布
            _handlers["distribute_horizontal"] = () => _layout.DistributeShapes(PptEnums.msoDistributeHorizontally, "横向分布");
            _handlers["distribute_vertical"] = () => _layout.DistributeShapes(PptEnums.msoDistributeVertically, "纵向分布");

            // A09–A10 页面居中
            _handlers["center_on_slide_horizontal"] = () => _layout.CenterOnSlide(true, false, "页面水平居中");
            _handlers["center_on_slide_vertical"] = () => _layout.CenterOnSlide(false, true, "页面垂直居中");

            // A11–A12 等宽等高
            _handlers["equal_width"] = () => _layout.EqualSize(true, false, "等宽");
            _handlers["equal_height"] = () => _layout.EqualSize(false, true, "等高");
            _handlers["equal_size"] = () => _layout.EqualSize(true, true, "等宽等高");

            // 贴页面边缘
            _handlers["align_to_slide_left"] = () => _layout.AlignToSlideEdge("left", "靠左到页面边缘");
            _handlers["align_to_slide_right"] = () => _layout.AlignToSlideEdge("right", "靠右到页面边缘");
            _handlers["align_to_slide_top"] = () => _layout.AlignToSlideEdge("top", "靠上到页面边缘");
            _handlers["align_to_slide_bottom"] = () => _layout.AlignToSlideEdge("bottom", "靠下到页面边缘");

            // 微调
            _handlers["nudge_left"] = () => _layout.Nudge(-1f, 0f, "向左微调");
            _handlers["nudge_right"] = () => _layout.Nudge(1f, 0f, "向右微调");
            _handlers["nudge_up"] = () => _layout.Nudge(0f, -1f, "向上微调");
            _handlers["nudge_down"] = () => _layout.Nudge(0f, 1f, "向下微调");

            // 自定义功能
            _handlers["select_all_shapes"] = () => _layout.SelectAllShapes("选中本页全部形状");
        }
    }

    /// <summary>
    /// PowerPoint 原生命令 Provider（2.0 规划 §4.2）。
    /// 执行方式仍是 <c>CommandBars.ExecuteMso</c>；可用性查询只用于诊断，
    /// 不作为硬性拦截（某些命令即使 GetEnabledMso 返回 false 也能执行）。
    /// </summary>
    public sealed class OfficeCommandProvider : ICommandProvider
    {
        private const string LogSource = "Provider/Office";
        private readonly PowerPointSession _session;

        public OfficeCommandProvider(PowerPointSession session)
        {
            _session = session;
        }

        public string ProviderId { get { return CommandProviders.Office; } }
        public string DisplayName { get { return "PowerPoint 原生命令"; } }

        public bool CanHandle(CommandDefinition command)
        {
            if (command == null) return false;
            if (string.Equals(command.ProviderId, ProviderId, StringComparison.OrdinalIgnoreCase)) return true;
            return command.ExecutionType == ExecutionType.Mso;
        }

        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            if (string.IsNullOrWhiteSpace(command.IdMso))
                return CommandValidationResult.Invalid("命令缺少 idMso。");

            if (_session == null || !_session.IsConnected)
                return CommandValidationResult.Invalid("PowerPoint 会话不可用。");

            bool enabled;
            string error;
            bool known = _session.TryGetEnabledMso(command.IdMso, out enabled, out error);
            if (!known)
                return CommandValidationResult.Invalid(string.Format(CultureInfo.InvariantCulture,
                    "idMso \"{0}\" 在当前 Office 版本无效（{1}）。请用命令扫描工具重新验证。",
                    command.IdMso, error));

            if (!enabled)
                LogService.Instance.Debug(LogSource,
                    "命令 " + command.Id + " (" + command.IdMso + ") 当前上下文报告为不可用，仍尝试执行。");
            return CommandValidationResult.Valid();
        }

        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandExecutionResult.Fail("(null)", ProviderId, "命令为空。");
            if (_session == null || !_session.IsConnected)
                return CommandExecutionResult.Fail(command.Id, ProviderId, "PowerPoint 会话不可用。");

            string error;
            if (_session.ExecuteMso(command.IdMso, out error))
                return CommandExecutionResult.Ok(command.Id, ProviderId,
                    "已执行内置命令 " + command.IdMso + "（" + command.Name + "）。");
            return CommandExecutionResult.Fail(command.Id, ProviderId, error);
        }
    }

    /// <summary>
    /// 组合命令 Provider（2.0 规划 §4.3：保留 Composite）。
    /// 子命令通过执行器递归分派，因此可以是 Office / 内置 / 第三方命令的任意组合。
    /// </summary>
    public sealed class CompositeCommandProvider : ICommandProvider
    {
        private readonly CommandRegistry _registry;
        private readonly Func<string, CommandExecutionResult> _resolve;

        public CompositeCommandProvider(CommandRegistry registry, Func<string, CommandExecutionResult> resolve)
        {
            _registry = registry;
            _resolve = resolve;
        }

        public string ProviderId { get { return CommandProviders.Composite; } }
        public string DisplayName { get { return "组合命令"; } }

        public bool CanHandle(CommandDefinition command)
        {
            return command != null && command.ExecutionType == ExecutionType.Composite;
        }

        public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandValidationResult.Invalid("命令为空。");
            if (command.SubCommands == null || command.SubCommands.Count == 0)
                return CommandValidationResult.Invalid("组合命令没有子命令。");
            if (_registry == null) return CommandValidationResult.Valid();

            List<string> missing = new List<string>();
            foreach (string id in command.SubCommands)
                if (string.IsNullOrWhiteSpace(id) || _registry.Get(id.Trim()) == null) missing.Add(id);
            if (missing.Count > 0)
                return CommandValidationResult.Invalid("组合命令引用了不存在的子命令：" +
                                                        string.Join(", ", missing.ToArray()));
            return CommandValidationResult.Valid();
        }

        public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
        {
            if (command == null) return CommandExecutionResult.Fail("(null)", ProviderId, "命令为空。");
            if (_resolve == null)
                return CommandExecutionResult.Fail(command.Id, ProviderId, "组合命令解析器不可用。");

            List<string> failures = new List<string>();
            int ok = 0;
            foreach (string subId in command.SubCommands)
            {
                CommandExecutionResult r = _resolve(subId);
                if (r != null && r.Success) ok++;
                else failures.Add(subId + "：" + (r != null ? r.Message : "无结果"));
            }

            if (failures.Count == 0)
                return CommandExecutionResult.Ok(command.Id, ProviderId,
                    string.Format(CultureInfo.InvariantCulture, "组合命令完成（{0} 步）。", ok));
            return CommandExecutionResult.Fail(command.Id, ProviderId,
                string.Format(CultureInfo.InvariantCulture, "组合命令部分失败（成功 {0} 步）：{1}",
                    ok, string.Join(" | ", failures.ToArray())));
        }
    }
}
