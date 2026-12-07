using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Office.Layout;

namespace PPTShortcutMaster.Office
{
    /// <summary>
    /// 统一命令执行入口（规划 §3.1 命令层 / 执行适配层）。
    ///
    /// 按 ExecutionType 分派：
    ///   Mso       -> CommandBars.ExecuteMso
    ///   Interop   -> LayoutEngine（对象模型几何计算）
    ///   Custom    -> LayoutEngine 中的插件自有功能
    ///   Composite -> 顺序执行 SubCommands
    ///
    /// 本类只在 PowerPoint UI 线程被调用。
    /// </summary>
    public sealed class CommandExecutor
    {
        private const string LogSource = "Exec";

        private readonly PowerPointSession _session;
        private readonly CommandRegistry _registry;
        private readonly LayoutEngine _layout;
        private readonly Dictionary<string, Func<CommandResult>> _handlers =
            new Dictionary<string, Func<CommandResult>>(StringComparer.OrdinalIgnoreCase);

        public CommandExecutor(PowerPointSession session, CommandRegistry registry)
        {
            _session = session;
            _registry = registry;
            _layout = new LayoutEngine(session);
            RegisterHandlers();
        }

        public LayoutEngine Layout { get { return _layout; } }

        public float NudgeStepPoints
        {
            get { return _layout.NudgeStepPoints; }
            set { _layout.NudgeStepPoints = value; }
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

        /// <summary>
        /// 覆盖度自检：找出命令库里声明为 Interop/Custom/Composite 但没有实现的命令。
        /// 命令库与处理器分离维护，容易漂移，因此在启动和测试中都要检查。
        /// </summary>
        public List<string> FindUnhandledCommandIds()
        {
            List<string> missing = new List<string>();
            if (_registry == null) return missing;
            foreach (CommandDefinition c in _registry.All)
            {
                if (c.ExecutionType == ExecutionType.Interop || c.ExecutionType == ExecutionType.Custom)
                {
                    if (!_handlers.ContainsKey(c.Id)) missing.Add(c.Id);
                }
                else if (c.ExecutionType == ExecutionType.Composite)
                {
                    if (c.SubCommands == null || c.SubCommands.Count == 0) missing.Add(c.Id);
                }
                else if (c.ExecutionType == ExecutionType.Mso)
                {
                    if (string.IsNullOrWhiteSpace(c.IdMso)) missing.Add(c.Id);
                }
            }
            return missing;
        }

        public CommandResult ExecuteById(string commandId)
        {
            CommandDefinition cmd = _registry != null ? _registry.Get(commandId) : null;
            if (cmd == null)
                return CommandResult.Fail(commandId ?? "(null)", "命令库中不存在该命令。");
            return Execute(cmd);
        }

        public CommandResult Execute(CommandDefinition cmd)
        {
            if (cmd == null) return CommandResult.Fail("(null)", "命令为空。");

            if (!_session.IsConnected)
                return CommandResult.Fail(cmd.Id, "PowerPoint 会话不可用。");

            try
            {
                switch (cmd.ExecutionType)
                {
                    case ExecutionType.Interop:
                    case ExecutionType.Custom:
                        return ExecuteLocal(cmd);

                    case ExecutionType.Mso:
                        return ExecuteMso(cmd);

                    case ExecutionType.Composite:
                        return ExecuteComposite(cmd);

                    default:
                        return CommandResult.Fail(cmd.Id, "未知的执行方式：" + cmd.ExecutionType);
                }
            }
            catch (Exception ex)
            {
                // 绝不让异常穿透到 PowerPoint 消息循环或键盘钩子
                LogService.Instance.Error(LogSource, "执行命令 " + cmd.Id + " 时发生未处理异常", ex);
                return CommandResult.Fail(cmd.Id, "未处理异常：" + ex.Message);
            }
        }

        private CommandResult ExecuteLocal(CommandDefinition cmd)
        {
            Func<CommandResult> handler;
            if (!_handlers.TryGetValue(cmd.Id, out handler))
                return CommandResult.Fail(cmd.Id, "该命令尚未实现处理器（命令库与执行器不同步）。");
            return handler();
        }

        private CommandResult ExecuteMso(CommandDefinition cmd)
        {
            if (string.IsNullOrWhiteSpace(cmd.IdMso))
                return CommandResult.Fail(cmd.Id, "命令缺少 idMso。");

            // 可用性检查只用于诊断：某些命令即使 GetEnabledMso 返回 false 也能执行，
            // 因此不作为硬性拦截条件，实际结果以 ExecuteMso 为准（规划 §5.2 Conditional）。
            bool enabled;
            string enabledError;
            bool known = _session.TryGetEnabledMso(cmd.IdMso, out enabled, out enabledError);
            if (!known)
            {
                LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                    "命令 {0} 的 idMso \"{1}\" 无法通过 GetEnabledMso 查询：{2}",
                    cmd.Id, cmd.IdMso, enabledError));
                return CommandResult.Fail(cmd.Id, string.Format(CultureInfo.InvariantCulture,
                    "idMso \"{0}\" 在当前 Office 版本无效（{1}）。请用命令扫描工具重新验证。",
                    cmd.IdMso, enabledError));
            }
            if (!enabled)
            {
                LogService.Instance.Debug(LogSource, string.Format(CultureInfo.InvariantCulture,
                    "命令 {0} (idMso={1}) 当前上下文报告为不可用，仍尝试执行。", cmd.Id, cmd.IdMso));
            }

            string error;
            if (_session.ExecuteMso(cmd.IdMso, out error))
                return CommandResult.Ok(cmd.Id, "已执行内置命令 " + cmd.IdMso + "（" + cmd.Name + "）。");

            return CommandResult.Fail(cmd.Id, error);
        }

        private CommandResult ExecuteComposite(CommandDefinition cmd)
        {
            if (cmd.SubCommands == null || cmd.SubCommands.Count == 0)
                return CommandResult.Fail(cmd.Id, "组合命令没有子命令。");

            List<string> failures = new List<string>();
            int ok = 0;
            foreach (string subId in cmd.SubCommands)
            {
                CommandResult r = ExecuteById(subId);
                if (r.Success) ok++;
                else failures.Add(subId + "：" + r.Message);
            }

            if (failures.Count == 0)
                return CommandResult.Ok(cmd.Id, string.Format(CultureInfo.InvariantCulture,
                    "组合命令完成（{0} 步）。", ok));

            return CommandResult.Fail(cmd.Id, string.Format(CultureInfo.InvariantCulture,
                "组合命令部分失败（成功 {0} 步）：{1}", ok, string.Join(" | ", failures.ToArray())));
        }
    }
}
