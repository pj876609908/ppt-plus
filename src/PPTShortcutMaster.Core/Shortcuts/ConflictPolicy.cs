namespace PPTShortcutMaster.Core.Shortcuts
{
    /// <summary>
    /// 冲突处理策略（2.0 规划 §3.4）。
    ///
    /// 同一个组合键可能同时被 PowerPoint 原生、Windows 或第三方插件占用。
    /// 本策略描述**用户希望插件怎么做**，而不是冲突检测结果本身：
    /// </summary>
    public enum ConflictPolicy
    {
        /// <summary>
        /// 放行：插件不拦截该组合键，交给宿主/系统处理。
        /// 绑定仍然保留（便于以后改回），但快捷键不会执行命令。
        /// </summary>
        PassThrough = 0,

        /// <summary>
        /// 覆盖：插件拦截该组合键并执行自己的命令，原生功能不再触发。
        /// 检测到 PowerPoint 原生冲突时不再要求确认。
        /// </summary>
        Replace = 1,

        /// <summary>
        /// 按上下文：默认策略。只有命令声明的上下文满足时才拦截，
        /// 其余情况放行（与 1.x 行为一致）。
        /// </summary>
        Contextual = 2
    }
}
