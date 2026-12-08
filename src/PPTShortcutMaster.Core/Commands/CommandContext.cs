using System;
using PPTShortcutMaster.Core.Context;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>
    /// 执行一条命令时的上下文（规划 §4.1）。与 <see cref="ContextState"/> 不同，
    /// 这里携带的是「执行阶段」可用的信息：选中数量、打开文稿数、是否模态等。
    ///
    /// Provider 只能依赖本类，不直接读取 UI；Office 侧的 Provider 由构造函数注入
    /// <c>PowerPointSession</c>，因此本类保持纯逻辑、可单元测试。
    /// </summary>
    public sealed class CommandContext
    {
        public CommandContext()
        {
            State = ContextState.Unknown;
            SelectedShapeCount = 0;
            OpenPresentations = 0;
        }

        public CommandContext(ContextState state, int selectedShapeCount, int openPresentations)
        {
            State = state;
            SelectedShapeCount = selectedShapeCount < 0 ? 0 : selectedShapeCount;
            OpenPresentations = openPresentations;
        }

        public ContextState State { get; private set; }
        public int SelectedShapeCount { get; private set; }
        public int OpenPresentations { get; private set; }

        public bool IsModalDialog { get { return State == ContextState.ModalDialog; } }
        public bool IsSlideShow { get { return State == ContextState.SlideShow; } }

        /// <summary>没有可用上下文时的占位值。Provider 应据此给出「无法验证/执行」而不是假设。</summary>
        public static CommandContext Unknown
        {
            get { return new CommandContext(ContextState.Unknown, 0, 0); }
        }

        /// <summary>由上下文快照构造。快照为空时返回 Unknown。</summary>
        public static CommandContext FromSnapshot(HostContextSnapshot snapshot)
        {
            if (snapshot == null) return Unknown;
            return new CommandContext(snapshot.State, snapshot.SelectedShapeCount, snapshot.OpenPresentations);
        }

        /// <summary>把钩子线程看到的「前台是模态框」合并进来（规划 §7.2）。</summary>
        public CommandContext WithForegroundModal(bool modal)
        {
            if (!modal) return this;
            return new CommandContext(ContextState.ModalDialog, SelectedShapeCount, OpenPresentations);
        }
    }
}
