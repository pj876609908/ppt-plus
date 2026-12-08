using System;
using System.Collections.Generic;
using System.Globalization;

namespace PPTShortcutMaster.Core.Context
{
    /// <summary>
    /// PowerPoint 当前操作上下文（规划 §7.2）。
    /// 低级键盘钩子必须在按键传递前决定是否拦截，无法等待 COM 查询结果，
    /// 因此该状态由 PowerPoint UI 线程周期性探测并缓存，钩子线程只读缓存。
    /// </summary>
    public enum ContextState
    {
        /// <summary>上下文不可用或已过期——此时一律放行按键，不执行自定义命令。</summary>
        Unknown = 0,
        /// <summary>没有打开的演示文稿。</summary>
        NoPresentation = 1,
        /// <summary>正在放映。</summary>
        SlideShow = 2,
        /// <summary>前台是模态对话框。</summary>
        ModalDialog = 3,
        /// <summary>正在编辑文本（占位符/文本框内光标）。</summary>
        TextEditing = 4,
        /// <summary>选中了多个形状。</summary>
        MultipleShapes = 5,
        /// <summary>选中了单个形状。</summary>
        SingleShape = 6,
        /// <summary>在幻灯片缩略图/大纲中选中了幻灯片。</summary>
        SlideSelected = 7,
        /// <summary>普通视图但没有任何选择。</summary>
        NoSelection = 8
    }

    /// <summary>上下文位掩码，用于命令声明"允许在哪些上下文中执行"。</summary>
    [Flags]
    public enum ContextMask : uint
    {
        None = 0,
        NoPresentation = 1 << 0,
        SlideShow = 1 << 1,
        ModalDialog = 1 << 2,
        TextEditing = 1 << 3,
        MultipleShapes = 1 << 4,
        SingleShape = 1 << 5,
        SlideSelected = 1 << 6,
        NoSelection = 1 << 7,
        /// <summary>上下文未知时也允许执行（仅用于极安全的命令）。</summary>
        Unknown = 1 << 30,

        ShapeSelected = SingleShape | MultipleShapes,
        /// <summary>任意可编辑状态（不含放映与模态对话框）。</summary>
        Editing = TextEditing | SingleShape | MultipleShapes | SlideSelected | NoSelection,
        Any = NoPresentation | SlideShow | ModalDialog | TextEditing |
              MultipleShapes | SingleShape | SlideSelected | NoSelection | Unknown
    }

    public static class ContextMaskExtensions
    {
        public static ContextMask ToMask(this ContextState state)
        {
            switch (state)
            {
                case ContextState.NoPresentation: return ContextMask.NoPresentation;
                case ContextState.SlideShow: return ContextMask.SlideShow;
                case ContextState.ModalDialog: return ContextMask.ModalDialog;
                case ContextState.TextEditing: return ContextMask.TextEditing;
                case ContextState.MultipleShapes: return ContextMask.MultipleShapes;
                case ContextState.SingleShape: return ContextMask.SingleShape;
                case ContextState.SlideSelected: return ContextMask.SlideSelected;
                case ContextState.NoSelection: return ContextMask.NoSelection;
                default: return ContextMask.Unknown;
            }
        }

        /// <summary>解析 commands.json 里的 contexts 数组，兼容 "ShapeSelected"、"Any" 等组合名。</summary>
        public static ContextMask Parse(IEnumerable<string> names)
        {
            ContextMask mask = ContextMask.None;
            if (names == null) return mask;
            foreach (string raw in names)
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                ContextMask parsed;
                if (Enum.TryParse(raw.Trim(), true, out parsed)) mask |= parsed;
            }
            return mask;
        }

        public static List<string> ToNames(ContextMask mask)
        {
            List<string> names = new List<string>();
            if ((mask & ContextMask.Unknown) == ContextMask.Unknown) names.Add("Unknown");
            if ((mask & ContextMask.NoPresentation) == ContextMask.NoPresentation) names.Add("NoPresentation");
            if ((mask & ContextMask.SlideShow) == ContextMask.SlideShow) names.Add("SlideShow");
            if ((mask & ContextMask.ModalDialog) == ContextMask.ModalDialog) names.Add("ModalDialog");
            if ((mask & ContextMask.TextEditing) == ContextMask.TextEditing) names.Add("TextEditing");
            if ((mask & ContextMask.MultipleShapes) == ContextMask.MultipleShapes) names.Add("MultipleShapes");
            if ((mask & ContextMask.SingleShape) == ContextMask.SingleShape) names.Add("SingleShape");
            if ((mask & ContextMask.SlideSelected) == ContextMask.SlideSelected) names.Add("SlideSelected");
            if ((mask & ContextMask.NoSelection) == ContextMask.NoSelection) names.Add("NoSelection");
            return names;
        }

        public static string Describe(ContextState state)
        {
            switch (state)
            {
                case ContextState.NoPresentation: return "无打开的演示文稿";
                case ContextState.SlideShow: return "幻灯片放映中";
                case ContextState.ModalDialog: return "模态对话框打开";
                case ContextState.TextEditing: return "正在编辑文本";
                case ContextState.MultipleShapes: return "选中多个对象";
                case ContextState.SingleShape: return "选中单个对象";
                case ContextState.SlideSelected: return "选中幻灯片";
                case ContextState.NoSelection: return "无选择";
                default: return "上下文未知";
            }
        }
    }

    /// <summary>
    /// 由 PowerPoint UI 线程生成的上下文快照。不可变，可安全地被钩子线程读取。
    /// 使用引用类型而不是 struct，是为了能放进 volatile 字段并保证读取的原子性。
    /// </summary>
    public sealed class HostContextSnapshot
    {
        public static readonly HostContextSnapshot Unavailable =
            new HostContextSnapshot(ContextState.Unknown, 0, 0, DateTime.MinValue);

        public HostContextSnapshot(ContextState state, int selectedShapeCount, int openPresentations, DateTime capturedAtUtc)
        {
            State = state;
            SelectedShapeCount = selectedShapeCount;
            OpenPresentations = openPresentations;
            CapturedAtUtc = capturedAtUtc;
        }

        public ContextState State { get; private set; }
        public int SelectedShapeCount { get; private set; }
        public int OpenPresentations { get; private set; }
        public DateTime CapturedAtUtc { get; private set; }

        public bool IsStale(TimeSpan maxAge)
        {
            if (CapturedAtUtc == DateTime.MinValue) return true;
            return DateTime.UtcNow - CapturedAtUtc > maxAge;
        }
    }

    /// <summary>
    /// 钩子线程在每次按键时组装的完整判定输入。
    /// Win32 部分（前台窗口归属、模态判断）由钩子线程实时取得，开销极低；
    /// COM 部分来自缓存快照。
    /// </summary>
    public struct KeyContext
    {
        public HostContextSnapshot Host;
        /// <summary>前台窗口属于本 PowerPoint 进程。多实例场景下每个实例只在自己的窗口前台时响应。</summary>
        public bool ForegroundIsHost;
        /// <summary>前台窗口是带 owner 的对话框窗口。</summary>
        public bool ForegroundIsModal;
        /// <summary>用户暂停了监听。</summary>
        public bool ListeningPaused;
        /// <summary>
        /// QAT 等命令正在注入模拟按键。此时钩子必须原样放行且不做匹配，
        /// 否则注入的 Alt/KeyTip 会再次命中快捷键造成递归（2.0 规划 §6）。
        /// </summary>
        public bool SyntheticInputActive;

        /// <summary>上下文快照允许的最大年龄，超过即视为不可信。</summary>
        public static readonly TimeSpan MaxSnapshotAge = TimeSpan.FromMilliseconds(1500);

        public ContextState EffectiveState
        {
            get
            {
                if (ListeningPaused) return ContextState.Unknown;
                if (!ForegroundIsHost) return ContextState.Unknown;
                if (ForegroundIsModal) return ContextState.ModalDialog;
                if (Host == null || Host.IsStale(MaxSnapshotAge)) return ContextState.Unknown;
                return Host.State;
            }
        }

        /// <summary>上下文是否明确到足以执行自定义命令。不明确时一律放行（规划 §7.2）。</summary>
        public bool IsContextReliable
        {
            get
            {
                if (!ForegroundIsHost || ListeningPaused) return false;
                return ForegroundIsModal || (Host != null && !Host.IsStale(MaxSnapshotAge));
            }
        }
    }
}
