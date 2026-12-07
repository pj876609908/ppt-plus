using System;
using System.Globalization;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Office.Layout
{
    /// <summary>
    /// 基础排版增强（规划 §6）。
    ///
    /// 实现原则：
    /// - 对象之间的对齐/分布优先用 ShapeRange.Align / Distribute，复用 PowerPoint 原生行为；
    /// - 相对页面的定位、等宽等高用对象模型做几何计算，因为原生 Align 的 RelativeTo
    ///   语义依赖版式边界，无法保证"不改变宽高"这类明确要求（§6.1）。
    /// - 所有方法只在 PowerPoint UI 线程调用，且都不抛出异常，统一返回 CommandResult。
    /// </summary>
    public sealed class LayoutEngine
    {
        private const string LogSource = "Layout";
        private readonly PowerPointSession _session;

        /// <summary>微调步长（磅），由设置项 nudgeStepPoints 注入。</summary>
        public float NudgeStepPoints { get; set; }

        public LayoutEngine(PowerPointSession session)
        {
            _session = session;
            NudgeStepPoints = 1f;
        }

        // ---------------- A01–A06：对象间对齐 ----------------

        public CommandResult AlignShapes(int alignCmd, string label)
        {
            ShapeRangeInfo info = _session.GetSelectedShapes();
            if (info == null || info.Count < 2)
                return CommandResult.Fail(label, "需要选中至少 2 个对象。");

            try
            {
                // RelativeTo = msoFalse：对象之间对齐，而不是对齐到版式边界
                info.Range.Align(alignCmd, PptEnums.msoFalse);
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "{0} 个对象已{1}。", info.Count, label));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }

        // ---------------- A07–A08：分布 ----------------

        public CommandResult DistributeShapes(int distributeCmd, string label)
        {
            ShapeRangeInfo info = _session.GetSelectedShapes();
            if (info == null || info.Count < 3)
                return CommandResult.Fail(label, "分布需要选中至少 3 个对象（2 个对象无中间间距可分）。");

            try
            {
                info.Range.Distribute(distributeCmd, PptEnums.msoFalse);
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "{0} 个对象已{1}。", info.Count, label));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }

        // ---------------- A09–A10：页面居中 ----------------

        public CommandResult CenterOnSlide(bool horizontal, bool vertical, string label)
        {
            ShapeRangeInfo info = _session.GetSelectedShapes();
            if (info == null || info.Count < 1)
                return CommandResult.Fail(label, "需要选中至少 1 个对象。");

            float slideW, slideH;
            _session.GetSlideSize(out slideW, out slideH);
            if (slideW <= 0f || slideH <= 0f)
                return CommandResult.Fail(label, "无法读取幻灯片尺寸。");

            try
            {
                foreach (ShapeBox box in info.Shapes)
                {
                    // §6.1：页面居中不得改变对象原有宽高——只调整 Left / Top
                    if (horizontal) box.Shape.Left = (slideW - box.Width) / 2f;
                    if (vertical) box.Shape.Top = (slideH - box.Height) / 2f;
                }
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "{0} 个对象已{1}。", info.Shapes.Count, label));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }

        // ---------------- 贴页面边缘 ----------------

        public CommandResult AlignToSlideEdge(string edge, string label)
        {
            ShapeRangeInfo info = _session.GetSelectedShapes();
            if (info == null || info.Count < 1)
                return CommandResult.Fail(label, "需要选中至少 1 个对象。");

            float slideW, slideH;
            _session.GetSlideSize(out slideW, out slideH);
            if (slideW <= 0f || slideH <= 0f)
                return CommandResult.Fail(label, "无法读取幻灯片尺寸。");

            try
            {
                foreach (ShapeBox box in info.Shapes)
                {
                    switch (edge)
                    {
                        case "left": box.Shape.Left = 0f; break;
                        case "right": box.Shape.Left = slideW - box.Width; break;
                        case "top": box.Shape.Top = 0f; break;
                        case "bottom": box.Shape.Top = slideH - box.Height; break;
                        default: return CommandResult.Fail(label, "未知的边缘方向：" + edge);
                    }
                }
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "{0} 个对象已{1}。", info.Shapes.Count, label));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }

        // ---------------- A11–A12：等宽 / 等高 ----------------

        /// <summary>
        /// 统一尺寸。参考对象采用确定性规则：ShapeRange 中的首个对象（§6.1）。
        /// PowerPoint 修改 Width/Height 时以左上角为基准，因此位置（Left/Top）保持不变，
        /// 满足 §6.1"等宽、等高默认只修改尺寸，不改变对象位置"。
        /// 注意：对已旋转的形状，Width/Height 表示外接框尺寸，行为可能与预期有偏差。
        /// </summary>
        public CommandResult EqualSize(bool applyWidth, bool applyHeight, string label)
        {
            ShapeRangeInfo info = _session.GetSelectedShapes();
            if (info == null || info.Count < 2)
                return CommandResult.Fail(label, "需要选中至少 2 个对象。");

            ShapeBox reference = info.Shapes[0];
            float targetW = reference.Width;
            float targetH = reference.Height;
            if (targetW <= 0f && applyWidth) return CommandResult.Fail(label, "参考对象宽度无效。");
            if (targetH <= 0f && applyHeight) return CommandResult.Fail(label, "参考对象高度无效。");

            try
            {
                int changed = 0;
                for (int i = 1; i < info.Shapes.Count; i++)
                {
                    ShapeBox box = info.Shapes[i];
                    if (applyWidth) box.Shape.Width = targetW;
                    if (applyHeight) box.Shape.Height = targetH;
                    changed++;
                }
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "已按首个对象 \"{0}\" 的尺寸统一 {1} 个对象（{2:F1} x {3:F1} 磅）。",
                    reference.Name, changed, targetW, targetH));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }

        // ---------------- 微调 ----------------

        public CommandResult Nudge(float deltaX, float deltaY, string label)
        {
            ShapeRangeInfo info = _session.GetSelectedShapes();
            if (info == null || info.Count < 1)
                return CommandResult.Fail(label, "需要选中至少 1 个对象。");

            float step = NudgeStepPoints;
            if (step <= 0f) step = 1f;

            try
            {
                foreach (ShapeBox box in info.Shapes)
                {
                    if (deltaX != 0f) box.Shape.Left = box.Left + deltaX * step;
                    if (deltaY != 0f) box.Shape.Top = box.Top + deltaY * step;
                }
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "{0} 个对象移动 {1:F1} 磅。", info.Shapes.Count, step));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }

        // ---------------- 全选本页形状 ----------------

        public CommandResult SelectAllShapes(string label)
        {
            try
            {
                dynamic slide = _session.GetViewSlide();
                if (slide == null)
                    return CommandResult.Fail(label, "无法取得当前视图的幻灯片。");

                dynamic shapes = slide.Shapes;
                int count = Convert.ToInt32(shapes.Count, CultureInfo.InvariantCulture);
                if (count <= 0)
                    return CommandResult.Fail(label, "当前幻灯片没有形状。");

                // Shapes.Range() 无参调用返回本页全部形状
                dynamic range = shapes.Range();
                range.Select();
                return CommandResult.Ok(label, string.Format(CultureInfo.InvariantCulture,
                    "已选中本页 {0} 个形状。", count));
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, label + " 失败", ex);
                return CommandResult.Fail(label, "执行失败：" + ex.Message);
            }
        }
    }
}
