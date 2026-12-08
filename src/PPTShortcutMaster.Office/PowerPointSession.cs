using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;

namespace PPTShortcutMaster.Office
{
    /// <summary>一个形状的几何快照（单位：磅）。读取一次后缓存，避免重复 IDispatch 往返。</summary>
    public sealed class ShapeBox
    {
        public dynamic Shape;
        public float Left;
        public float Top;
        public float Width;
        public float Height;
        public string Name;
        /// <summary>是否为占位符/表格等无法直接改尺寸的类型（尽力而为判断）。</summary>
        public bool Resizable = true;

        public float Right { get { return Left + Width; } }
        public float Bottom { get { return Top + Height; } }
        public float CenterX { get { return Left + Width / 2f; } }
        public float CenterY { get { return Top + Height / 2f; } }

        public override string ToString()
        {
            return string.Format(CultureInfo.InvariantCulture,
                "{0} [{1:F1},{2:F1} {3:F1}x{4:F1}]", Name, Left, Top, Width, Height);
        }
    }

    /// <summary>当前选中的形状集合快照。</summary>
    public sealed class ShapeRangeInfo
    {
        public dynamic Range;                       // PowerPoint.ShapeRange COM 对象
        public List<ShapeBox> Shapes = new List<ShapeBox>();
        public int Count { get { return Shapes.Count; } }
        public bool IsValid { get { return Range != null && Shapes.Count > 0; } }
    }

    /// <summary>
    /// PowerPoint COM 会话包装。
    ///
    /// 全部通过 dynamic 晚期绑定访问对象模型：
    /// - 本机没有 Office PIA，且 PIA 会把程序集绑定固定到特定 Office 版本；
    /// - 晚期绑定跨版本更稳，代价是没有编译期检查——因此所有调用都包了异常处理，
    ///   并在失败时返回可读原因，而不是让异常穿透到键盘钩子或 PowerPoint 消息循环。
    /// </summary>
    public sealed class PowerPointSession
    {
        private readonly object _application;

        public PowerPointSession(object application)
        {
            _application = application;
        }

        public dynamic App { get { return _application; } }

        public bool IsConnected { get { return _application != null; } }

        public string GetVersion()
        {
            try
            {
                dynamic app = _application;
                return Convert.ToString(app.Version, CultureInfo.InvariantCulture);
            }
            catch { return "unknown"; }
        }

        public string GetBuild()
        {
            try
            {
                dynamic app = _application;
                return Convert.ToString(app.Build, CultureInfo.InvariantCulture);
            }
            catch { return "unknown"; }
        }

        public string GetName()
        {
            try
            {
                dynamic app = _application;
                return Convert.ToString(app.Name, CultureInfo.InvariantCulture);
            }
            catch { return "unknown"; }
        }

        // ---------------- 窗口 / 演示文稿 ----------------

        public int GetPresentationCount()
        {
            try
            {
                dynamic app = _application;
                return Convert.ToInt32(app.Presentations.Count, CultureInfo.InvariantCulture);
            }
            catch { return 0; }
        }

        public int GetSlideShowWindowCount()
        {
            try
            {
                dynamic app = _application;
                return Convert.ToInt32(app.SlideShowWindows.Count, CultureInfo.InvariantCulture);
            }
            catch { return 0; }
        }

        public dynamic GetActiveWindow()
        {
            try
            {
                dynamic app = _application;
                return app.ActiveWindow;
            }
            catch { return null; }
        }

        public dynamic GetActivePresentation()
        {
            try
            {
                dynamic app = _application;
                return app.ActivePresentation;
            }
            catch { return null; }
        }

        /// <summary>幻灯片尺寸（磅）。失败时返回 (0,0)。</summary>
        public void GetSlideSize(out float width, out float height)
        {
            width = 0f;
            height = 0f;
            try
            {
                dynamic pres = GetActivePresentation();
                if (pres == null) return;
                width = Convert.ToSingle(pres.PageSetup.SlideWidth, CultureInfo.InvariantCulture);
                height = Convert.ToSingle(pres.PageSetup.SlideHeight, CultureInfo.InvariantCulture);
            }
            catch { }
        }

        // ---------------- 选择状态 ----------------

        /// <summary>PpSelectionType；无法读取时返回 -1。</summary>
        public int GetSelectionType()
        {
            try
            {
                dynamic window = GetActiveWindow();
                if (window == null) return -1;
                return Convert.ToInt32(window.Selection.Type, CultureInfo.InvariantCulture);
            }
            catch { return -1; }
        }

        /// <summary>
        /// 取得当前选中的形状集合快照。
        /// 仅在选择类型为 ppSelectionShapes / ppSelectionText 时可用，其余情况返回 null。
        /// </summary>
        public ShapeRangeInfo GetSelectedShapes()
        {
            int selType = GetSelectionType();
            if (selType != PptEnums.ppSelectionShapes && selType != PptEnums.ppSelectionText)
                return null;

            try
            {
                dynamic window = GetActiveWindow();
                if (window == null) return null;

                dynamic range = window.Selection.ShapeRange;
                int count = Convert.ToInt32(range.Count, CultureInfo.InvariantCulture);
                if (count <= 0) return null;

                ShapeRangeInfo info = new ShapeRangeInfo();
                info.Range = range;

                for (int i = 1; i <= count; i++)
                {
                    try
                    {
                        dynamic shape = range[i];
                        ShapeBox box = new ShapeBox();
                        box.Shape = shape;
                        box.Left = ToSingle(shape.Left);
                        box.Top = ToSingle(shape.Top);
                        box.Width = ToSingle(shape.Width);
                        box.Height = ToSingle(shape.Height);
                        box.Name = SafeString(shape.Name);
                        info.Shapes.Add(box);
                    }
                    catch
                    {
                        // 个别形状读不到几何信息（例如某些占位符状态），跳过但不整体失败
                    }
                }
                return info.Shapes.Count > 0 ? info : null;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>当前视图中的幻灯片对象；失败返回 null。</summary>
        public dynamic GetViewSlide()
        {
            try
            {
                dynamic window = GetActiveWindow();
                if (window == null) return null;
                return window.View.Slide;
            }
            catch { return null; }
        }

        // ---------------- 原生命令 ----------------

        /// <summary>执行内置 Ribbon 命令。</summary>
        public bool ExecuteMso(string idMso, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(idMso))
            {
                error = "idMso 为空。";
                return false;
            }
            try
            {
                dynamic app = _application;
                app.CommandBars.ExecuteMso(idMso);
                return true;
            }
            catch (COMException ex)
            {
                error = string.Format(CultureInfo.InvariantCulture,
                    "ExecuteMso(\"{0}\") 失败 (0x{1:X8})：{2}", idMso, ex.ErrorCode, ex.Message);
                return false;
            }
            catch (Exception ex)
            {
                error = "ExecuteMso(\"" + idMso + "\") 失败：" + ex.Message;
                return false;
            }
        }

        /// <summary>
        /// 查询 idMso 是否有效及当前是否可用。
        /// 无效 ID 会抛 COMException——这正是判断"该 idMso 是否存在"的可靠手段，
        /// 因为 Office 没有提供枚举 idMso 的公开 API（规划 §2.2、§5.3）。
        /// </summary>
        public bool TryGetEnabledMso(string idMso, out bool enabled, out string error)
        {
            enabled = false;
            error = null;
            if (string.IsNullOrWhiteSpace(idMso))
            {
                error = "idMso 为空。";
                return false;
            }
            try
            {
                dynamic app = _application;
                object result = app.CommandBars.GetEnabledMso(idMso);
                enabled = Convert.ToBoolean(result, CultureInfo.InvariantCulture);
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        /// <summary>取内置控件图标的 IPictureDisp；失败返回 null。供界面显示命令图标。</summary>
        public object TryGetImageMso(string idMso, int width, int height)
        {
            try
            {
                dynamic app = _application;
                return app.CommandBars.GetImageMso(idMso, width, height);
            }
            catch
            {
                return null;
            }
        }

        // ---------------- 第三方扩展：QAT 与 COM（2.0 规划 §4.4、§4.5）----------------

        /// <summary>
        /// 尝试在 PowerPoint 的 CommandBars 中按文字查找控件（QAT 验证的 best-effort 依据）。
        ///
        /// 必须如实说明能力边界：Office **没有**公开枚举 QAT 按钮及其 KeyTip 的 API。
        /// 第三方加载项通过 Ribbon 添加的按钮通常也不在 CommandBars 里。因此这里只能
        /// 在能枚举到的范围内做「标签是否还在」的检查；找不到不代表绑定一定失效，
        /// 找到则说明按钮仍存在。调用方应把「无法枚举」降级为提示而不是硬失败。
        /// </summary>
        public bool TryFindCommandBarControlByCaption(string caption, out string foundCaption)
        {
            foundCaption = null;
            if (string.IsNullOrWhiteSpace(caption) || !IsConnected) return false;
            string needle = caption.Trim();
            try
            {
                dynamic app = _application;
                dynamic bars = app.CommandBars;
                int barCount = Convert.ToInt32(bars.Count, CultureInfo.InvariantCulture);
                // 上限刻意很小：这是执行路径上的 COM 枚举，遍历过多会让 PowerPoint UI 卡顿。
                // QAT 验证本来就是 best-effort，宁可不完整也不能拖慢按键。
                if (barCount > 50) barCount = 50;
                for (int i = 1; i <= barCount; i++)
                {
                    dynamic bar;
                    try { bar = bars[i]; } catch { continue; }
                    dynamic controls;
                    try { controls = bar.Controls; } catch { continue; }
                    int controlCount;
                    try { controlCount = Convert.ToInt32(controls.Count, CultureInfo.InvariantCulture); }
                    catch { continue; }
                    if (controlCount > 100) controlCount = 100;
                    for (int j = 1; j <= controlCount; j++)
                    {
                        try
                        {
                            dynamic ctl = controls[j];
                            string cap = SafeString(ctl.Caption);
                            string tip = SafeString(ctl.TooltipText);
                            string tag = SafeString(ctl.Tag);
                            if (ContainsIgnoreCase(cap, needle) || ContainsIgnoreCase(tip, needle) || ContainsIgnoreCase(tag, needle))
                            {
                                foundCaption = string.IsNullOrEmpty(cap) ? tip : cap;
                                return true;
                            }
                        }
                        catch { }
                    }
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>当前能否枚举 CommandBars（用于区分「没找到」与「无法检查」）。</summary>
        public bool CanEnumerateCommandBars()
        {
            try
            {
                dynamic app = _application;
                dynamic bars = app.CommandBars;
                return Convert.ToInt32(bars.Count, CultureInfo.InvariantCulture) > 0;
            }
            catch { return false; }
        }

        /// <summary>第三方 COM 加载项的信息快照。</summary>
        public sealed class ComAddInInfo
        {
            public string ProgId { get; set; }
            public string Description { get; set; }
            public bool Connected { get; set; }
            public bool ExposesAutomationObject { get; set; }
            public string Error { get; set; }
        }

        /// <summary>列出当前 PowerPoint 已注册的 COM 加载项（含未连接的）。</summary>
        public List<ComAddInInfo> GetComAddIns()
        {
            List<ComAddInInfo> result = new List<ComAddInInfo>();
            if (!IsConnected) return result;
            try
            {
                dynamic app = _application;
                dynamic addIns = app.COMAddIns;
                int count = Convert.ToInt32(addIns.Count, CultureInfo.InvariantCulture);
                if (count > 500) count = 500;
                for (int i = 1; i <= count; i++)
                {
                    ComAddInInfo info = new ComAddInInfo();
                    try
                    {
                        dynamic ai = addIns[i];
                        info.ProgId = SafeString(ai.ProgID);
                        info.Description = SafeString(ai.Description);
                        try { info.Connected = Convert.ToBoolean(ai.Connect, CultureInfo.InvariantCulture); }
                        catch { info.Connected = false; }
                        if (info.Connected)
                        {
                            try
                            {
                                object obj = ai.Object;
                                info.ExposesAutomationObject = obj != null;
                            }
                            catch (Exception ex)
                            {
                                info.ExposesAutomationObject = false;
                                info.Error = ex.Message;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        info.Error = ex.Message;
                    }
                    if (!string.IsNullOrEmpty(info.ProgId)) result.Add(info);
                }
            }
            catch (Exception)
            {
                // COMAddIns 集合不可用时返回空；调用方据此给出「无法发现」而不是崩溃
            }
            return result;
        }

        /// <summary>
        /// 取得第三方加载项公开的 Automation Object。
        /// 优先走 <c>COMAddIn.Object</c>（Office 官方公开的加载项自动化入口），
        /// 失败时才退回 <c>Type.GetTypeFromProgID</c>（可能创建独立实例，需在诊断里说明）。
        /// </summary>
        public object TryGetComAddInAutomationObject(string progId, out string error)
        {
            error = null;
            if (!IsConnected)
            {
                error = "PowerPoint 会话不可用。";
                return null;
            }
            if (string.IsNullOrWhiteSpace(progId))
            {
                error = "ProgID 为空。";
                return null;
            }

            try
            {
                dynamic app = _application;
                dynamic addIns = app.COMAddIns;
                int count = Convert.ToInt32(addIns.Count, CultureInfo.InvariantCulture);
                for (int i = 1; i <= count; i++)
                {
                    dynamic ai;
                    try { ai = addIns[i]; } catch { continue; }
                    string id = SafeString(ai.ProgID);
                    if (!string.Equals(id, progId.Trim(), StringComparison.OrdinalIgnoreCase)) continue;

                    bool connected;
                    try { connected = Convert.ToBoolean(ai.Connect, CultureInfo.InvariantCulture); }
                    catch { connected = false; }
                    if (!connected)
                    {
                        error = "加载项 " + id + " 当前未加载（COMAddIns.Connect = false）。请先在「文件 → 选项 → 加载项」中启用它。";
                        return null;
                    }
                    try
                    {
                        object obj = ai.Object;
                        if (obj == null)
                        {
                            error = "加载项 " + id + " 已加载，但没有公开 Automation Object（COMAddIn.Object 为 null）。" +
                                    "请改用 QAT 方式绑定该插件的按钮。";
                            return null;
                        }
                        return obj;
                    }
                    catch (Exception ex)
                    {
                        error = "读取加载项 " + id + " 的 Automation Object 失败：" + ex.Message;
                        return null;
                    }
                }
                error = "没有找到 ProgID 为 " + progId + " 的 COM 加载项。";
                return null;
            }
            catch (Exception ex)
            {
                error = "枚举 COM 加载项失败：" + ex.Message;
                return null;
            }
        }

        private static bool ContainsIgnoreCase(string text, string needle)
        {
            return !string.IsNullOrEmpty(text) &&
                   text.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        // ---------------- 工具 ----------------

        private static float ToSingle(object value)
        {
            try { return Convert.ToSingle(value, CultureInfo.InvariantCulture); }
            catch { return 0f; }
        }

        private static string SafeString(object value)
        {
            try { return Convert.ToString(value, CultureInfo.InvariantCulture); }
            catch { return string.Empty; }
        }
    }
}
