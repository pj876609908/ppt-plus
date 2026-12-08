using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Automation;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Office.External
{
    /// <summary>扫描到的一个功能区按钮。</summary>
    public sealed class UiaButtonInfo
    {
        public string Name { get; set; }
        public string AutomationId { get; set; }
        public string HelpText { get; set; }
        public bool Enabled { get; set; }
        public double Top { get; set; }
        public double Left { get; set; }

        public override string ToString()
        {
            return Name + (Enabled ? string.Empty : "（当前不可用）");
        }
    }

    /// <summary>一次功能区扫描的结果。</summary>
    public sealed class UiaScanResult
    {
        public UiaScanResult()
        {
            Buttons = new List<UiaButtonInfo>();
        }

        public bool Success { get; set; }
        public string TabName { get; set; }
        public string Error { get; set; }
        public List<UiaButtonInfo> Buttons { get; set; }
    }

    /// <summary>
    /// 功能区 UI Automation 助手（2.0.1）。
    ///
    /// 适用场景：第三方插件没有公开 COM Automation Object，按钮也不在 QAT，
    /// 但按钮确实显示在功能区里。UIA 可以按「选项卡名 + 按钮名」找到它并 Invoke，
    /// 等价于用户用鼠标点一下。
    ///
    /// 限制（必须如实告知）：
    /// - 只能操作**当前可见**的按钮；折叠功能区的按钮、需要先打开下拉菜单的项、上下文选项卡
    ///   在扫描时可能看不到。
    /// - 按钮名由 Office/插件提供，可能因语言、版本、主题变化；绑定失效时重新扫描即可。
    /// - UIA Invoke 会触发插件自己的回调，若该按钮会弹模态对话框，PowerPoint 会被该对话框占用，
    ///   这与用户手点完全一样，不是本插件能控制的。
    /// </summary>
    public static class UiaRibbonAutomation
    {
        private const string LogSource = "UiaRibbon";

        /// <summary>扫描当前选中的功能区选项卡，返回可见按钮。</summary>
        public static UiaScanResult ScanCurrentTab()
        {
            UiaScanResult result = new UiaScanResult();
            IntPtr frame;
            string error;
            if (!TryGetFrame(out frame, out error))
            {
                result.Error = error;
                return result;
            }

            try
            {
                AutomationElement root = AutomationElement.FromHandle(frame);
                if (root == null)
                {
                    result.Error = "无法取得 PowerPoint 功能区 UI Automation 根元素。";
                    return result;
                }

                // 窗口较窄时功能区会把后面的组收进溢出菜单，扫描会漏按钮。
                // 扫描是显式用户操作，先最大化再读，保证清单完整。
                if (!IsZoomed(frame))
                {
                    ShowWindow(frame, SW_MAXIMIZE);
                    Thread.Sleep(350);
                }

                string tabName;
                if (!TryGetSelectedTab(root, out tabName, out error))
                {
                    result.Error = error;
                    return result;
                }

                result.TabName = tabName;
                double frameTop = root.Current.BoundingRectangle.Top;
                List<UiaButtonInfo> buttons = CollectRibbonButtons(root, frameTop);
                result.Buttons = buttons;
                result.Success = true;
                LogService.Instance.Info(LogSource,
                    "扫描功能区选项卡「" + tabName + "」：可见按钮 " + buttons.Count + " 个。");
                return result;
            }
            catch (Exception ex)
            {
                result.Error = "扫描功能区失败：" + ex.Message;
                LogService.Instance.Warning(LogSource, result.Error, ex);
                return result;
            }
        }

        /// <summary>选中指定选项卡，然后查找并点击按钮。必须在 PowerPoint UI 线程调用。</summary>
        public static bool TryInvoke(
            string tabName,
            string buttonName,
            string automationId,
            out string error)
        {
            error = null;
            IntPtr frame;
            if (!TryGetFrame(out frame, out error)) return false;

            try
            {
                AutomationElement root = AutomationElement.FromHandle(frame);
                if (root == null)
                {
                    error = "无法取得 PowerPoint 功能区 UI Automation 根元素。";
                    return false;
                }

                if (!string.IsNullOrWhiteSpace(tabName))
                {
                    string tabError;
                    if (!TrySelectTab(root, tabName, out tabError))
                    {
                        error = tabError;
                        return false;
                    }
                }

                AutomationElement button;
                if (!TryFindButton(root, tabName, buttonName, automationId, out button, out error))
                {
                    // 窗口窄/功能区溢出时按钮会不可见；最大化后重试一次。
                    if (!IsZoomed(frame))
                    {
                        ShowWindow(frame, SW_MAXIMIZE);
                        Thread.Sleep(450);
                        root = AutomationElement.FromHandle(frame);
                        if (root != null &&
                            TryFindButton(root, tabName, buttonName, automationId, out button, out error))
                        {
                            // 继续执行
                        }
                        else
                        {
                            error = (error ?? string.Empty) +
                                    " 已尝试最大化 PowerPoint，仍找不到；请确认功能区已展开、该选项卡未被插件隐藏。";
                            return false;
                        }
                    }
                    else
                    {
                        return false;
                    }
                }

                Exception invokeError;
                if (!TryInvokeElement(button, out invokeError))
                {
                    error = "找到按钮「" + buttonName + "」，但 UIA Invoke 失败：" +
                            (invokeError != null ? invokeError.Message : "未知原因");
                    return false;
                }

                LogService.Instance.Info(LogSource,
                    "已通过 UIA 点击「" + (tabName ?? "当前选项卡") + " / " + buttonName + "」。");
                return true;
            }
            catch (Exception ex)
            {
                error = "UIA 点击失败：" + ex.Message;
                LogService.Instance.Warning(LogSource, error, ex);
                return false;
            }
        }

        /// <summary>UIA 名称里 Office 会插入零宽字符（每个汉字之间），必须清掉才能稳定匹配。</summary>
        public static string NormalizeName(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            StringBuilder sb = new StringBuilder(value.Length);
            foreach (char c in value)
            {
                if (c == '\u200B' || c == '\u200C' || c == '\u200D' || c == '\uFEFF' || c == '\u00AD')
                    continue;
                sb.Append(c == '\u00A0' ? ' ' : c);
            }
            return sb.ToString().Trim();
        }

        // ---------------- 内部实现 ----------------

        private static List<UiaButtonInfo> CollectRibbonButtons(AutomationElement root, double frameTop)
        {
            List<UiaButtonInfo> result = new List<UiaButtonInfo>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            AutomationElementCollection all = root.FindAll(
                TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));
            foreach (AutomationElement element in all)
            {
                try
                {
                    AutomationElement.AutomationElementInformation c = element.Current;
                    if (c.IsOffscreen) continue;
                    string name = NormalizeName(c.Name);
                    if (name.Length == 0) continue;

                    System.Windows.Rect rect = c.BoundingRectangle;
                    if (rect.IsEmpty || rect.Height <= 0) continue;
                    // 只取功能区内容区：排除标题栏/QAT（顶部 40px）与任务窗格/底部状态栏。
                    double relativeTop = rect.Top - frameTop;
                    if (relativeTop < 40 || relativeTop > 300) continue;
                    // 关键过滤：只保留真正位于“下层功能区”容器里的按钮。
                    // 这样可以排除任务窗格（MsoCommandBarDock）、文件选项卡、批注等
                    // 同处顶部区域但不属于当前选项卡的按钮。
                    if (!IsInRibbonContent(element)) continue;

                    string key = name + "|" + (c.AutomationId ?? string.Empty);
                    if (!seen.Add(key)) continue;

                    UiaButtonInfo info = new UiaButtonInfo();
                    info.Name = name;
                    info.AutomationId = c.AutomationId ?? string.Empty;
                    info.Enabled = c.IsEnabled;
                    info.Top = rect.Top;
                    info.Left = rect.Left;
                    info.HelpText = c.HelpText ?? string.Empty;
                    result.Add(info);
                }
                catch (ElementNotAvailableException)
                {
                    // 功能区重绘时元素会失效，跳过即可
                }
                catch (Exception)
                {
                    // 单个控件读取失败不影响整体扫描
                }
            }

            result.Sort(delegate(UiaButtonInfo a, UiaButtonInfo b)
            {
                int top = a.Top.CompareTo(b.Top);
                return top != 0 ? top : a.Left.CompareTo(b.Left);
            });
            return result;
        }

        private static bool IsInRibbonContent(AutomationElement element)
        {
            AutomationElement current = element;
            for (int depth = 0; depth < 12 && current != null; depth++)
            {
                try
                {
                    AutomationElement.AutomationElementInformation c = current.Current;
                    if (string.Equals(c.ClassName, "NetUIPanViewer", StringComparison.Ordinal) &&
                        (c.Name ?? string.Empty).IndexOf("功能区", StringComparison.Ordinal) >= 0)
                        return true;
                    if (string.Equals(c.ClassName, "MsoCommandBarDock", StringComparison.Ordinal) ||
                        string.Equals(c.ClassName, "PPTFrameClass", StringComparison.Ordinal))
                        return false;
                }
                catch { return false; }
                current = TreeWalker.ControlViewWalker.GetParent(current);
            }
            return false;
        }

        private static bool TryGetSelectedTab(AutomationElement root, out string tabName, out string error)
        {
            tabName = null;
            error = null;
            try
            {
                AutomationElementCollection tabs = root.FindAll(
                    TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem));
                foreach (AutomationElement tab in tabs)
                {
                    try
                    {
                        SelectionItemPattern pattern = tab.GetCurrentPattern(SelectionItemPattern.Pattern)
                                                      as SelectionItemPattern;
                        if (pattern != null && pattern.Current.IsSelected)
                        {
                            tabName = NormalizeName(tab.Current.Name);
                            return true;
                        }
                    }
                    catch (Exception) { }
                }
                error = "没有找到当前选中的功能区选项卡。请确认 PowerPoint 主窗口已显示功能区。";
                return false;
            }
            catch (Exception ex)
            {
                error = "读取功能区选项卡失败：" + ex.Message;
                return false;
            }
        }

        private static bool TrySelectTab(AutomationElement root, string tabName, out string error)
        {
            error = null;
            string target = NormalizeName(tabName);
            try
            {
                AutomationElementCollection tabs = root.FindAll(
                    TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem));
                foreach (AutomationElement tab in tabs)
                {
                    if (!NameEquals(tab.Current.Name, target)) continue;
                    try
                    {
                        SelectionItemPattern pattern = tab.GetCurrentPattern(SelectionItemPattern.Pattern)
                                                      as SelectionItemPattern;
                        if (pattern == null)
                        {
                            error = "选项卡「" + target + "」不支持 SelectionItemPattern，无法切换。";
                            return false;
                        }
                        if (!pattern.Current.IsSelected) pattern.Select();
                        // 给功能区一点时间把按钮绘制出来
                        Thread.Sleep(180);
                        return true;
                    }
                    catch (Exception ex)
                    {
                        error = "切换到选项卡「" + target + "」失败：" + ex.Message;
                        return false;
                    }
                }
                error = "功能区中找不到选项卡「" + target + "」。请确认该插件已加载，且选项卡名称未变化。";
                return false;
            }
            catch (Exception ex)
            {
                error = "读取功能区选项卡失败：" + ex.Message;
                return false;
            }
        }

        private static bool TryFindButton(
            AutomationElement root,
            string tabName,
            string buttonName,
            string automationId,
            out AutomationElement button,
            out string error)
        {
            button = null;
            error = null;
            string targetName = NormalizeName(buttonName);
            string targetId = (automationId ?? string.Empty).Trim();

            // 功能区刚切换/重绘时按钮可能晚一两帧出现，重试两次。
            for (int attempt = 0; attempt < 3; attempt++)
            {
                try
                {
                    AutomationElementCollection all = root.FindAll(
                        TreeScope.Descendants,
                        new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));
                    foreach (AutomationElement element in all)
                    {
                        AutomationElement.AutomationElementInformation c;
                        try { c = element.Current; } catch { continue; }
                        if (c.IsOffscreen) continue;
                        if (!IsInRibbonContent(element)) continue;

                        bool idMatch = targetId.Length > 0 &&
                                       string.Equals(c.AutomationId, targetId, StringComparison.Ordinal);
                        bool nameMatch = targetName.Length > 0 &&
                                         NameEquals(c.Name, targetName);
                        if (!idMatch && !nameMatch) continue;

                        System.Windows.Rect rect = c.BoundingRectangle;
                        if (rect.IsEmpty || rect.Height <= 0) continue;

                        if (!c.IsEnabled)
                        {
                            error = "按钮「" + (targetName.Length > 0 ? targetName : targetId) +
                                    "」当前是灰色不可用状态。请先在 PowerPoint 中选中合适的内容再试。";
                            return false;
                        }

                        button = element;
                        return true;
                    }
                }
                catch (Exception ex)
                {
                    error = "查找按钮失败：" + ex.Message;
                    return false;
                }
                Thread.Sleep(120);
            }

            error = "在当前功能区中找不到按钮「" + (targetName.Length > 0 ? targetName : targetId) +
                    "」。可能该插件的选项卡名称/按钮名已变化，请重新扫描。" +
                    (string.IsNullOrWhiteSpace(tabName) ? string.Empty : "（选项卡：" + tabName + "）");
            return false;
        }

        private static bool NameEquals(string actual, string expected)
        {
            string a = NormalizeName(actual);
            string b = NormalizeName(expected);
            return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        }

        private static bool TryInvokeElement(AutomationElement element, out Exception error)
        {
            error = null;
            try
            {
                InvokePattern invoke = element.GetCurrentPattern(InvokePattern.Pattern) as InvokePattern;
                if (invoke != null)
                {
                    invoke.Invoke();
                    return true;
                }
            }
            catch (Exception ex)
            {
                error = ex;
            }

            // 不使用 LegacyIAccessiblePattern：Office 的 Ribbon 按钮在 net48 的
            // UIAutomationClient 参考程序集里没有该类，且实际都支持 InvokePattern。
            return false;
        }

        private static bool TryGetFrame(out IntPtr frame, out string error)
        {
            frame = IntPtr.Zero;
            error = null;
            uint ownPid = (uint)Process.GetCurrentProcess().Id;
            IntPtr foreground = GetForegroundWindow();
            IntPtr found = IntPtr.Zero;

            EnumWindows(delegate(IntPtr hWnd, IntPtr lParam)
            {
                uint pid;
                GetWindowThreadProcessId(hWnd, out pid);
                if (pid != ownPid || !IsWindowVisible(hWnd)) return true;
                StringBuilder cls = new StringBuilder(256);
                GetClassName(hWnd, cls, cls.Capacity);
                if (!string.Equals(cls.ToString(), "PPTFrameClass", StringComparison.Ordinal)) return true;
                if (found == IntPtr.Zero) found = hWnd;
                if (hWnd == foreground) found = hWnd;
                return true;
            }, IntPtr.Zero);

            frame = found;
            if (frame == IntPtr.Zero)
            {
                error = "找不到 PowerPoint 主窗口（PPTFrameClass）。请确认 PowerPoint 正在运行且窗口未隐藏。";
                return false;
            }
            return true;
        }

        // ---------------- Win32 ----------------

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsZoomed(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int SW_MAXIMIZE = 3;

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder className, int maxCount);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    }
}
