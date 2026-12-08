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
        public string ControlType { get; set; }
        /// <summary>目标按钮/菜单项名称（菜单项时是子项名，顶层时与 Name 相同）。</summary>
        public string ButtonName { get; set; }
        /// <summary>SplitButton/菜单的顶层锚点名称；普通按钮为空。</summary>
        public string AnchorName { get; set; }
        /// <summary>子菜单路径；顶层按钮为空。</summary>
        public string MenuPath { get; set; }
        /// <summary>button / upper / lower / menuItem。</summary>
        public string ClickPart { get; set; }
        /// <summary>功能简介，优先取 UIA HelpText，否则按路径生成。</summary>
        public string Description { get; set; }

        public override string ToString()
        {
            return (string.IsNullOrEmpty(MenuPath) ? Name : AnchorName + " / " + MenuPath) +
                   (Enabled ? string.Empty : "（当前不可用）");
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
                // 子菜单/弹出菜单由「插件 Ribbon 清单」静态读取；
                // UIA 扫描只负责当前可见、可可靠 Invoke 的顶层按钮。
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

        /// <summary>
        /// 按 UiaCommandConfig 执行：支持普通按钮、SplitButton 上半/下半、子菜单项。
        /// 必须在 PowerPoint UI 线程调用。
        /// </summary>
        public static bool TryInvoke(PPTShortcutMaster.Core.External.UiaCommandConfig config, out string error)
        {
            error = null;
            if (config == null)
            {
                error = "UIA 命令配置为空。";
                return false;
            }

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

                if (!string.IsNullOrWhiteSpace(config.TabName))
                {
                    string tabError;
                    if (!TrySelectTab(root, config.TabName, out tabError))
                    {
                        error = tabError;
                        return false;
                    }
                }

                ActivateFrame(frame);
                string clickPart = string.IsNullOrWhiteSpace(config.ClickPart) ? "button" : config.ClickPart;
                string anchorName = string.IsNullOrWhiteSpace(config.AnchorName)
                    ? config.ButtonName
                    : config.AnchorName;

                // 普通顶层按钮
                if (string.IsNullOrWhiteSpace(config.MenuPath) && !string.Equals(clickPart, "upper", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(clickPart, "lower", StringComparison.OrdinalIgnoreCase))
                {
                    AutomationElement button;
                    if (!TryFindButton(root, config.TabName, config.ButtonName, config.AutomationId, out button, out error))
                        return false;
                    Exception invokeError;
                    if (!TryInvokeElement(button, out invokeError))
                    {
                        error = invokeError != null ? invokeError.Message : "UIA Invoke 失败。";
                        return false;
                    }
                    LogService.Instance.Info(LogSource, "已通过 UIA 点击「" + config.TabName + " / " + config.ButtonName + "」。");
                    return true;
                }

                // SplitButton 上半/下半，或菜单项
                AutomationElement anchor = FindAnchor(root, anchorName, clickPart);
                if (anchor == null)
                {
                    error = "找不到顶层按钮「" + anchorName + "」。请重新扫描。";
                    return false;
                }

                AutomationElement part = anchor;
                if (string.Equals(clickPart, "upper", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(clickPart, "lower", StringComparison.OrdinalIgnoreCase))
                {
                    AutomationElement splitPart = FindSplitPart(anchor, string.Equals(clickPart, "upper", StringComparison.OrdinalIgnoreCase));
                    if (splitPart == null)
                    {
                        error = "「" + anchorName + "」找不到" + (clickPart == "upper" ? "上半部分" : "下半部分") + "。";
                        return false;
                    }
                    part = splitPart;
                }

                if (string.IsNullOrWhiteSpace(config.MenuPath))
                {
                    // 只点上半/下半，不点菜单项
                    ClickElement(part);
                    LogService.Instance.Info(LogSource, "已通过 UIA 点击「" + anchorName + "」的" +
                        (clickPart == "upper" ? "上半部分" : "下半部分") + "。");
                    return true;
                }

                System.Windows.Rect partRect = part.Current.BoundingRectangle;
                ClickElement(part);
                Thread.Sleep(380);

                AutomationElement item;
                if (!TryFindPopupItem(root, config.ButtonName, partRect.Top, out item, out error))
                {
                    ClosePopup(frame);
                    return false;
                }

                Exception itemError;
                if (!TryInvokeElement(item, out itemError))
                {
                    error = itemError != null ? itemError.Message : "菜单项 UIA Invoke 失败。";
                    ClosePopup(frame);
                    return false;
                }

                LogService.Instance.Info(LogSource,
                    "已通过 UIA 点击「" + anchorName + " / " + config.ButtonName + "」（" + clickPart + "）。");
                return true;
            }
            catch (Exception ex)
            {
                error = "UIA 点击失败：" + ex.Message;
                LogService.Instance.Warning(LogSource, error, ex);
                return false;
            }
        }

        private static AutomationElement FindAnchor(AutomationElement root, string anchorName, string clickPart)
        {
            string target = NormalizeName(anchorName);
            foreach (ControlType type in new[] { ControlType.SplitButton, ControlType.MenuItem, ControlType.Button })
            {
                AutomationElementCollection all = root.FindAll(
                    TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, type));
                foreach (AutomationElement element in all)
                {
                    try
                    {
                        if (element.Current.IsOffscreen) continue;
                        if (!NameEquals(element.Current.Name, target)) continue;
                        if (type != ControlType.SplitButton && IsInsideSplitButton(element)) continue;
                        return element;
                    }
                    catch { }
                }
            }
            return null;
        }

        private static bool TryFindPopupItem(
            AutomationElement root,
            string itemName,
            double anchorTop,
            out AutomationElement item,
            out string error)
        {
            item = null;
            error = null;
            string target = NormalizeName(itemName);
            for (int attempt = 0; attempt < 3; attempt++)
            {
                AutomationElementCollection all = root.FindAll(TreeScope.Descendants, Condition.TrueCondition);
                foreach (AutomationElement element in all)
                {
                    try
                    {
                        AutomationElement.AutomationElementInformation c = element.Current;
                        if (c.IsOffscreen) continue;
                        if (c.ControlType != ControlType.MenuItem && c.ControlType != ControlType.Button)
                            continue;
                        if (!IsPopupMenuItem(element)) continue;
                        System.Windows.Rect r = c.BoundingRectangle;
                        if (r.IsEmpty || r.Top < anchorTop - 8 || r.Top > anchorTop + 700) continue;
                        if (!NameEquals(c.Name, target)) continue;
                        if (!c.IsEnabled)
                        {
                            error = "菜单项「" + target + "」当前不可用。";
                            return false;
                        }
                        item = element;
                        return true;
                    }
                    catch { }
                }
                Thread.Sleep(150);
            }
            error = "在展开的菜单中找不到「" + target + "」。请重新扫描该菜单。";
            return false;
        }


        /// <summary>兼容旧调用：按选项卡 + 按钮名点击顶层按钮。</summary>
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
                    double relativeTop = rect.Top - frameTop;
                    if (relativeTop < 40 || relativeTop > 300) continue;
                    if (!IsInRibbonContent(element)) continue;

                    string key = name + "|" + (c.AutomationId ?? string.Empty);
                    if (!seen.Add(key)) continue;

                    UiaButtonInfo info = new UiaButtonInfo();
                    info.Name = name;
                    info.ButtonName = name;
                    info.AnchorName = string.Empty;
                    info.MenuPath = string.Empty;
                    info.ClickPart = "button";
                    info.ControlType = "button";
                    info.Description = !string.IsNullOrWhiteSpace(c.HelpText)
                        ? c.HelpText
                        : "「" + name + "」功能区按钮。";
                    info.AutomationId = c.AutomationId ?? string.Empty;
                    info.HelpText = c.HelpText ?? string.Empty;
                    info.Enabled = c.IsEnabled;
                    info.Top = rect.Top;
                    info.Left = rect.Left;
                    result.Add(info);
                }
                catch (ElementNotAvailableException) { }
                catch (Exception) { }
            }

            result.Sort(delegate(UiaButtonInfo a, UiaButtonInfo b)
            {
                int top = a.Top.CompareTo(b.Top);
                return top != 0 ? top : a.Left.CompareTo(b.Left);
            });
            return result;
        }

        private static List<UiaButtonInfo> CollectRibbonCommands(
            AutomationElement root,
            IntPtr frame,
            string tabName,
            double frameTop)
        {
            List<UiaButtonInfo> result = new List<UiaButtonInfo>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // SplitButton 单独处理：它内部有一个上半 Button 和一个下半 MenuItem。
            AutomationElementCollection splitButtons = root.FindAll(
                TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.SplitButton));
            foreach (AutomationElement split in splitButtons)
            {
                try
                {
                    if (split.Current.IsOffscreen || !IsInRibbonContent(split)) continue;
                    System.Windows.Rect sr = split.Current.BoundingRectangle;
                    if (sr.IsEmpty || sr.Top - frameTop < 40 || sr.Top - frameTop > 300) continue;

                    string anchor = NormalizeName(split.Current.Name);
                    if (anchor.Length == 0) continue;

                    AutomationElement upper = FindSplitPart(split, true);
                    AutomationElement lower = FindSplitPart(split, false);

                    if (upper != null)
                    {
                        List<UiaButtonInfo> upperItems = OpenAndCollect(
                            root, frame, upper, anchor, "upper", tabName);
                        if (upperItems.Count > 0)
                        {
                            AddRange(result, seen, upperItems);
                        }
                        else
                        {
                            AddRange(result, seen, new[]
                            {
                                MakeCommand(anchor, anchor, string.Empty, "upper", upper,
                                    "「" + anchor + "」上半部分：执行默认动作（下半部分是另一个菜单）。")
                            });
                        }
                    }

                    if (lower != null)
                    {
                        List<UiaButtonInfo> lowerItems = OpenAndCollect(
                            root, frame, lower, anchor, "lower", tabName);
                        if (lowerItems.Count > 0)
                        {
                            AddRange(result, seen, lowerItems);
                        }
                        else
                        {
                            AddRange(result, seen, new[]
                            {
                                MakeCommand(anchor, anchor, string.Empty, "lower", lower,
                                    "「" + anchor + "」下半部分：打开下拉菜单。")
                            });
                        }
                    }
                }
                catch (ElementNotAvailableException) { }
                catch (Exception ex)
                {
                    LogService.Instance.Debug(LogSource, "扫描 SplitButton 失败：" + ex.Message);
                }
            }

            // 普通按钮 + 顶层菜单（不在 SplitButton 内）。
            foreach (ControlType type in new[] { ControlType.Button, ControlType.MenuItem })
            {
                AutomationElementCollection all = root.FindAll(
                    TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, type));
                foreach (AutomationElement element in all)
                {
                    try
                    {
                        AutomationElement.AutomationElementInformation c = element.Current;
                        if (c.IsOffscreen || !IsInRibbonContent(element)) continue;
                        if (IsInsideSplitButton(element)) continue;
                        System.Windows.Rect r = c.BoundingRectangle;
                        if (r.IsEmpty || r.Height <= 0) continue;
                        double relativeTop = r.Top - frameTop;
                        if (relativeTop < 40 || relativeTop > 300) continue;

                        string name = NormalizeName(c.Name);
                        if (name.Length == 0) continue;

                        if (type == ControlType.MenuItem)
                        {
                            List<UiaButtonInfo> items = OpenAndCollect(root, frame, element, name, "button", tabName);
                            if (items.Count > 0)
                            {
                                AddRange(result, seen, items);
                                continue;
                            }
                        }

                        AddRange(result, seen, new[]
                        {
                            MakeCommand(name, name, string.Empty, "button", element,
                                "「" + tabName + "」选项卡上的" +
                                (type == ControlType.MenuItem ? "菜单按钮：" : "按钮：") + name)
                        });
                    }
                    catch (ElementNotAvailableException) { }
                    catch (Exception ex)
                    {
                        LogService.Instance.Debug(LogSource, "扫描功能区控件失败：" + ex.Message);
                    }
                }
            }

            result.Sort(delegate(UiaButtonInfo a, UiaButtonInfo b)
            {
                int top = a.Top.CompareTo(b.Top);
                return top != 0 ? top : a.Left.CompareTo(b.Left);
            });
            return result;
        }

        private static AutomationElement FindSplitPart(AutomationElement split, bool upper)
        {
            AutomationElement best = null;
            double bestTop = upper ? double.MaxValue : double.MinValue;
            AutomationElementCollection children = split.FindAll(
                TreeScope.Children, Condition.TrueCondition);
            foreach (AutomationElement child in children)
            {
                try
                {
                    ControlType type = child.Current.ControlType;
                    if (type != ControlType.Button && type != ControlType.MenuItem) continue;
                    System.Windows.Rect r = child.Current.BoundingRectangle;
                    if (r.IsEmpty || r.Height <= 0) continue;
                    if (upper)
                    {
                        if (r.Top < bestTop) { bestTop = r.Top; best = child; }
                    }
                    else
                    {
                        if (r.Top > bestTop) { bestTop = r.Top; best = child; }
                    }
                }
                catch { }
            }
            return best;
        }

        /// <summary>点开一个按钮/菜单，抓取弹出菜单项，然后关闭菜单。</summary>
        private static List<UiaButtonInfo> OpenAndCollect(
            AutomationElement root,
            IntPtr frame,
            AutomationElement anchor,
            string anchorName,
            string clickPart,
            string tabName)
        {
            List<UiaButtonInfo> result = new List<UiaButtonInfo>();
            try
            {
                ActivateFrame(frame);
                System.Windows.Rect anchorRect = anchor.Current.BoundingRectangle;
                if (anchorRect.IsEmpty) return result;

                ClickElement(anchor);
                Thread.Sleep(380);

                AutomationElementCollection menus = root.FindAll(
                    TreeScope.Descendants,
                    Condition.TrueCondition);
                HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (AutomationElement item in menus)
                {
                    try
                    {
                        AutomationElement.AutomationElementInformation c = item.Current;
                        if (c.IsOffscreen || string.IsNullOrEmpty(c.Name)) continue;
                        if (c.ControlType != ControlType.MenuItem && c.ControlType != ControlType.Button)
                            continue;
                        if (!IsPopupMenuItem(item)) continue;
                        System.Windows.Rect r = c.BoundingRectangle;
                        if (r.IsEmpty || r.Height <= 0) continue;
                        if (r.Top < anchorRect.Top - 8 || r.Top > anchorRect.Top + 700) continue;

                        string name = NormalizeName(c.Name);
                        if (name.Length == 0 || string.Equals(name, "更多选项", StringComparison.OrdinalIgnoreCase))
                            continue;
                        if (!seen.Add(name)) continue;

                        UiaButtonInfo info = MakeCommand(
                            anchorName + " / " + name,
                            name,
                            name,
                            clickPart,
                            item,
                            !string.IsNullOrWhiteSpace(c.HelpText)
                                ? c.HelpText
                                : "「" + anchorName + "」菜单中的项：" + name);
                        info.AnchorName = anchorName;
                        info.MenuPath = name;
                        info.ClickPart = clickPart;
                        result.Add(info);
                    }
                    catch (ElementNotAvailableException) { }
                    catch (Exception) { }
                }
            }
            catch (Exception ex)
            {
                LogService.Instance.Debug(LogSource, "展开菜单失败：" + anchorName + "：" + ex.Message);
            }
            finally
            {
                ClosePopup(frame);
            }
            return result;
        }

        private static bool IsPopupMenuItem(AutomationElement element)
        {
            try
            {
                string cls = element.Current.ClassName ?? string.Empty;
                if (cls.IndexOf("MenuItem", StringComparison.OrdinalIgnoreCase) >= 0) return true;
                AutomationElement parent = TreeWalker.ControlViewWalker.GetParent(element);
                for (int i = 0; i < 4 && parent != null; i++)
                {
                    string pcls = parent.Current.ClassName ?? string.Empty;
                    if (pcls.IndexOf("NetUIToolWindow", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        pcls.IndexOf("Menu", StringComparison.OrdinalIgnoreCase) >= 0)
                        return true;
                    parent = TreeWalker.ControlViewWalker.GetParent(parent);
                }
            }
            catch { }
            return false;
        }

        private static bool IsInsideSplitButton(AutomationElement element)
        {
            try
            {
                AutomationElement parent = TreeWalker.ControlViewWalker.GetParent(element);
                for (int i = 0; i < 4 && parent != null; i++)
                {
                    if (parent.Current.ControlType == ControlType.SplitButton) return true;
                    parent = TreeWalker.ControlViewWalker.GetParent(parent);
                }
            }
            catch { }
            return false;
        }

        private static UiaButtonInfo MakeCommand(
            string displayName,
            string buttonName,
            string menuPath,
            string clickPart,
            AutomationElement element,
            string description)
        {
            UiaButtonInfo info = new UiaButtonInfo();
            info.Name = displayName;
            info.ButtonName = buttonName; // ignored, kept for possible callers
            info.AnchorName = string.IsNullOrEmpty(menuPath) ? string.Empty : buttonName;
            info.MenuPath = menuPath;
            info.ClickPart = clickPart;
            info.Description = description;
            info.ControlType = clickPart;
            try
            {
                info.AutomationId = element.Current.AutomationId ?? string.Empty;
                info.HelpText = element.Current.HelpText ?? string.Empty;
                info.Enabled = element.Current.IsEnabled;
                System.Windows.Rect r = element.Current.BoundingRectangle;
                info.Top = r.Top;
                info.Left = r.Left;
            }
            catch { }
            return info;
        }

        private static void AddRange(List<UiaButtonInfo> target, HashSet<string> seen, IEnumerable<UiaButtonInfo> items)
        {
            foreach (UiaButtonInfo info in items)
            {
                string key = info.AnchorName + "|" + info.MenuPath + "|" + info.Name + "|" + info.ClickPart + "|" + info.AutomationId;
                if (seen.Add(key)) target.Add(info);
            }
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

        private static void ActivateFrame(IntPtr frame)
        {
            try
            {
                IntPtr foreground = GetForegroundWindow();
                uint pid;
                uint foregroundThread = GetWindowThreadProcessId(foreground, out pid);
                uint currentThread = GetCurrentThreadId();
                AttachThreadInput(currentThread, foregroundThread, true);
                ShowWindow(frame, SW_MAXIMIZE);
                BringWindowToTop(frame);
                SetForegroundWindow(frame);
                AttachThreadInput(currentThread, foregroundThread, false);
                Thread.Sleep(300);
            }
            catch { }
        }

        private static void ClickElement(AutomationElement element)
        {
            try
            {
                System.Windows.Rect r = element.Current.BoundingRectangle;
                if (r.IsEmpty || r.Width <= 0 || r.Height <= 0) return;
                int x = (int)(r.Left + r.Width / 2);
                int y = (int)(r.Top + r.Height / 2);
                SetCursorPos(x, y);
                Thread.Sleep(90);
                mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, UIntPtr.Zero);
                Thread.Sleep(60);
                mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, UIntPtr.Zero);
            }
            catch { }
        }

        private static void ClosePopup(IntPtr frame)
        {
            try
            {
                ActivateFrame(frame);
                // 先按 Esc；Office 的 NetUI 菜单一般都能被 Esc 关闭。
                keybd_event(VK_ESCAPE, 0, 0, UIntPtr.Zero);
                keybd_event(VK_ESCAPE, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
                Thread.Sleep(150);
            }
            catch { }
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

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool BringWindowToTop(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool attach);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetCursorPos(int x, int y);

        [DllImport("user32.dll")]
        private static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extraInfo);

        [DllImport("user32.dll")]
        private static extern void keybd_event(byte virtualKey, byte scanCode, uint flags, UIntPtr extraInfo);

        private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
        private const uint MOUSEEVENTF_LEFTUP = 0x0004;
        private const uint KEYEVENTF_KEYUP = 0x0002;
        private const byte VK_ESCAPE = 0x1B;

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    }
}
