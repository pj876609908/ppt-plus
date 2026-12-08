using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.Win32;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Office.External
{
    /// <summary>本机安装的一个 PowerPoint COM 加载项。</summary>
    public sealed class RibbonAddInInfo
    {
        public string ProgId { get; set; }
        public string FriendlyName { get; set; }
        public string BinaryPath { get; set; }
        public string Status { get; set; }
    }

    /// <summary>从插件 DLL 内嵌 Ribbon XML 中读出的一条控件。</summary>
    public sealed class RibbonControlInfo
    {
        public string AddInProgId { get; set; }
        public string AddInName { get; set; }
        public string TabId { get; set; }
        public string TabLabel { get; set; }
        public string GroupId { get; set; }
        public string GroupLabel { get; set; }
        public string ControlId { get; set; }
        public string ControlType { get; set; }
        public string Label { get; set; }
        public bool IsDynamicLabel { get; set; }
        public string OnAction { get; set; }
        public string ScreenTip { get; set; }
        public string SuperTip { get; set; }
        public string Path { get; set; }
        /// <summary>控件角色：按钮、菜单、菜单项、Split 上半、Split 下半。</summary>
        public string Role { get; set; }
        /// <summary>功能简介（Ribbon 的 screentip/supertip；动态提示会注明）。</summary>
        public string Description { get; set; }
    }

    public sealed class RibbonInventoryResult
    {
        public RibbonInventoryResult()
        {
            AddIns = new List<RibbonAddInInfo>();
            Controls = new List<RibbonControlInfo>();
            Errors = new List<string>();
        }

        public List<RibbonAddInInfo> AddIns { get; private set; }
        public List<RibbonControlInfo> Controls { get; private set; }
        public List<string> Errors { get; private set; }
        public DateTime GeneratedAtUtc { get; set; }
    }

    /// <summary>
    /// 静态 Ribbon 清单扫描（2.0.1）。
    ///
    /// 它解决的是“我想先看看这个插件到底有哪些按钮/控件 ID”的问题：
    /// - 从注册表找到本机 PowerPoint 加载项的 DLL；
    /// - 从 DLL 里提取内嵌的 &lt;customUI&gt; XML；
    /// - 解析 tab / group / button / menu / gallery 等控件，列出 id、label、onAction。
    ///
    /// **重要边界**：XML 里的 onAction 是插件私有回调，不能直接调用；
    /// 控件 label 常常是 getLabel 动态生成的。真正执行仍应使用 UIA 扫描（可见按钮）
    /// 或 QAT / COM。本清单只用于“看清有什么、控件 ID 是什么”。
    /// </summary>
    public static class RibbonXmlScanner
    {
        private static readonly string[] ControlElements =
        {
            "button", "togglebutton", "splitbutton", "menu", "dynamicmenu", "gallery",
            "dropdown", "combobox", "checkbox", "editbox", "labelcontrol", "box", "buttongroup"
        };

        public static RibbonInventoryResult Scan()
        {
            RibbonInventoryResult result = new RibbonInventoryResult();
            result.GeneratedAtUtc = DateTime.UtcNow;
            Dictionary<string, string> seenControls = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (RibbonAddInInfo addIn in EnumerateAddIns())
            {
                result.AddIns.Add(addIn);
                if (string.IsNullOrWhiteSpace(addIn.BinaryPath))
                {
                    addIn.Status = "没有可读取的 DLL/CodeBase（可能是 VSTO/非托管加载项）";
                    continue;
                }
                if (!File.Exists(addIn.BinaryPath))
                {
                    addIn.Status = "DLL 文件不存在：" + addIn.BinaryPath;
                    continue;
                }

                try
                {
                    byte[] bytes = File.ReadAllBytes(addIn.BinaryPath);
                    int fragments = 0;
                    int parsedFragments = 0;
                    List<string> fragmentErrors = new List<string>();
                    foreach (byte[] fragment in ExtractCustomUiFragments(bytes))
                    {
                        fragments++;
                        XmlDocument doc;
                        string parseError;
                        if (!TryParseXml(fragment, out doc, out parseError))
                        {
                            // 有些 DLL 会先用压缩/二进制资源占位，再放真正 XML；
                            // 只要同一个加载项还有可解析片段，就不把个别坏片段当错误抛给用户。
                            fragmentErrors.Add("片段 " + fragments + "（" + fragment.Length + " 字节）：" + parseError);
                            continue;
                        }
                        parsedFragments++;
                        ParseDocument(doc, addIn, result, seenControls);
                    }
                    if (parsedFragments == 0)
                    {
                        foreach (string fragmentError in fragmentErrors)
                        {
                            if (result.Errors.Count >= 100) break;
                            result.Errors.Add(addIn.ProgId + "：Ribbon XML " + fragmentError);
                        }
                    }
                    addIn.Status = fragments == 0
                        ? "未找到内嵌 Ribbon XML（可能通过 VSTO Designer 生成或纯 COM 方式添加）"
                        : "已读取 Ribbon XML 片段 " + parsedFragments + "/" + fragments + " 个" +
                          (fragmentErrors.Count > 0 ? "（" + fragmentErrors.Count + " 个二进制/无法解析的片段已跳过）" : string.Empty);
                }
                catch (Exception ex)
                {
                    addIn.Status = "读取失败：" + ex.Message;
                    if (result.Errors.Count < 100)
                        result.Errors.Add(addIn.ProgId + "：" + ex.Message);
                }
            }

            result.Controls.Sort(delegate(RibbonControlInfo a, RibbonControlInfo b)
            {
                int c = string.Compare(a.AddInName, b.AddInName, StringComparison.Ordinal);
                if (c != 0) return c;
                c = string.Compare(a.TabLabel, b.TabLabel, StringComparison.Ordinal);
                if (c != 0) return c;
                return string.Compare(a.Path, b.Path, StringComparison.Ordinal);
            });
            return result;
        }

        /// <summary>把扫描结果写成 JSON（供界面导出或人工比对）。</summary>
        public static string ToJson(RibbonInventoryResult result)
        {
            JsonObject root = new JsonObject();
            root.Set("schemaVersion", 1);
            root.Set("generatedAtUtc", (result != null ? result.GeneratedAtUtc : DateTime.UtcNow).ToString("o"));
            root.Set("_comment",
                "静态 Ribbon 清单：onAction 是插件私有回调，不能按 ID 直接执行；执行请用 UIA 扫描/QAT/COM。");

            JsonArray addIns = new JsonArray();
            if (result != null)
            {
                foreach (RibbonAddInInfo info in result.AddIns)
                {
                    JsonObject o = new JsonObject();
                    o.Set("progId", info.ProgId);
                    o.Set("friendlyName", info.FriendlyName);
                    o.Set("binaryPath", info.BinaryPath);
                    o.Set("status", info.Status);
                    addIns.Add(o);
                }
            }
            root.Set("addIns", addIns);

            JsonArray controls = new JsonArray();
            if (result != null)
            {
                foreach (RibbonControlInfo c in result.Controls)
                {
                    JsonObject o = new JsonObject();
                    o.Set("addIn", c.AddInProgId);
                    o.Set("addInName", c.AddInName);
                    o.Set("tabId", c.TabId);
                    o.Set("tabLabel", c.TabLabel);
                    o.Set("groupId", c.GroupId);
                    o.Set("groupLabel", c.GroupLabel);
                    o.Set("controlId", c.ControlId);
                    o.Set("controlType", c.ControlType);
                    o.Set("label", c.Label);
                    o.Set("dynamicLabel", c.IsDynamicLabel);
                    o.Set("onAction", c.OnAction);
                    o.Set("screenTip", c.ScreenTip);
                    o.Set("superTip", c.SuperTip);
                    o.Set("path", c.Path);
                    o.Set("role", c.Role);
                    o.Set("description", c.Description);
                    controls.Add(o);
                }
            }
            root.Set("controls", controls);

            JsonArray errors = new JsonArray();
            if (result != null) foreach (string e in result.Errors) errors.Add(e);
            root.Set("errors", errors);
            return JsonWriter.Write(root, true);
        }

        // ---------------- 注册表枚举 ----------------

        private static List<RibbonAddInInfo> EnumerateAddIns()
        {
            List<RibbonAddInInfo> result = new List<RibbonAddInInfo>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string path in new[]
            {
                @"Software\Microsoft\Office\PowerPoint\Addins",
                @"Software\WOW6432Node\Microsoft\Office\PowerPoint\Addins"
            })
            {
                CollectFromHive(RegistryHive.CurrentUser, path, result, seen);
                CollectFromHive(RegistryHive.LocalMachine, path, result, seen);
            }
            return result;
        }

        private static void CollectFromHive(RegistryHive hive, string path, List<RibbonAddInInfo> target, HashSet<string> seen)
        {
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                    using (RegistryKey key = root.OpenSubKey(path))
                    {
                        if (key == null) continue;
                        foreach (string progId in key.GetSubKeyNames())
                        {
                            if (string.IsNullOrWhiteSpace(progId) || !seen.Add(progId)) continue;
                            using (RegistryKey addIn = key.OpenSubKey(progId))
                            {
                                if (addIn == null) continue;
                                RibbonAddInInfo info = new RibbonAddInInfo();
                                info.ProgId = progId;
                                info.FriendlyName = Convert.ToString(addIn.GetValue("FriendlyName"), CultureInfo.InvariantCulture);
                                info.BinaryPath = ResolveBinaryPath(progId);
                                target.Add(info);
                            }
                        }
                    }
                }
                catch (Exception)
                {
                    // 注册表视图不可读时跳过；不能让扫描整体失败
                }
            }
        }

        private static string ResolveBinaryPath(string progId)
        {
            string clsid = null;
            foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    try
                    {
                        using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                        using (RegistryKey key = root.OpenSubKey(@"Software\Classes\" + progId + @"\CLSID"))
                        {
                            if (key != null)
                            {
                                clsid = Convert.ToString(key.GetValue(null), CultureInfo.InvariantCulture);
                                if (!string.IsNullOrWhiteSpace(clsid)) break;
                            }
                        }
                    }
                    catch { }
                }
                if (!string.IsNullOrWhiteSpace(clsid)) break;
            }
            if (string.IsNullOrWhiteSpace(clsid)) return null;

            foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    try
                    {
                        using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                        using (RegistryKey key = root.OpenSubKey(@"Software\Classes\CLSID\" + clsid + @"\InprocServer32"))
                        {
                            if (key == null) continue;
                            string codeBase = Convert.ToString(key.GetValue("CodeBase"), CultureInfo.InvariantCulture);
                            if (string.IsNullOrWhiteSpace(codeBase))
                                codeBase = Convert.ToString(key.GetValue(null), CultureInfo.InvariantCulture);
                            if (string.IsNullOrWhiteSpace(codeBase)) continue;
                            if (codeBase.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
                            {
                                try { return new Uri(codeBase).LocalPath; } catch { }
                            }
                            return codeBase;
                        }
                    }
                    catch { }
                }
            }
            return null;
        }

        // ---------------- XML 提取与解析 ----------------

        private static IEnumerable<byte[]> ExtractCustomUiFragments(byte[] bytes)
        {
            string ascii = Encoding.ASCII.GetString(bytes);
            const string open = "<customUI";
            const string close = "</customUI>";
            int search = 0;
            int count = 0;
            while (search < ascii.Length && count < 200)
            {
                int start = ascii.IndexOf(open, search, StringComparison.OrdinalIgnoreCase);
                if (start < 0) yield break;
                int end = ascii.IndexOf(close, start, StringComparison.OrdinalIgnoreCase);
                if (end < 0) yield break;
                end += close.Length;
                int length = end - start;
                byte[] fragment = new byte[length];
                Buffer.BlockCopy(bytes, start, fragment, 0, length);
                yield return fragment;
                // 不能跳到 end：前面可能有二进制伪 <customUI>，它的“闭合”把真正的 XML 包在中间。
                // 从 start 之后继续找，才能发现嵌套在其中的有效片段。
                search = start + open.Length;
                count++;
            }
        }

        private static bool TryParseXml(byte[] fragment, out XmlDocument document, out string error)
        {
            document = null;
            error = null;

            // 不同插件的内嵌 XML 编码不一致：iSlide 部分片段是 GBK，LvyhTools 是 UTF-8。
            // 不能“先猜编码再解析”——猜错时会在引号/尖括号处报一个完全无关的 XML 错误。
            // 这里按候选编码逐个尝试，第一个能被 XML 解析器接受的即为正确编码。
            List<Encoding> encodings = new List<Encoding>();
            try { encodings.Add(new UTF8Encoding(false, true)); } catch { }
            encodings.Add(new UTF8Encoding(false, false));
            try { encodings.Add(Encoding.GetEncoding(936)); } catch { }
            encodings.Add(Encoding.Default);

            foreach (Encoding encoding in encodings)
            {
                string text;
                try { text = encoding.GetString(fragment); }
                catch { continue; }

                text = StripXmlDeclaration(text);
                try
                {
                    XmlDocument doc = new XmlDocument();
                    doc.XmlResolver = null;
                    doc.LoadXml(SanitizeXml(text).Trim());
                    document = doc;
                    return true;
                }
                catch (Exception ex)
                {
                    error = encoding.WebName + "：" + ex.Message;
                }
            }
            return false;
        }

        private static string StripXmlDeclaration(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            int declaration = text.IndexOf("?>", StringComparison.Ordinal);
            if (text.TrimStart().StartsWith("<?xml", StringComparison.OrdinalIgnoreCase) && declaration >= 0)
                return text.Substring(declaration + 2);
            return text;
        }

        /// <summary>DLL 里提取的片段可能夹带 NUL/二进制字节；XML 1.0 不允许这些控制字符。</summary>
        private static string SanitizeXml(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            StringBuilder sb = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                if (c == '\u0000') continue;
                if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') continue;
                sb.Append(c);
            }
            return sb.ToString();
        }

        private static string DecodeFragment(byte[] bytes)
        {
            try
            {
                UTF8Encoding strict = new UTF8Encoding(false, true);
                return strict.GetString(bytes);
            }
            catch (DecoderFallbackException) { }
            catch (ArgumentException) { }

            try
            {
                // 本机 iSlide / LvyhTools 的中文标签是 GBK（代码页 936）
                return Encoding.GetEncoding(936).GetString(bytes);
            }
            catch
            {
                return Encoding.Default.GetString(bytes);
            }
        }

        private static void ParseDocument(
            XmlDocument doc,
            RibbonAddInInfo addIn,
            RibbonInventoryResult result,
            Dictionary<string, string> seenControls)
        {
            if (doc.DocumentElement == null) return;
            Walk(doc.DocumentElement, addIn, result, seenControls, null, null, null, null, string.Empty, false);
        }

        private static void Walk(
            XmlElement element,
            RibbonAddInInfo addIn,
            RibbonInventoryResult result,
            Dictionary<string, string> seenControls,
            string tabId,
            string tabLabel,
            string groupId,
            string groupLabel,
            string parentPath,
            bool underMenu)
        {
            string name = element.LocalName;
            string label = Attr(element, "label");
            string getLabel = Attr(element, "getLabel");

            if (string.Equals(name, "tab", StringComparison.OrdinalIgnoreCase))
            {
                tabId = Attr(element, "id");
                tabLabel = !string.IsNullOrEmpty(label) ? label : (!string.IsNullOrEmpty(getLabel) ? "[动态]" + getLabel : tabId);
                groupId = null;
                groupLabel = null;
                parentPath = tabLabel ?? string.Empty;
            }
            else if (string.Equals(name, "group", StringComparison.OrdinalIgnoreCase))
            {
                groupId = Attr(element, "id");
                groupLabel = !string.IsNullOrEmpty(label) ? label : (!string.IsNullOrEmpty(getLabel) ? "[动态]" + getLabel : groupId);
                parentPath = JoinPath(tabLabel, groupLabel);
            }

            bool isControl = Array.IndexOf(ControlElements, name.ToLowerInvariant()) >= 0;
            if (isControl && tabId != null)
            {
                string id = Attr(element, "id");
                string onAction = Attr(element, "onAction");
                string display = !string.IsNullOrEmpty(label) ? label
                    : (!string.IsNullOrEmpty(getLabel) ? "[动态]" + getLabel : (!string.IsNullOrEmpty(id) ? id : name));
                // 路径优先用静态显示名；如果是 getLabel 动态标签，用控件 ID 更可读。
                string pathName = !string.IsNullOrEmpty(label) ? label
                    : (!string.IsNullOrEmpty(id) ? id : display);
                string path = parentPath;
                if (!string.Equals(name, "group", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(name, "tab", StringComparison.OrdinalIgnoreCase))
                    path = JoinPath(parentPath, pathName);

                if (!string.IsNullOrEmpty(id) || !string.IsNullOrEmpty(onAction) || !string.IsNullOrEmpty(label))
                {
                    string role = RoleFor(name, underMenu);
                    string screenTip = Attr(element, "screentip");
                    string superTip = Attr(element, "supertip");
                    string dynamicTip = FirstNonEmpty(Attr(element, "getSupertip"), Attr(element, "getScreentip"));
                    string description = !string.IsNullOrWhiteSpace(superTip) ? superTip
                        : (!string.IsNullOrWhiteSpace(screenTip) ? screenTip
                        : (!string.IsNullOrWhiteSpace(dynamicTip)
                            ? "动态提示：" + dynamicTip + "（运行时由插件生成）"
                            : (underMenu ? "「" + parentPath + "」菜单中的项。" : "「" + path + "」中的" + role + "。")));

                    RibbonControlInfo info = new RibbonControlInfo();
                    info.AddInProgId = addIn.ProgId;
                    info.AddInName = string.IsNullOrWhiteSpace(addIn.FriendlyName) ? addIn.ProgId : addIn.FriendlyName;
                    info.TabId = tabId;
                    info.TabLabel = tabLabel;
                    info.GroupId = groupId;
                    info.GroupLabel = groupLabel;
                    info.ControlId = id;
                    info.ControlType = name;
                    info.Label = display;
                    info.IsDynamicLabel = string.IsNullOrEmpty(label) && !string.IsNullOrEmpty(getLabel);
                    info.OnAction = onAction;
                    info.ScreenTip = FirstNonEmpty(screenTip, Attr(element, "getScreentip"));
                    info.SuperTip = FirstNonEmpty(superTip, Attr(element, "getSupertip"));
                    info.Path = path;
                    info.Role = role;
                    info.Description = description;

                    string key = addIn.ProgId + "|" + (tabId ?? string.Empty) + "|" + (groupId ?? string.Empty) +
                                 "|" + (id ?? string.Empty) + "|" + (onAction ?? string.Empty) + "|" + display + "|" + role;
                    if (!seenControls.ContainsKey(key))
                    {
                        seenControls[key] = key;
                        result.Controls.Add(info);
                    }

                    // SplitButton 在 Ribbon XML 里只有一个控件，但运行时是上下两部分：
                    // 上半执行默认动作，下半打开下拉菜单。这里拆成两条，避免用户以为只有一个按钮。
                    if (string.Equals(name, "splitButton", StringComparison.OrdinalIgnoreCase) &&
                        !string.IsNullOrEmpty(id))
                    {
                        AddSplitEntry(result, seenControls, info, "upper", "Split 上半",
                            display + "（上半：默认动作）",
                            "上半部分：执行默认动作；下半部分才是下拉菜单。");
                        AddSplitEntry(result, seenControls, info, "lower", "Split 下半",
                            display + "（下半：菜单）",
                            "下半部分：打开下拉菜单；子项见下方路径。");
                    }
                }
            }

            bool childUnderMenu = underMenu ||
                                  string.Equals(name, "menu", StringComparison.OrdinalIgnoreCase) ||
                                  string.Equals(name, "dynamicMenu", StringComparison.OrdinalIgnoreCase) ||
                                  string.Equals(name, "gallery", StringComparison.OrdinalIgnoreCase) ||
                                  string.Equals(name, "splitButton", StringComparison.OrdinalIgnoreCase);

            foreach (XmlNode child in element.ChildNodes)
            {
                XmlElement childElement = child as XmlElement;
                if (childElement != null)
                {
                    Walk(childElement, addIn, result, seenControls,
                        tabId, tabLabel, groupId, groupLabel,
                        isControl ? JoinPath(parentPath, LabelForPath(element)) : parentPath,
                        childUnderMenu);
                }
            }
        }

        private static string RoleFor(string elementName, bool underMenu)
        {
            if (string.Equals(elementName, "menu", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(elementName, "dynamicMenu", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(elementName, "gallery", StringComparison.OrdinalIgnoreCase))
                return "菜单";
            if (string.Equals(elementName, "splitButton", StringComparison.OrdinalIgnoreCase))
                return "Split 按钮";
            if (underMenu) return "菜单项";
            if (string.Equals(elementName, "button", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(elementName, "toggleButton", StringComparison.OrdinalIgnoreCase))
                return "按钮";
            return "控件";
        }

        private static void AddSplitEntry(
            RibbonInventoryResult result,
            Dictionary<string, string> seenControls,
            RibbonControlInfo source,
            string suffix,
            string role,
            string label,
            string description)
        {
            RibbonControlInfo info = new RibbonControlInfo();
            info.AddInProgId = source.AddInProgId;
            info.AddInName = source.AddInName;
            info.TabId = source.TabId;
            info.TabLabel = source.TabLabel;
            info.GroupId = source.GroupId;
            info.GroupLabel = source.GroupLabel;
            info.ControlId = source.ControlId + "." + suffix;
            info.ControlType = "splitButton." + suffix;
            info.Label = label;
            info.IsDynamicLabel = source.IsDynamicLabel;
            info.OnAction = string.Equals(suffix, "upper", StringComparison.OrdinalIgnoreCase)
                ? source.OnAction
                : null;
            info.ScreenTip = source.ScreenTip;
            info.SuperTip = source.SuperTip;
            info.Path = source.Path;
            info.Role = role;
            info.Description = description;

            string key = info.AddInProgId + "|" + info.TabId + "|" + info.GroupId + "|" +
                         info.ControlId + "|" + (info.OnAction ?? string.Empty) + "|" + label + "|" + role;
            if (!seenControls.ContainsKey(key))
            {
                seenControls[key] = key;
                result.Controls.Add(info);
            }
        }

        private static string LabelForPath(XmlElement element)
        {
            string label = Attr(element, "label");
            if (!string.IsNullOrEmpty(label)) return label;
            string id = Attr(element, "id");
            if (!string.IsNullOrEmpty(id)) return id;
            string getLabel = Attr(element, "getLabel");
            if (!string.IsNullOrEmpty(getLabel)) return "[动态]" + getLabel;
            return element.LocalName;
        }

        private static string Attr(XmlElement element, string name)
        {
            if (element == null || element.Attributes == null) return null;
            XmlAttribute attribute = element.Attributes[name];
            return attribute != null ? attribute.Value : null;
        }

        private static string JoinPath(string a, string b)
        {
            if (string.IsNullOrEmpty(a)) return b ?? string.Empty;
            if (string.IsNullOrEmpty(b)) return a;
            return a + " / " + b;
        }

        private static string FirstNonEmpty(string a, string b)
        {
            return !string.IsNullOrEmpty(a) ? a : b;
        }
    }
}
