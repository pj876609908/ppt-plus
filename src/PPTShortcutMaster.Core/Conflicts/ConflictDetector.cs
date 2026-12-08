using System;
using System.Collections.Generic;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Conflicts
{
    /// <summary>冲突严重程度，对应规划 §4.5 的处理策略。</summary>
    public enum ConflictSeverity
    {
        /// <summary>信息提示，可直接保存。</summary>
        Info = 0,
        /// <summary>风险提示，需用户确认后保存（PowerPoint 原生快捷键、第三方软件）。</summary>
        Warning = 1,
        /// <summary>默认禁止保存（插件内部重复、Windows 系统保留组合）。</summary>
        Error = 2
    }

    public sealed class ConflictInfo
    {
        public ConflictSeverity Severity { get; set; }
        /// <summary>冲突来源，例如 "内部重复"、"PowerPoint 原生"、"Windows 保留"。</summary>
        public string Source { get; set; }
        public string Message { get; set; }
        /// <summary>是否允许用户在确认后继续保存。</summary>
        public bool CanOverride { get; set; }

        public override string ToString()
        {
            return "[" + Severity + "] " + Source + "：" + Message;
        }
    }

    /// <summary>
    /// PowerPoint 常见内置快捷键表。
    ///
    /// 重要说明（规划 §4.5）：本表不追求完整，仅覆盖高频组合。
    /// 插件不宣称能绝对检测所有冲突——第三方加载项与用户自定义的功能区快捷访问键无法探测，
    /// 因此检测结果始终标注为"提示"，最终由用户确认。
    /// </summary>
    public static class BuiltInShortcuts
    {
        private static readonly Dictionary<string, string> Table = BuildTable();

        private static Dictionary<string, string> BuildTable()
        {
            Dictionary<string, string> d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                // 文件与通用编辑
                { "Ctrl+N", "新建演示文稿" },
                { "Ctrl+O", "打开演示文稿" },
                { "Ctrl+S", "保存" },
                { "F12", "另存为" },
                { "Ctrl+P", "打印" },
                { "Ctrl+W", "关闭当前演示文稿" },
                { "Ctrl+Q", "退出并保存更改" },
                { "Ctrl+Z", "撤消" },
                { "Ctrl+Y", "重做" },
                { "Ctrl+X", "剪切" },
                { "Ctrl+C", "复制" },
                { "Ctrl+V", "粘贴" },
                { "Ctrl+Alt+V", "选择性粘贴" },
                { "Ctrl+A", "全选" },
                { "Ctrl+D", "复制所选对象（Duplicate）" },
                { "Delete", "删除所选内容" },
                { "Ctrl+F", "查找" },
                { "Ctrl+H", "替换" },

                // 文本格式
                { "Ctrl+B", "加粗" },
                { "Ctrl+I", "斜体" },
                { "Ctrl+U", "下划线" },
                { "Ctrl+Shift+>", "增大字号" },
                { "Ctrl+Shift+<", "减小字号" },
                { "Ctrl+T", "字体对话框" },
                { "Ctrl+L", "左对齐段落" },
                { "Ctrl+E", "居中对齐段落" },
                { "Ctrl+R", "右对齐段落" },
                { "Ctrl+J", "两端对齐段落" },
                { "Alt+Shift+L", "项目符号列表" },
                { "Tab", "提升段落级别" },
                { "Shift+Tab", "降低段落级别" },
                { "Ctrl+Enter", "跳到下一个占位符" },
                { "Shift+F3", "更改英文大小写" },
                { "Ctrl+Space", "清除所选文本的格式" },
                { "Ctrl+K", "插入超链接" },

                // 对象与形状
                { "Ctrl+G", "组合" },
                { "Ctrl+Shift+G", "取消组合" },
                { "Ctrl+Shift+Z", "重新组合" },
                { "Shift+F10", "显示所选对象快捷菜单" },
                { "F4", "重复上一操作" },
                { "Ctrl+Shift+C", "复制所选对象的格式（格式刷）" },
                { "Ctrl+Shift+V", "将复制的格式应用到所选对象" },
                { "Alt+F10", "打开选择窗格" },

                // 视图与放映
                { "F5", "从头开始放映" },
                { "Shift+F5", "从当前幻灯片开始放映" },
                { "Alt+F5", "演示者视图" },
                { "Escape", "结束放映" },
                { "Alt+W, F", "切换到普通视图（KeyTip）" },
                { "Alt+W, M", "切换到幻灯片浏览视图（KeyTip）" },
                { "Alt+N, V", "切换到备注视图（KeyTip）" },
                { "F7", "拼写检查" },
                { "Ctrl+M", "新建幻灯片" },
                { "Ctrl+Shift+M", "复制当前幻灯片" },
                { "Alt+Shift+S", "设置幻灯片版式（部分版本）" },
                { "Ctrl+Shift+F", "在任务窗格间切换（部分版本）" }
            };
            return d;
        }

        /// <summary>查询 PowerPoint 原生快捷键说明；返回 null 表示未在已知表中。</summary>
        public static string Lookup(string displayKey)
        {
            if (string.IsNullOrEmpty(displayKey)) return null;
            string desc;
            return Table.TryGetValue(displayKey.Trim(), out desc) ? desc : null;
        }

        /// <summary>返回全部已知内置快捷键，供界面的"速查表"使用。</summary>
        public static IEnumerable<KeyValuePair<string, string>> All()
        {
            return Table;
        }
    }

    /// <summary>Windows 系统保留组合，默认禁止绑定（规划 §4.5）。</summary>
    public static class WindowsReservedShortcuts
    {
        private static readonly Dictionary<string, string> Table = BuildTable();

        private static Dictionary<string, string> BuildTable()
        {
            Dictionary<string, string> d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Ctrl+Alt+Delete", "打开 Windows 安全屏幕，插件无法拦截" },
                { "Ctrl+Shift+Escape", "打开任务管理器" },
                { "Alt+Tab", "切换窗口" },
                { "Alt+Escape", "按打开顺序切换窗口" },
                { "Alt+F4", "关闭当前窗口" },
                { "Alt+Space", "打开当前窗口的系统菜单" },
                { "Alt+Enter", "打开属性 / 全屏切换" },
                { "Win+D", "显示桌面" },
                { "Win+E", "打开文件资源管理器" },
                { "Win+L", "锁定计算机" },
                { "Win+R", "打开运行对话框" },
                { "Win+U", "打开辅助功能设置" },
                { "Win+I", "打开 Windows 设置" },
                { "Win+P", "投影/多屏设置" },
                { "Win+S", "打开搜索" },
                { "Win+Q", "打开搜索" },
                { "Win+A", "打开操作中心" },
                { "Win+V", "打开剪贴板历史" },
                { "Win+X", "打开快速链接菜单" },
                { "Win+Tab", "打开任务视图" },
                { "Win+M", "最小化所有窗口" },
                { "Win+Period", "打开表情符号面板" },
                { "Win+Space", "切换输入法" },
                { "Ctrl+Space", "输入法中/英切换（微软拼音等）" },
                { "Shift+Space", "输入法全角/半角切换" },
                { "Ctrl+Shift+Space", "输入法标点切换" }
            };
            return d;
        }

        public static string Lookup(string displayKey)
        {
            if (string.IsNullOrEmpty(displayKey)) return null;
            string desc;
            return Table.TryGetValue(displayKey.Trim(), out desc) ? desc : null;
        }

        /// <summary>
        /// 判断是否为任何以 Win 键为主的组合（Win+数字 用于任务栏固定程序）。
        /// 这类组合由 Windows Shell 优先处理，插件无法可靠拦截。
        /// </summary>
        public static bool IsWindowsShellOwned(KeyChord chord)
        {
            if ((chord.Modifiers & KeyModifiers.Windows) == KeyModifiers.Windows)
            {
                // Win+Shift+S 等截图组合也由 Shell 处理
                return true;
            }
            return false;
        }
    }

    /// <summary>
    /// 冲突检测器（FR-007 / 规划 §4.5）。
    /// 只做静态检查，不探测其他进程或第三方加载项——那在技术上不可靠，
    /// 因此结果明确区分"可确认的冲突"与"仅提示的可能冲突"。
    /// </summary>
    public sealed class ConflictDetector
    {
        private readonly IEnumerable<ShortcutBinding> _existing;

        public ConflictDetector(IEnumerable<ShortcutBinding> existingBindings)
        {
            _existing = existingBindings;
        }

        /// <summary>
        /// 是否允许无修饰键的单键绑定，来自 settings.json 的 <c>allowSingleKeyShortcuts</c>。
        /// 默认 false，此时单键会被判成**不可覆盖**的 Error。
        /// 调用方（<see cref="ApplicationCore.ValidateBinding"/>）必须把设置传进来，
        /// 否则界面上开了开关也存不进去。
        /// </summary>
        public bool AllowSingleKeyShortcuts { get; set; }

        /// <summary>
        /// 检查一个候选绑定。
        /// </summary>
        /// <param name="candidate">待检查的绑定。</param>
        /// <param name="ignoreBindingId">编辑现有绑定时排除自身。</param>
        public List<ConflictInfo> Check(ShortcutBinding candidate, string ignoreBindingId)
        {
            List<ConflictInfo> result = new List<ConflictInfo>();
            if (candidate == null) return result;

            if (!candidate.HasValidChord)
            {
                result.Add(new ConflictInfo
                {
                    Severity = ConflictSeverity.Error,
                    Source = "格式错误",
                    Message = candidate.ParseError ?? "快捷键格式无效。",
                    CanOverride = false
                });
                return result;
            }

            string reason;
            if (!candidate.Chord.IsBindable(AllowSingleKeyShortcuts, out reason))
            {
                result.Add(new ConflictInfo
                {
                    Severity = ConflictSeverity.Error,
                    Source = "输入安全",
                    Message = reason,
                    CanOverride = false
                });
            }

            // 1) 插件内部重复 —— 默认禁止保存
            if (_existing != null)
            {
                foreach (ShortcutBinding b in _existing)
                {
                    if (b == null || !b.HasValidChord) continue;
                    if (ignoreBindingId != null && string.Equals(b.Id, ignoreBindingId, StringComparison.Ordinal)) continue;
                    if (b.Chord == candidate.Chord)
                    {
                        result.Add(new ConflictInfo
                        {
                            Severity = ConflictSeverity.Error,
                            Source = "内部重复",
                            Message = "组合键 " + candidate.Chord.ToDisplayString() +
                                      " 已被映射到 '" + b.CommandId + "'，请先移除或修改原有映射。",
                            CanOverride = false
                        });
                    }
                }
            }

            string display = candidate.Chord.ToDisplayString();

            // 2) Windows 系统保留 —— 默认禁止
            if (WindowsReservedShortcuts.IsWindowsShellOwned(candidate.Chord))
            {
                result.Add(new ConflictInfo
                {
                    Severity = ConflictSeverity.Error,
                    Source = "Windows 保留",
                    Message = "以 Win 键为主的组合由 Windows Shell 优先处理，插件无法可靠拦截。",
                    CanOverride = false
                });
            }
            string reserved = WindowsReservedShortcuts.Lookup(display);
            if (reserved != null)
            {
                // Ctrl+Space / Shift+Space 属于输入法高频键，提示但允许覆盖
                bool isImeKey = display.IndexOf("Space", StringComparison.OrdinalIgnoreCase) >= 0;
                result.Add(new ConflictInfo
                {
                    Severity = isImeKey ? ConflictSeverity.Warning : ConflictSeverity.Error,
                    Source = isImeKey ? "输入法" : "Windows 保留",
                    Message = reserved + (isImeKey ? "（可能因输入法而异，请确认后使用）" : string.Empty),
                    CanOverride = isImeKey
                });
            }

            // 3) PowerPoint 原生快捷键 —— 提示，允许覆盖
            string builtIn = BuiltInShortcuts.Lookup(display);
            if (builtIn != null && !candidate.OverrideBuiltIn)
            {
                result.Add(new ConflictInfo
                {
                    Severity = ConflictSeverity.Warning,
                    Source = "PowerPoint 原生",
                    Message = display + " 是 PowerPoint 内置快捷键（" + builtIn +
                              "）。保存后插件将拦截该按键，原生功能不再触发。",
                    CanOverride = true
                });
            }

            // 4) 第三方软件 —— 无法检测，给出通用提示
            result.Add(new ConflictInfo
            {
                Severity = ConflictSeverity.Info,
                Source = "第三方软件",
                Message = "无法检测其他软件或加载项的快捷键占用。若绑定后无响应，请尝试更换组合键。",
                CanOverride = true
            });

            return result;
        }

        /// <summary>是否存在阻止保存的冲突。</summary>
        public static bool HasBlockingConflict(IEnumerable<ConflictInfo> conflicts)
        {
            if (conflicts == null) return false;
            foreach (ConflictInfo c in conflicts)
                if (c.Severity == ConflictSeverity.Error && !c.CanOverride) return true;
            return false;
        }

        /// <summary>是否存在需要用户确认的警告。</summary>
        public static bool HasWarning(IEnumerable<ConflictInfo> conflicts)
        {
            if (conflicts == null) return false;
            foreach (ConflictInfo c in conflicts)
                if (c.Severity == ConflictSeverity.Warning) return true;
            return false;
        }
    }
}
