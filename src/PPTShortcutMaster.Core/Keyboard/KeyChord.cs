using System;
using System.Globalization;
using System.Text;

namespace PPTShortcutMaster.Core.Keyboard
{
    /// <summary>修饰键。数值仅用于组合，不代表 Win32 常量。</summary>
    [Flags]
    public enum KeyModifiers : byte
    {
        None = 0,
        Alt = 1,
        Control = 2,
        Shift = 4,
        Windows = 8
    }

    /// <summary>
    /// 归一化后的单次组合键（第一版不支持 Ctrl+K 再按 L 这类多段式快捷键，见规划 §4.4）。
    ///
    /// 相等性基于 (Modifiers, Key)，因此 "Ctrl+:" 与 "Ctrl+Shift+;" 视为同一个组合键，
    /// 避免同一物理按键在配置里出现两种写法。
    /// </summary>
    public struct KeyChord : IEquatable<KeyChord>
    {
        /// <summary>修饰键显示顺序，与规划 §7.3 的示例一致：Ctrl+Alt+Shift+Win。</summary>
        private static readonly KeyModifiers[] DisplayOrder =
        {
            KeyModifiers.Control, KeyModifiers.Alt, KeyModifiers.Shift, KeyModifiers.Windows
        };

        private static readonly string[] DisplayNames = { "Ctrl", "Alt", "Shift", "Win" };

        private readonly KeyModifiers _modifiers;
        private readonly int _key;

        public KeyChord(KeyModifiers modifiers, int key)
        {
            _modifiers = modifiers;
            _key = key;
        }

        public KeyModifiers Modifiers { get { return _modifiers; } }

        /// <summary>主键的 Win32 虚拟键码。</summary>
        public int Key { get { return _key; } }

        public static KeyChord Empty { get { return new KeyChord(KeyModifiers.None, 0); } }

        /// <summary>主键有效且不是纯修饰键。</summary>
        public bool IsValid
        {
            get { return _key > 0 && _key <= 0xFE && !KeyNames.IsModifierVk(_key); }
        }

        public string KeyName { get { return KeyNames.GetCanonicalName(_key); } }

        /// <summary>规范化字符串，同时用于界面显示与 JSON 存储。</summary>
        public string ToDisplayString()
        {
            if (!IsValid) return string.Empty;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < DisplayOrder.Length; i++)
            {
                if ((_modifiers & DisplayOrder[i]) == DisplayOrder[i])
                {
                    sb.Append(DisplayNames[i]);
                    sb.Append('+');
                }
            }
            sb.Append(KeyName);
            return sb.ToString();
        }

        public override string ToString() { return ToDisplayString(); }

        /// <summary>
        /// 是否适合直接绑定。默认不允许无修饰键的单键（功能键除外），
        /// 因为会与文本输入、方向键导航冲突（规划 §7.3 输入安全要求）。
        /// </summary>
        public bool IsBindable(out string reason)
        {
            return IsBindable(false, out reason);
        }

        /// <summary>
        /// 是否适合直接绑定。
        /// </summary>
        /// <param name="allowSingleKey">
        /// 来自 settings.json 的 <c>allowSingleKeyShortcuts</c>。开启后允许把命令绑到
        /// 无修饰键的字母 / 数字 / 符号键上（例如 C=居中、L=左对齐、R=右对齐）。
        /// 即使开启，导航与编辑类按键仍一律禁止——见 <see cref="IsReservedSingleKey"/>。
        /// </param>
        public bool IsBindable(bool allowSingleKey, out string reason)
        {
            reason = null;
            if (!IsValid)
            {
                reason = "无效的组合键：主键缺失或主键本身是修饰键。";
                return false;
            }
            if (_modifiers == KeyModifiers.None && !KeyNames.IsFunctionKey(_key))
            {
                if (!allowSingleKey)
                {
                    reason = "出于输入安全考虑，无修饰键时默认仅允许绑定 F1–F24 功能键；" +
                             "否则会与文本输入或 PowerPoint 自身导航键冲突。\r\n\r\n" +
                             "确实需要单键（如 C=居中、L=左对齐），请在「诊断」页勾选" +
                             "「允许绑定无修饰键的单键快捷键」后重试。\r\n\r\n" +
                             "注意：单键只在命令声明的上下文里生效（例如对齐命令要求已选中多个对象），" +
                             "编辑文本时按键会原样放行；但上下文快照有约 150ms 延迟，" +
                             "刚双击进入文本编辑的瞬间敲下的第一个字母仍可能被吞掉。";
                    return false;
                }
                if (IsReservedSingleKey(_key))
                {
                    reason = "该键即使开启单键绑定也不允许：方向键 / Tab / Enter / Esc / 空格 / " +
                             "退格 / Delete / Insert / Home / End / PageUp / PageDown 是 PowerPoint " +
                             "导航与编辑的必需键，占用后无法正常操作。请改用字母、数字或符号键。";
                    return false;
                }
            }
            if ((_modifiers & KeyModifiers.Windows) == KeyModifiers.Windows)
            {
                // 任何含 Win 键的组合都由 Windows Shell 优先处理（Win+L、Ctrl+Win+方向键切换虚拟桌面等），
                // 插件的钩子无法可靠拦截，因此一律不允许绑定。
                reason = "含 Win 键的组合由 Windows 系统保留，插件无法可靠拦截。";
                return false;
            }
            return true;
        }

        /// <summary>
        /// 无修饰键时仍然禁止占用的按键：PowerPoint 的导航与编辑必需键。
        /// 这些键即使不在文本编辑状态也有明确语义（方向键移动选中对象、Tab 切换、
        /// Enter 进入编辑、Delete 删除对象），占用它们的破坏性远大于收益。
        /// </summary>
        private static bool IsReservedSingleKey(int vk)
        {
            switch (vk)
            {
                case 0x08:  // VK_BACK
                case 0x09:  // VK_TAB
                case 0x0D:  // VK_RETURN
                case 0x1B:  // VK_ESCAPE
                case 0x20:  // VK_SPACE
                case 0x21:  // VK_PRIOR  (PageUp)
                case 0x22:  // VK_NEXT   (PageDown)
                case 0x23:  // VK_END
                case 0x24:  // VK_HOME
                case 0x25:  // VK_LEFT
                case 0x26:  // VK_UP
                case 0x27:  // VK_RIGHT
                case 0x28:  // VK_DOWN
                case 0x2D:  // VK_INSERT
                case 0x2E:  // VK_DELETE
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// 解析 "Ctrl+Shift+L" / "Alt+W" / "Ctrl+Alt+Shift+1" / "Shift+F2" 等写法。
        /// 也接受以空格分隔（"Ctrl Shift L"）与 OemXxx 别名。
        /// </summary>
        public static bool TryParse(string text, out KeyChord chord, out string error)
        {
            chord = Empty;
            error = null;

            if (string.IsNullOrWhiteSpace(text))
            {
                error = "快捷键内容为空。";
                return false;
            }

            string[] tokens = SplitTokens(text.Trim());
            if (tokens.Length == 0)
            {
                error = "无法识别的快捷键写法：" + text;
                return false;
            }

            KeyModifiers mods = KeyModifiers.None;
            for (int i = 0; i < tokens.Length - 1; i++)
            {
                KeyModifiers m;
                if (!TryParseModifier(tokens[i], out m))
                {
                    error = "'" + tokens[i] + "' 不是合法的修饰键（可用：Ctrl、Alt、Shift、Win）。";
                    return false;
                }
                if ((mods & m) == m)
                {
                    error = "修饰键 '" + tokens[i] + "' 重复。";
                    return false;
                }
                mods |= m;
            }

            string mainToken = tokens[tokens.Length - 1];
            if (KeyNames.IsModifierName(mainToken))
            {
                error = "快捷键缺少主按键，不能只由修饰键组成。";
                return false;
            }

            int vk;
            bool requiresShift;
            if (!KeyNames.TryParseKey(mainToken, out vk, out requiresShift))
            {
                error = "无法识别的按键 '" + mainToken + "'。";
                return false;
            }
            if (requiresShift) mods |= KeyModifiers.Shift;

            chord = new KeyChord(mods, vk);
            if (!chord.IsValid)
            {
                error = "组合键无效。";
                chord = Empty;
                return false;
            }
            return true;
        }

        /// <summary>解析失败时抛异常，便于配置加载阶段给出明确原因。</summary>
        public static KeyChord Parse(string text)
        {
            KeyChord c;
            string err;
            if (!TryParse(text, out c, out err)) throw new FormatException(err);
            return c;
        }

        private static string[] SplitTokens(string text)
        {
            string normalized = text;
            if (normalized.IndexOf('+') < 0)
            {
                // 无 '+' 时按空白切分，兼容 "Ctrl Shift L" 写法
                return normalized.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            }

            // 处理 "Ctrl++" 这类把 '+' 当作主键的写法：
            // 末尾出现的空 token 表示主键就是加号键本身。
            string[] raw = normalized.Split('+');
            if (raw.Length >= 2 && raw[raw.Length - 1].Length == 0)
            {
                raw[raw.Length - 1] = "Plus";
            }

            System.Collections.Generic.List<string> result = new System.Collections.Generic.List<string>(raw.Length);
            foreach (string t in raw)
            {
                string trimmed = t.Trim();
                if (trimmed.Length > 0) result.Add(trimmed);
            }
            return result.ToArray();
        }

        private static bool TryParseModifier(string token, out KeyModifiers modifier)
        {
            switch (token.Trim().ToUpperInvariant())
            {
                case "CTRL":
                case "CONTROL":
                case "CTL":
                case "LCONTROL":
                case "RCONTROL":
                    modifier = KeyModifiers.Control; return true;
                case "ALT":
                case "OPTION":
                case "MENU":
                case "LMENU":
                case "RMENU":
                    modifier = KeyModifiers.Alt; return true;
                case "SHIFT":
                case "LSHIFT":
                case "RSHIFT":
                    modifier = KeyModifiers.Shift; return true;
                case "WIN":
                case "WINDOWS":
                case "LWIN":
                case "RWIN":
                case "SUPER":
                    modifier = KeyModifiers.Windows; return true;
                default:
                    modifier = KeyModifiers.None; return false;
            }
        }

        public bool Equals(KeyChord other) { return _modifiers == other._modifiers && _key == other._key; }
        public override bool Equals(object obj) { return obj is KeyChord && Equals((KeyChord)obj); }
        public override int GetHashCode() { return ((int)_modifiers << 16) ^ _key; }

        public static bool operator ==(KeyChord a, KeyChord b) { return a.Equals(b); }
        public static bool operator !=(KeyChord a, KeyChord b) { return !a.Equals(b); }
    }

    /// <summary>按键事件快照，由钩子线程组装后交给匹配器。不含任何 COM 调用。</summary>
    public struct KeyEventInfo
    {
        /// <summary>true = key down（含 WM_SYSKEYDOWN），false = key up。</summary>
        public bool IsDown;
        public int VirtualKey;
        public KeyModifiers Modifiers;
        /// <summary>LLKHF_INJECTED 或 LLKHF_LOWER_IL_INJECTED：由软件注入而非物理按键。</summary>
        public bool IsInjected;
        /// <summary>来自 WM_SYSKEYDOWN/WM_SYSKEYUP（按住 Alt 时的按键）。</summary>
        public bool IsSystemKey;
        /// <summary>硬件扫描码，用于诊断。</summary>
        public int ScanCode;
        /// <summary>事件时间戳（毫秒），来自 KBDLLHOOKSTRUCT.time。</summary>
        public uint Timestamp;

        public KeyChord ToChord() { return new KeyChord(Modifiers, VirtualKey); }
    }
}
