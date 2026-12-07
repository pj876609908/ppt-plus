using System;
using System.Collections.Generic;
using System.Globalization;

namespace PPTShortcutMaster.Core.Keyboard
{
    /// <summary>
    /// Win32 虚拟键码与可读名称的双向映射表。
    ///
    /// 说明：名称采用 WPF Key 枚举风格的写法（D0/F5/OemComma 等），同时接受符号字面量（"5"/";"/"/"）。
    /// 键码常量取自 WinUser.h。
    /// </summary>
    public static class KeyNames
    {
        // 修饰键（不能作为主键绑定）
        public const int VK_SHIFT = 0x10;
        public const int VK_CONTROL = 0x11;
        public const int VK_MENU = 0x12;          // Alt
        public const int VK_LWIN = 0x5B;
        public const int VK_RWIN = 0x5C;
        public const int VK_LSHIFT = 0xA0;
        public const int VK_RSHIFT = 0xA1;
        public const int VK_LCONTROL = 0xA2;
        public const int VK_RCONTROL = 0xA3;
        public const int VK_LMENU = 0xA4;
        public const int VK_RMENU = 0xA5;

        public const int VK_BACK = 0x08;
        public const int VK_TAB = 0x09;
        public const int VK_RETURN = 0x0D;
        public const int VK_PAUSE = 0x13;
        public const int VK_CAPITAL = 0x14;
        public const int VK_ESCAPE = 0x1B;
        public const int VK_SPACE = 0x20;
        public const int VK_PRIOR = 0x21;   // PageUp
        public const int VK_NEXT = 0x22;    // PageDown
        public const int VK_END = 0x23;
        public const int VK_HOME = 0x24;
        public const int VK_LEFT = 0x25;
        public const int VK_UP = 0x26;
        public const int VK_RIGHT = 0x27;
        public const int VK_DOWN = 0x28;
        public const int VK_PRINT = 0x2A;
        public const int VK_SNAPSHOT = 0x2C; // PrintScreen
        public const int VK_INSERT = 0x2D;
        public const int VK_DELETE = 0x2E;
        public const int VK_NUMPAD0 = 0x60;
        public const int VK_NUMPAD9 = 0x69;
        public const int VK_MULTIPLY = 0x6A;
        public const int VK_ADD = 0x6B;
        public const int VK_SEPARATOR = 0x6C;
        public const int VK_SUBTRACT = 0x6D;
        public const int VK_DECIMAL = 0x6E;
        public const int VK_DIVIDE = 0x6F;
        public const int VK_F1 = 0x70;
        public const int VK_F24 = 0x87;
        public const int VK_NUMLOCK = 0x90;
        public const int VK_SCROLL = 0x91;
        public const int VK_OEM_1 = 0xBA;   // ;:
        public const int VK_OEM_PLUS = 0xBB;  // =+
        public const int VK_OEM_COMMA = 0xBC; // ,<
        public const int VK_OEM_MINUS = 0xBD; // -_
        public const int VK_OEM_PERIOD = 0xBE;// .>
        public const int VK_OEM_2 = 0xBF;   // /?
        public const int VK_OEM_3 = 0xC0;   // `~
        public const int VK_OEM_4 = 0xDB;   // [{
        public const int VK_OEM_5 = 0xDC;   // \|
        public const int VK_OEM_6 = 0xDD;   // ]}
        public const int VK_OEM_7 = 0xDE;   // '"
        public const int VK_APPS = 0x5D;

        // vk -> 规范名
        private static readonly Dictionary<int, string> VkToName = BuildVkToName();

        /// <summary>
        /// 需要 Shift 才能得到该字符的符号。用户输入 "Ctrl+:" 时归一化为 Ctrl+Shift+Oem1，
        /// 与录制得到的结果一致，避免出现同一物理按键的两种不同配置。
        ///
        /// 故意不收录 '+' 和 '*'：两者既是 Shift 组合字符，又常被用来指代 NumPad 键，
        /// 语义有歧义。需要时请显式写 "Plus"/"OemPlus" 或 "NumPadMultiply"/"NumPadAdd"。
        ///
        /// 注意：必须声明在 NameToVk 之前。静态字段按文本顺序初始化，
        /// 而 BuildNameToVk() 会遍历本表——顺序颠倒会导致类型初始化抛 NullReferenceException。
        /// </summary>
        private static readonly Dictionary<char, int> ShiftedSymbolToVk = new Dictionary<char, int>
        {
            { ':', VK_OEM_1 }, { '<', VK_OEM_COMMA },
            { '_', VK_OEM_MINUS }, { '>', VK_OEM_PERIOD }, { '?', VK_OEM_2 },
            { '~', VK_OEM_3 }, { '{', VK_OEM_4 }, { '|', VK_OEM_5 },
            { '}', VK_OEM_6 }, { '"', VK_OEM_7 }, { '!', 0x31 }, { '@', 0x32 },
            { '#', 0x33 }, { '$', 0x34 }, { '%', 0x35 }, { '^', 0x36 },
            { '&', 0x37 }, { '(', 0x39 }, { ')', 0x30 }
        };

        // 可接受的各种写法（不区分大小写）-> (vk, 是否需要额外按住 Shift)
        private static readonly Dictionary<string, ParsedKey> NameToVk = BuildNameToVk();

        private struct ParsedKey
        {
            public int Vk;
            public bool RequiresShift;
            public ParsedKey(int vk, bool requiresShift) { Vk = vk; RequiresShift = requiresShift; }
        }

        private static Dictionary<int, string> BuildVkToName()
        {
            Dictionary<int, string> d = new Dictionary<int, string>();
            for (int c = 'A'; c <= 'Z'; c++) d[c] = ((char)c).ToString();
            for (int n = 0; n <= 9; n++) d[0x30 + n] = n.ToString(CultureInfo.InvariantCulture);
            for (int f = 0; f <= 23; f++) d[VK_F1 + f] = "F" + (f + 1).ToString(CultureInfo.InvariantCulture);
            for (int p = 0; p <= 9; p++) d[VK_NUMPAD0 + p] = "NumPad" + p.ToString(CultureInfo.InvariantCulture);

            d[VK_BACK] = "Backspace";
            d[VK_TAB] = "Tab";
            d[VK_RETURN] = "Enter";
            d[VK_PAUSE] = "Pause";
            d[VK_CAPITAL] = "CapsLock";
            d[VK_ESCAPE] = "Escape";
            d[VK_SPACE] = "Space";
            d[VK_PRIOR] = "PageUp";
            d[VK_NEXT] = "PageDown";
            d[VK_END] = "End";
            d[VK_HOME] = "Home";
            d[VK_LEFT] = "Left";
            d[VK_UP] = "Up";
            d[VK_RIGHT] = "Right";
            d[VK_DOWN] = "Down";
            d[VK_SNAPSHOT] = "PrintScreen";
            d[VK_INSERT] = "Insert";
            d[VK_DELETE] = "Delete";
            d[VK_MULTIPLY] = "NumPadMultiply";
            d[VK_ADD] = "NumPadAdd";
            d[VK_SEPARATOR] = "NumPadSeparator";
            d[VK_SUBTRACT] = "NumPadSubtract";
            d[VK_DECIMAL] = "NumPadDecimal";
            d[VK_DIVIDE] = "NumPadDivide";
            d[VK_NUMLOCK] = "NumLock";
            d[VK_SCROLL] = "ScrollLock";
            d[VK_APPS] = "Apps";

            // OEM 键使用符号作为规范名（可读性最好），别名表里再补充 OemXxx 写法
            d[VK_OEM_1] = ";";
            d[VK_OEM_PLUS] = "=";
            d[VK_OEM_COMMA] = ",";
            d[VK_OEM_MINUS] = "-";
            d[VK_OEM_PERIOD] = ".";
            d[VK_OEM_2] = "/";
            d[VK_OEM_3] = "`";
            d[VK_OEM_4] = "[";
            d[VK_OEM_5] = "\\";
            d[VK_OEM_6] = "]";
            d[VK_OEM_7] = "'";
            return d;
        }

        private static Dictionary<string, ParsedKey> BuildNameToVk()
        {
            Dictionary<string, ParsedKey> d = new Dictionary<string, ParsedKey>(StringComparer.OrdinalIgnoreCase);

            foreach (KeyValuePair<int, string> kv in VkToName)
                d[kv.Value] = new ParsedKey(kv.Key, false);

            // 别名：兼容 WPF Key 枚举名与常见写法
            AddAliases(d, VK_OEM_1, "Oem1", "OemSemicolon", "Semicolon", ";");
            AddAliases(d, VK_OEM_PLUS, "OemPlus", "Plus", "=", "Equal");
            AddAliases(d, VK_OEM_COMMA, "OemComma", "Comma", ",");
            AddAliases(d, VK_OEM_MINUS, "OemMinus", "Minus", "-", "Dash", "Hyphen");
            AddAliases(d, VK_OEM_PERIOD, "OemPeriod", "Period", "Dot", ".");
            AddAliases(d, VK_OEM_2, "Oem2", "OemQuestion", "Slash", "Question", "/");
            AddAliases(d, VK_OEM_3, "Oem3", "OemTilde", "Tilde", "Backtick", "Grave", "`");
            AddAliases(d, VK_OEM_4, "Oem4", "OemOpenBrackets", "OpenBrackets", "LeftBracket", "[");
            AddAliases(d, VK_OEM_5, "Oem5", "OemPipe", "Pipe", "Backslash", "\\");
            AddAliases(d, VK_OEM_6, "Oem6", "OemCloseBrackets", "CloseBrackets", "RightBracket", "]");
            AddAliases(d, VK_OEM_7, "Oem7", "OemQuotes", "Quote", "Quotes", "Apostrophe", "'");
            AddAliases(d, VK_RETURN, "Return", "Enter");
            AddAliases(d, VK_BACK, "Back", "Backspace");
            AddAliases(d, VK_ESCAPE, "Esc", "Escape");
            AddAliases(d, VK_SPACE, "Space", "Spacebar");
            AddAliases(d, VK_SNAPSHOT, "PrintScreen", "PrtSc", "PrtScn", "SysRq");
            AddAliases(d, VK_APPS, "Apps", "Application", "ContextMenu", "Menu");
            AddAliases(d, VK_CAPITAL, "CapsLock", "Capital");
            AddAliases(d, VK_PRIOR, "PageUp", "Prior", "PgUp");
            AddAliases(d, VK_NEXT, "PageDown", "Next", "PgDn");
            AddAliases(d, VK_MULTIPLY, "NumPadMultiply", "NumPad*", "Multiply");
            AddAliases(d, VK_ADD, "NumPadAdd", "NumPad+");
            AddAliases(d, VK_SUBTRACT, "NumPadSubtract", "NumPad-", "Subtract");
            AddAliases(d, VK_DECIMAL, "NumPadDecimal", "NumPad.", "Decimal");
            AddAliases(d, VK_DIVIDE, "NumPadDivide", "NumPad/", "Divide");
            for (int p = 0; p <= 9; p++) AddAliases(d, VK_NUMPAD0 + p, "NumPad" + p, "Numpad" + p);
            for (int n = 0; n <= 9; n++) AddAliases(d, 0x30 + n, "D" + n, n.ToString(CultureInfo.InvariantCulture));
            for (int c = 'A'; c <= 'Z'; c++) AddAliases(d, c, ((char)c).ToString());
            for (int f = 0; f <= 23; f++) AddAliases(d, VK_F1 + f, "F" + (f + 1));

            // 需要 Shift 的符号写法
            foreach (KeyValuePair<char, int> kv in ShiftedSymbolToVk)
                d[kv.Key.ToString()] = new ParsedKey(kv.Value, true);

            return d;
        }

        private static void AddAliases(Dictionary<string, ParsedKey> d, int vk, params string[] aliases)
        {
            foreach (string a in aliases)
                if (!d.ContainsKey(a)) d[a] = new ParsedKey(vk, false);
        }

        /// <summary>取得虚拟键码的规范显示名；未知键码返回 "VK0xNN"。</summary>
        public static string GetCanonicalName(int vk)
        {
            string name;
            if (VkToName.TryGetValue(vk, out name)) return name;
            return "VK0x" + vk.ToString("X2", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// 解析主键名。支持字母、数字、F1–F24、NumPad、OEM 符号及其别名。
        /// 返回 false 表示无法识别或该键不能作为主键（例如纯修饰键名）。
        /// </summary>
        public static bool TryParseKey(string token, out int vk, out bool requiresShift)
        {
            vk = 0;
            requiresShift = false;
            if (string.IsNullOrEmpty(token)) return false;

            string t = token.Trim();
            if (t.Length == 0) return false;

            // 纯修饰键名不能当主键
            if (IsModifierName(t)) return false;

            ParsedKey pk;
            if (!NameToVk.TryGetValue(t, out pk))
            {
                // 单字符但不在表里：尝试直接当作字符
                if (t.Length == 1)
                {
                    char ch = t[0];
                    if (ch >= 'a' && ch <= 'z') { vk = ch - 32; return true; }
                    if (ch >= 'A' && ch <= 'Z') { vk = ch; return true; }
                    if (ch >= '0' && ch <= '9') { vk = 0x30 + (ch - '0'); return true; }
                }
                return false;
            }

            vk = pk.Vk;
            requiresShift = pk.RequiresShift;
            return true;
        }

        public static bool IsModifierName(string token)
        {
            if (string.IsNullOrEmpty(token)) return false;
            switch (token.Trim().ToUpperInvariant())
            {
                case "CTRL":
                case "CONTROL":
                case "ALT":
                case "OPTION":
                case "SHIFT":
                case "WIN":
                case "WINDOWS":
                case "LWIN":
                case "RWIN":
                case "LSHIFT":
                case "RSHIFT":
                case "LCONTROL":
                case "RCONTROL":
                case "LMENU":
                case "RMENU":
                    return true;
                default:
                    return false;
            }
        }

        public static bool IsModifierVk(int vk)
        {
            switch (vk)
            {
                case VK_SHIFT:
                case VK_CONTROL:
                case VK_MENU:
                case VK_LWIN:
                case VK_RWIN:
                case VK_LSHIFT:
                case VK_RSHIFT:
                case VK_LCONTROL:
                case VK_RCONTROL:
                case VK_LMENU:
                case VK_RMENU:
                    return true;
                default:
                    return false;
            }
        }

        public static bool IsFunctionKey(int vk)
        {
            return vk >= VK_F1 && vk <= VK_F24;
        }
    }
}
