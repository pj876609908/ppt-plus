using System;
using PPTShortcutMaster.Core.Keyboard;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 快捷键解析与规范化测试（规划 §7.3）。
    /// 规范化很关键：配置里存的形式必须与键盘钩子构造出的 KeyChord 完全一致，
    /// 否则「界面上录到的」和「实际能匹配上的」会是两个不同的东西。
    /// </summary>
    public class KeyChordTests
    {
        // KeyNames 没有为单个字母定义常量，这里用字面值（Win32 中 'A'-'Z' 即 0x41-0x5A）
        private const int VK_L = 0x4C;
        private const int VK_C = 0x43;

        [Fact]
        public void Parse_CtrlShiftL_ProducesExpectedChord()
        {
            KeyChord c;
            string err;
            Assert.True(KeyChord.TryParse("Ctrl+Shift+L", out c, out err), err);
            Assert.Equal(KeyModifiers.Control | KeyModifiers.Shift, c.Modifiers);
            Assert.Equal(VK_L, c.Key);
            Assert.Equal("Ctrl+Shift+L", c.ToDisplayString());
        }

        [Theory]
        [InlineData("Ctrl+Shift+L")]
        [InlineData("ctrl+shift+l")]
        [InlineData("Control+Shift+L")]
        [InlineData("Shift+Ctrl+L")]        // 顺序无关，输出按 Ctrl,Alt,Shift,Win 规范化
        [InlineData("Ctrl Shift L")]        // 空格分隔
        [InlineData(" Ctrl+Shift+L ")]
        public void Parse_Variants_AllNormalizeToSameChord(string text)
        {
            KeyChord expected = KeyChord.Parse("Ctrl+Shift+L");
            KeyChord actual = KeyChord.Parse(text);
            Assert.Equal(expected, actual);
            Assert.Equal("Ctrl+Shift+L", actual.ToDisplayString());
        }

        [Fact]
        public void Parse_ShiftedSymbol_NormalizesToBaseKeyPlusShift()
        {
            // "Ctrl+:" 与 "Ctrl+Shift+;" 是同一物理组合，必须归一化为同一个 Chord
            KeyChord a = KeyChord.Parse("Ctrl+:");
            KeyChord b = KeyChord.Parse("Ctrl+Shift+;");
            Assert.Equal(b, a);
            Assert.Equal(KeyNames.VK_OEM_1, a.Key);
            Assert.True((a.Modifiers & KeyModifiers.Shift) == KeyModifiers.Shift);
        }

        [Fact]
        public void Parse_PlusAsMainKey_DoesNotImplyShift()
        {
            // "Ctrl++" 里的 '+' 是主键本身，不能被当成 Shift+等号
            KeyChord c = KeyChord.Parse("Ctrl++");
            Assert.Equal(KeyNames.VK_OEM_PLUS, c.Key);
            Assert.Equal(KeyModifiers.Control, c.Modifiers);

            KeyChord explicitName = KeyChord.Parse("Ctrl+Plus");
            Assert.Equal(c, explicitName);
        }

        [Theory]
        [InlineData("Alt+W", KeyModifiers.Alt)]
        [InlineData("Ctrl+Alt+G", KeyModifiers.Control | KeyModifiers.Alt)]
        [InlineData("Shift+F2", KeyModifiers.Shift)]
        [InlineData("Ctrl+Alt+Shift+1", KeyModifiers.Control | KeyModifiers.Alt | KeyModifiers.Shift)]
        public void Parse_PlanExamples_RoundTrip(string text, KeyModifiers expectedMods)
        {
            KeyChord c = KeyChord.Parse(text);
            Assert.Equal(expectedMods, c.Modifiers);
            Assert.Equal(text, c.ToDisplayString());   // 规划 §7.3 给出的规范化示例本身就是规范形式
            Assert.True(c.IsValid);
        }

        [Theory]
        [InlineData("F1")]
        [InlineData("F24")]
        [InlineData("NumPad5")]
        [InlineData("PageUp")]
        [InlineData("Insert")]
        [InlineData("Escape")]
        [InlineData("OemComma")]
        [InlineData(",")]
        public void Parse_KeyNames_AreRecognized(string name)
        {
            KeyChord c;
            string err;
            Assert.True(KeyChord.TryParse("Ctrl+" + name, out c, out err), err);
            Assert.True(c.IsValid);
        }

        [Theory]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("Ctrl")]                 // 只有修饰键
        [InlineData("Ctrl+Alt")]
        [InlineData("Ctrl+NoSuchKey")]
        [InlineData("Shift")]
        public void Parse_InvalidInputs_Fail(string text)
        {
            KeyChord c;
            string err;
            Assert.False(KeyChord.TryParse(text, out c, out err));
            Assert.False(string.IsNullOrEmpty(err));
        }

        [Fact]
        public void IsBindable_RequiresModifierExceptForFunctionKeys()
        {
            string reason;

            // 无修饰键的普通键会破坏正常输入，禁止绑定
            Assert.False(KeyChord.Parse("L").IsBindable(out reason));
            Assert.False(string.IsNullOrEmpty(reason));

            Assert.True(KeyChord.Parse("Ctrl+L").IsBindable(out reason));
            Assert.True(KeyChord.Parse("F5").IsBindable(out reason));
            Assert.True(KeyChord.Parse("Shift+F5").IsBindable(out reason));

            // Win 组合由 Shell 优先处理，无法可靠拦截
            Assert.False(KeyChord.Parse("Win+L").IsBindable(out reason));
            Assert.False(KeyChord.Parse("Ctrl+Win+L").IsBindable(out reason));
        }

        [Fact]
        public void IsBindable_SingleKey_OnlyAllowedWhenOptedIn()
        {
            string reason;

            // 默认仍然禁止：无修饰键的字母会打断正常输入
            Assert.False(KeyChord.Parse("C").IsBindable(out reason));
            Assert.False(KeyChord.Parse("C").IsBindable(false, out reason));
            Assert.False(string.IsNullOrEmpty(reason));

            // 显式开启后，字母键可以绑（用户的 C=居中 / L=左对齐 / R=右对齐 场景）
            Assert.True(KeyChord.Parse("C").IsBindable(true, out reason));
            Assert.True(KeyChord.Parse("L").IsBindable(true, out reason));
            Assert.True(KeyChord.Parse("R").IsBindable(true, out reason));

            // 功能键本来就允许，开关不影响
            Assert.True(KeyChord.Parse("F5").IsBindable(true, out reason));

            // Win 组合无论开关都禁止（Shell 优先处理，钩子拦不住）
            Assert.False(KeyChord.Parse("Win+L").IsBindable(true, out reason));
        }

        [Theory]
        // 导航与编辑必需键：即使开启了单键绑定也一律不允许占用，
        // 否则用户连移动选中对象、进入文本编辑、删除对象都做不了。
        [InlineData(0x08)]  // VK_BACK
        [InlineData(0x09)]  // VK_TAB
        [InlineData(0x0D)]  // VK_RETURN
        [InlineData(0x1B)]  // VK_ESCAPE
        [InlineData(0x20)]  // VK_SPACE
        [InlineData(0x21)]  // VK_PRIOR  (PageUp)
        [InlineData(0x22)]  // VK_NEXT   (PageDown)
        [InlineData(0x23)]  // VK_END
        [InlineData(0x24)]  // VK_HOME
        [InlineData(0x25)]  // VK_LEFT
        [InlineData(0x26)]  // VK_UP
        [InlineData(0x27)]  // VK_RIGHT
        [InlineData(0x28)]  // VK_DOWN
        [InlineData(0x2D)]  // VK_INSERT
        [InlineData(0x2E)]  // VK_DELETE
        public void IsBindable_ReservedNavigationKeys_NeverAllowedAsSingleKey(int vk)
        {
            string reason;
            KeyChord chord = new KeyChord(KeyModifiers.None, vk);
            Assert.False(chord.IsBindable(true, out reason));
            Assert.False(string.IsNullOrEmpty(reason));
        }

        [Fact]
        public void Equality_IsBasedOnModifiersAndKey()
        {
            KeyChord a = new KeyChord(KeyModifiers.Control, VK_C);
            KeyChord b = new KeyChord(KeyModifiers.Control, VK_C);
            KeyChord c = new KeyChord(KeyModifiers.Control | KeyModifiers.Shift, VK_C);

            Assert.Equal(a, b);
            Assert.True(a == b);
            Assert.Equal(a.GetHashCode(), b.GetHashCode());
            Assert.NotEqual(a, c);
            Assert.True(a != c);
        }

        [Fact]
        public void DictionaryLookup_ByChord_Works()
        {
            System.Collections.Generic.Dictionary<KeyChord, string> map =
                new System.Collections.Generic.Dictionary<KeyChord, string>();
            map[KeyChord.Parse("Ctrl+Shift+L")] = "align_left";

            // 用钩子侧构造的 Chord 查询，必须命中界面侧写入的同一条目
            KeyChord fromHook = new KeyChord(KeyModifiers.Control | KeyModifiers.Shift, VK_L);
            Assert.True(map.ContainsKey(fromHook));
            Assert.Equal("align_left", map[fromHook]);
        }
    }
}
