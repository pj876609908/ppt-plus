using System.Collections.Generic;
using System.Linq;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>冲突检测策略测试（规划 §4.5）。</summary>
    public class ConflictDetectorTests
    {
        private static ShortcutBinding Make(string key, string commandId = "align_left", string id = "b1")
        {
            ShortcutBinding b = new ShortcutBinding { Id = id, Key = key, CommandId = commandId };
            KeyChord chord;
            string err;
            Assert.True(KeyChord.TryParse(key, out chord, out err), err);
            b.Chord = chord;
            b.Key = chord.ToDisplayString();
            return b;
        }

        private static List<ConflictInfo> OfSeverity(IEnumerable<ConflictInfo> list, ConflictSeverity sev)
        {
            return list.Where(c => c.Severity == sev).ToList();
        }

        [Fact]
        public void DuplicateChord_IsBlockingError()
        {
            List<ShortcutBinding> existing = new List<ShortcutBinding> { Make("Ctrl+Shift+L", "align_left", "b1") };
            ConflictDetector d = new ConflictDetector(existing);

            List<ConflictInfo> conflicts = d.Check(Make("Ctrl+Shift+L", "copy_cmd", "b2"), null);

            List<ConflictInfo> errors = OfSeverity(conflicts, ConflictSeverity.Error);
            Assert.Contains(errors, c => c.Source == "内部重复");
            Assert.True(ConflictDetector.HasBlockingConflict(conflicts));
        }

        [Fact]
        public void SingleKey_BlockedByDefault_AllowedWhenSettingEnabled()
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());

            // 默认：单键是不可覆盖的 Error，保存会被拦下
            List<ConflictInfo> off = d.Check(Make("C", "align_left", "b1"), null);
            Assert.Contains(OfSeverity(off, ConflictSeverity.Error), c => c.Source == "输入安全");
            Assert.True(ConflictDetector.HasBlockingConflict(off));

            // 开启 allowSingleKeyShortcuts 后：字母单键不再被判为输入安全问题
            d.AllowSingleKeyShortcuts = true;
            List<ConflictInfo> on = d.Check(Make("C", "align_left", "b1"), null);
            Assert.DoesNotContain(OfSeverity(on, ConflictSeverity.Error), c => c.Source == "输入安全");
            Assert.False(ConflictDetector.HasBlockingConflict(on));

            // 但导航键即使开启也仍然是不可覆盖的 Error
            List<ConflictInfo> nav = d.Check(Make("Left", "align_left", "b1"), null);
            Assert.Contains(OfSeverity(nav, ConflictSeverity.Error), c => c.Source == "输入安全");
            Assert.True(ConflictDetector.HasBlockingConflict(nav));
        }

        [Fact]
        public void EditingSameBinding_DoesNotConflictWithItself()
        {
            ShortcutBinding self = Make("Ctrl+Shift+L", "align_left", "b1");
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding> { self });

            List<ConflictInfo> conflicts = d.Check(Make("Ctrl+Shift+L", "align_left", "b1"), "b1");

            Assert.DoesNotContain(conflicts, c => c.Source == "内部重复");
        }

        [Fact]
        public void EquivalentSpelling_IsStillADuplicate()
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding> { Make("Ctrl+:", "align_left", "b1") });
            List<ConflictInfo> conflicts = d.Check(Make("Ctrl+Shift+;", "copy_cmd", "b2"), null);
            Assert.Contains(conflicts, c => c.Source == "内部重复");
        }

        [Fact]
        public void PowerPointBuiltIn_IsWarningAndOverridable()
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());

            ShortcutBinding candidate = Make("Ctrl+C", "align_left");
            List<ConflictInfo> conflicts = d.Check(candidate, null);

            ConflictInfo builtIn = conflicts.FirstOrDefault(c => c.Source == "PowerPoint 原生");
            Assert.NotNull(builtIn);
            Assert.Equal(ConflictSeverity.Warning, builtIn.Severity);
            Assert.True(builtIn.CanOverride);
            Assert.True(ConflictDetector.HasWarning(conflicts));
            Assert.False(ConflictDetector.HasBlockingConflict(conflicts));
        }

        [Fact]
        public void PowerPointBuiltIn_WarningDisappearsAfterUserConfirmsOverride()
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());

            ShortcutBinding candidate = Make("Ctrl+C", "align_left");
            candidate.OverrideBuiltIn = true;

            List<ConflictInfo> conflicts = d.Check(candidate, null);
            Assert.DoesNotContain(conflicts, c => c.Source == "PowerPoint 原生");
        }

        [Theory]
        [InlineData("Win+L")]
        [InlineData("Win+D")]
        [InlineData("Win+E")]
        [InlineData("Ctrl+Shift+Escape")]
        [InlineData("Alt+Tab")]
        [InlineData("Alt+F4")]
        public void WindowsReserved_IsBlockingError(string key)
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(Make(key, "align_left"), null);
            Assert.True(ConflictDetector.HasBlockingConflict(conflicts),
                key + " 应当被判定为阻止性冲突");
        }

        [Fact]
        public void AnyWindowsKeyCombo_IsBlocked()
        {
            // 以 Win 为主的组合由 Shell 优先处理，插件无法可靠拦截
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(Make("Ctrl+Win+K", "align_left"), null);
            Assert.Contains(conflicts, c => c.Source == "Windows 保留" && !c.CanOverride);
        }

        [Theory]
        [InlineData("Ctrl+Space")]
        [InlineData("Shift+Space")]
        public void ImeHotkeys_AreWarningNotError(string key)
        {
            // 中文输入法高频占用，但不能一律禁止——提示后允许用户自行决定
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(Make(key, "align_left"), null);

            Assert.True(ConflictDetector.HasWarning(conflicts));
            Assert.DoesNotContain(conflicts, c => c.Severity == ConflictSeverity.Error && !c.CanOverride);
        }

        [Fact]
        public void UnmodifiedLetterKey_IsRejected()
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(Make("L", "align_left"), null);
            Assert.Contains(conflicts, c => c.Source == "输入安全" && !c.CanOverride);
        }

        [Fact]
        public void UnmodifiedFunctionKey_IsAllowed()
        {
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(Make("F9", "align_left"), null);
            Assert.DoesNotContain(conflicts, c => c.Source == "输入安全");
        }

        [Fact]
        public void InvalidKey_ProducesFormatError()
        {
            ShortcutBinding bad = new ShortcutBinding { Id = "b1", Key = "Ctrl+NoSuchKey", CommandId = "align_left" };
            KeyChord chord;
            string err;
            Assert.False(KeyChord.TryParse(bad.Key, out chord, out err));
            bad.Chord = chord;
            bad.ParseError = err;

            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(bad, null);
            Assert.Contains(conflicts, c => c.Source == "格式错误" && !c.CanOverride);
        }

        [Fact]
        public void ThirdPartyDisclaimer_IsAlwaysPresent()
        {
            // 规划 §4.5：不宣称绝对无冲突
            ConflictDetector d = new ConflictDetector(new List<ShortcutBinding>());
            List<ConflictInfo> conflicts = d.Check(Make("Ctrl+Alt+Q", "align_left"), null);
            Assert.Contains(conflicts, c => c.Source == "第三方软件" && c.Severity == ConflictSeverity.Info);
        }
    }
}
