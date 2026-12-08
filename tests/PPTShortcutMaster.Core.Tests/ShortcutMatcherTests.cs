using System;
using System.Collections.Generic;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 匹配引擎测试。重点覆盖规划 §7.2 的上下文保护策略：
    /// 上下文不明确时必须放行按键，绝不能误吞输入。
    /// </summary>
    public class ShortcutMatcherTests
    {
        private const string CatalogJson = @"{
          ""version"": 1,
          ""commands"": [
            {""id"":""align_left"",""name"":""左对齐"",""category"":""Alignment"",""executionType"":""Interop"",
             ""availability"":""Verified"",""contexts"":[""MultipleShapes""],""minShapeCount"":2},
            {""id"":""copy_cmd"",""name"":""复制"",""category"":""Edit"",""executionType"":""Mso"",""commandId"":""Copy"",
             ""availability"":""Verified"",""contexts"":[""Any""]},
            {""id"":""unverified_cmd"",""name"":""未验证"",""category"":""Edit"",""executionType"":""Mso"",""commandId"":""Nope"",
             ""availability"":""Unverified"",""contexts"":[""Any""]},
            {""id"":""unsupported_cmd"",""name"":""不支持"",""category"":""Edit"",""executionType"":""Mso"",""commandId"":""Dead"",
             ""availability"":""Unsupported"",""contexts"":[""Any""]},
            {""id"":""bold_cmd"",""name"":""加粗"",""category"":""Text"",""executionType"":""Mso"",""commandId"":""Bold"",
             ""availability"":""Verified"",""contexts"":[""TextEditing"",""ShapeSelected""]},
            {""id"":""show_cmd"",""name"":""放映中可用"",""category"":""View"",""executionType"":""Mso"",""commandId"":""X"",
             ""availability"":""Verified"",""contexts"":[""SlideShow""]}
          ]
        }";

        private static CommandRegistry BuildRegistry()
        {
            CommandRegistry r = new CommandRegistry();
            JsonValue root;
            string err;
            Assert.True(JsonParser.TryParse(CatalogJson, out root, out err), err);
            r.Load(root);
            return r;
        }

        private static ShortcutMatcher BuildMatcher(params ShortcutBinding[] bindings)
        {
            ShortcutMatcher m = new ShortcutMatcher(BuildRegistry());
            m.Rebuild(bindings);
            return m;
        }

        private static ShortcutBinding Binding(string key, string commandId, bool enabled = true)
        {
            ShortcutBinding b = new ShortcutBinding();
            b.Key = key;
            b.CommandId = commandId;
            b.Enabled = enabled;
            KeyChord c;
            string err;
            Assert.True(KeyChord.TryParse(key, out c, out err), err);
            b.Chord = c;
            return b;
        }

        private static KeyEventInfo KeyDown(string chordText)
        {
            KeyChord c = KeyChord.Parse(chordText);
            return new KeyEventInfo
            {
                IsDown = true,
                VirtualKey = c.Key,
                Modifiers = c.Modifiers
            };
        }

        private static KeyContext Ctx(ContextState state, int shapes,
            bool foregroundIsHost = true, bool modal = false, bool paused = false)
        {
            return new KeyContext
            {
                Host = new HostContextSnapshot(state, shapes, 1, DateTime.UtcNow),
                ForegroundIsHost = foregroundIsHost,
                ForegroundIsModal = modal,
                ListeningPaused = paused
            };
        }

        // ---------------- 命中 ----------------

        [Fact]
        public void Match_MultipleShapesSelected_Hits()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"), Ctx(ContextState.MultipleShapes, 3));
            Assert.Equal(MatchStatus.Hit, r.Status);
            Assert.True(r.ShouldSwallow);
            Assert.Equal("align_left", r.Command.Id);
        }

        [Fact]
        public void Match_UnboundKey_PassesThrough()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+K"), Ctx(ContextState.MultipleShapes, 3));
            Assert.Equal(MatchStatus.NotBound, r.Status);
            Assert.False(r.ShouldSwallow);
        }

        [Fact]
        public void Match_DisabledBinding_PassesThrough()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left", enabled: false));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"), Ctx(ContextState.MultipleShapes, 3));
            Assert.Equal(MatchStatus.NotBound, r.Status);
            Assert.False(r.ShouldSwallow);
        }

        // ---------------- 上下文保护（§7.2）----------------

        [Fact]
        public void Match_NotForegroundHost_PassesThrough()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"),
                Ctx(ContextState.MultipleShapes, 3, foregroundIsHost: false));
            Assert.Equal(MatchStatus.NotBound, r.Status);
            Assert.False(r.ShouldSwallow);
        }

        [Fact]
        public void Match_Paused_PassesThrough()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"),
                Ctx(ContextState.MultipleShapes, 3, paused: true));
            Assert.Equal(MatchStatus.NotBound, r.Status);
        }

        [Fact]
        public void Match_ModalDialog_PassesThrough()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"),
                Ctx(ContextState.MultipleShapes, 3, modal: true));
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.False(r.ShouldSwallow);
            Assert.Contains("模态", r.Reason);
        }

        [Fact]
        public void Match_StaleSnapshot_PassesThrough()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            KeyContext ctx = new KeyContext
            {
                // 快照过期（远超 MaxSnapshotAge）=> 上下文不可信 => 放行
                Host = new HostContextSnapshot(ContextState.MultipleShapes, 3, 1, DateTime.UtcNow.AddSeconds(-30)),
                ForegroundIsHost = true,
                ForegroundIsModal = false,
                ListeningPaused = false
            };
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"), ctx);
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.False(r.ShouldSwallow);
            Assert.False(ctx.IsContextReliable);
        }

        [Fact]
        public void Match_WrongContext_Blocks()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            // align_left 只允许 MultipleShapes；单选时不放行执行但也不能吞键
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"), Ctx(ContextState.SingleShape, 1));
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.False(r.ShouldSwallow);
        }

        [Fact]
        public void Match_InsufficientShapeCount_Blocks()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+L"), Ctx(ContextState.MultipleShapes, 1));
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.Contains("至少需要选中 2", r.Reason);
        }

        [Fact]
        public void Match_TextEditing_BlocksLayoutButAllowsTextCommand()
        {
            ShortcutMatcher m = BuildMatcher(
                Binding("Ctrl+Shift+L", "align_left"),
                Binding("Ctrl+Shift+B", "bold_cmd"));

            ShortcutMatch layout = m.Match(KeyDown("Ctrl+Shift+L"), Ctx(ContextState.TextEditing, 1));
            Assert.Equal(MatchStatus.Blocked, layout.Status);
            Assert.False(layout.ShouldSwallow);
            Assert.Contains("正在编辑文本", layout.Reason);

            ShortcutMatch bold = m.Match(KeyDown("Ctrl+Shift+B"), Ctx(ContextState.TextEditing, 1));
            Assert.Equal(MatchStatus.Hit, bold.Status);
            Assert.True(bold.ShouldSwallow);
        }

        [Fact]
        public void Match_SingleKeyBinding_FiresOnlyInDeclaredContext_NeverSwallowsTyping()
        {
            // 用户场景：把左对齐绑到单键 L（设置里开启 allowSingleKeyShortcuts 后才允许这样绑）。
            //
            // 单键绑定能成立，靠的是命令自己声明的 contexts：align_left 只在
            // MultipleShapes 下可执行。所以正在文本框里打字时按 L 必须原样放行，
            // 否则用户就再也打不出字母 L 了——这是单键功能唯一不可让步的安全边界。
            ShortcutMatcher m = BuildMatcher(Binding("L", "align_left"));

            Assert.Equal(MatchStatus.Hit,
                m.Match(KeyDown("L"), Ctx(ContextState.MultipleShapes, 3)).Status);

            ShortcutMatch typing = m.Match(KeyDown("L"), Ctx(ContextState.TextEditing, 1));
            Assert.Equal(MatchStatus.Blocked, typing.Status);
            Assert.False(typing.ShouldSwallow);
            Assert.Contains("正在编辑文本", typing.Reason);

            // 选中数量不够 / 没有选择时同样放行，不能吞按键
            Assert.Equal(MatchStatus.Blocked,
                m.Match(KeyDown("L"), Ctx(ContextState.SingleShape, 1)).Status);
            Assert.Equal(MatchStatus.Blocked,
                m.Match(KeyDown("L"), Ctx(ContextState.NoSelection, 0)).Status);
        }

        [Fact]
        public void Match_SlideShow_BlocksByDefault_AllowsWhenDeclared()
        {
            ShortcutMatcher m = BuildMatcher(
                Binding("Ctrl+Shift+L", "align_left"),
                Binding("Ctrl+Shift+N", "show_cmd"));

            Assert.Equal(MatchStatus.Blocked,
                m.Match(KeyDown("Ctrl+Shift+L"), Ctx(ContextState.SlideShow, 0)).Status);

            Assert.Equal(MatchStatus.Hit,
                m.Match(KeyDown("Ctrl+Shift+N"), Ctx(ContextState.SlideShow, 0)).Status);
        }

        // ---------------- 可用性分级（§5.2）----------------

        [Fact]
        public void Match_UnverifiedCommand_BlockedByDefault()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+U", "unverified_cmd"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+U"), Ctx(ContextState.NoSelection, 0));
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.Contains("Unverified", r.Reason);
        }

        [Fact]
        public void Match_UnverifiedCommand_AllowedWhenSettingEnabled()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+U", "unverified_cmd"));
            m.Options = new MatcherOptions { AllowUnverifiedCommands = true };
            Assert.Equal(MatchStatus.Hit,
                m.Match(KeyDown("Ctrl+Shift+U"), Ctx(ContextState.NoSelection, 0)).Status);
        }

        [Fact]
        public void Match_UnverifiedCommand_AllowedWhenBindingOptsIn()
        {
            ShortcutBinding b = Binding("Ctrl+Shift+U", "unverified_cmd");
            b.AllowUnverified = true;
            ShortcutMatcher m = BuildMatcher(b);
            Assert.Equal(MatchStatus.Hit,
                m.Match(KeyDown("Ctrl+Shift+U"), Ctx(ContextState.NoSelection, 0)).Status);
        }

        [Fact]
        public void Match_UnsupportedCommand_AlwaysBlocked()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+D", "unsupported_cmd"));
            m.Options = new MatcherOptions { AllowUnverifiedCommands = true };
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+D"), Ctx(ContextState.NoSelection, 0));
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.False(r.ShouldSwallow);
        }

        [Fact]
        public void Match_UnknownCommandId_Blocks()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+Z", "does_not_exist"));
            ShortcutMatch r = m.Match(KeyDown("Ctrl+Shift+Z"), Ctx(ContextState.NoSelection, 0));
            Assert.Equal(MatchStatus.Blocked, r.Status);
            Assert.Contains("不存在", r.Reason);
        }

        // ---------------- 内部冲突（FR-007）----------------

        [Fact]
        public void DetectInternalConflicts_FindsDuplicateChords()
        {
            List<ShortcutBinding> bindings = new List<ShortcutBinding>
            {
                Binding("Ctrl+Shift+L", "align_left"),
                Binding("Ctrl+Shift+L", "copy_cmd"),
                Binding("Ctrl+Alt+X", "copy_cmd")
            };

            List<ConflictGroup> groups = ShortcutMatcher.DetectInternalConflicts(bindings);
            Assert.Single(groups);
            Assert.Equal(2, groups[0].Bindings.Count);
            Assert.Equal("Ctrl+Shift+L", groups[0].Chord.ToDisplayString());
        }

        [Fact]
        public void Rebuild_NormalizesEquivalentSpellings_SoTheyCollide()
        {
            // "Ctrl+:" 与 "Ctrl+Shift+;" 是同一个物理组合，应被识别为冲突
            List<ConflictGroup> groups = ShortcutMatcher.DetectInternalConflicts(new[]
            {
                Binding("Ctrl+:", "align_left"),
                Binding("Ctrl+Shift+;", "copy_cmd")
            });
            Assert.Single(groups);
        }

        [Fact]
        public void Match_KeyUp_IsIgnored()
        {
            ShortcutMatcher m = BuildMatcher(Binding("Ctrl+Shift+L", "align_left"));
            KeyChord c = KeyChord.Parse("Ctrl+Shift+L");
            KeyEventInfo up = new KeyEventInfo { IsDown = false, VirtualKey = c.Key, Modifiers = c.Modifiers };
            Assert.Equal(MatchStatus.NotBound, m.Match(up, Ctx(ContextState.MultipleShapes, 3)).Status);
        }
    }
}
