using System;
using System.Collections.Generic;
using System.Linq;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;
using PPTShortcutMaster.Office;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 命令库与默认方案的一致性测试。
    ///
    /// 这些断言的作用是防止「目录与实现漂移」：命令库由 tools/gen-commands.ps1 从
    /// commands.table.txt 生成，排版命令由 CommandExecutor 实现，默认方案写在 defaults.json，
    /// 三者分开维护，很容易出现「命令库里有、代码里没实现」或「默认绑定指向未验证命令」。
    /// </summary>
    public class CommandCatalogTests
    {
        private static readonly JsonObject RawCatalog = LoadRawCatalog();
        private static readonly CommandRegistry Registry = LoadRegistry(RawCatalog);

        private static JsonObject LoadRawCatalog()
        {
            // 资源内嵌在 Core 程序集里，不是测试程序集
            string text = CommandRegistry.ReadEmbeddedText(
                typeof(CommandRegistry).Assembly, "PPTShortcutMaster.Data.commands.json");
            Assert.False(string.IsNullOrEmpty(text), "内嵌命令库资源缺失");
            JsonValue root;
            string err;
            Assert.True(JsonParser.TryParse(text, out root, out err), err);
            return root.AsObject();
        }

        private static CommandRegistry LoadRegistry(JsonObject raw)
        {
            CommandRegistry r = new CommandRegistry();
            r.Load(raw);
            return r;
        }

        // ---------------- 规模与结构（规划 §5.3 覆盖率目标）----------------

        [Fact]
        public void Catalog_MeetsCandidateCountTarget()
        {
            // 规划 §5.3：第一版建立 300+ 个候选命令记录
            Assert.True(Registry.Count >= 300,
                "候选命令记录应不少于 300 条，实际 " + Registry.Count);
        }

        [Fact]
        public void Catalog_HasNoDuplicateIds()
        {
            List<string> ids = Registry.All.Select(c => c.Id).ToList();
            IEnumerable<string> dupes = ids.GroupBy(x => x, StringComparer.OrdinalIgnoreCase)
                                           .Where(g => g.Count() > 1)
                                           .Select(g => g.Key);
            Assert.Empty(dupes);
        }

        [Fact]
        public void Catalog_AllCategoriesAreKnown()
        {
            HashSet<string> known = new HashSet<string>(
                CommandCategories.DisplayNames.Select(kv => kv.Key), StringComparer.OrdinalIgnoreCase);

            List<string> unknown = Registry.All
                .Where(c => !known.Contains(c.Category))
                .Select(c => c.Category)
                .Distinct()
                .ToList();

            Assert.True(unknown.Count == 0, "存在未登记的分类：" + string.Join(", ", unknown.ToArray()));
        }

        [Fact]
        public void Catalog_AllCommandsHaveChineseAndEnglishNames()
        {
            foreach (CommandDefinition c in Registry.All)
            {
                Assert.False(string.IsNullOrWhiteSpace(c.Name), c.Id + " 缺少中文名");
                Assert.False(string.IsNullOrWhiteSpace(c.NameEn), c.Id + " 缺少英文名");
            }
        }

        // ---------------- 可用性分级纪律（规划 §5.2）----------------

        [Fact]
        public void Catalog_MsoCommands_AreNeverClaimedVerifiedWithoutScanning()
        {
            // 规划 §2.2：命令库必须经过实际版本验证，不能仅凭命令名称推断可执行性。
            // 出厂命令库里所有 Mso 命令都必须是 Unverified，验证只能由 CommandScanner 写入。
            List<string> violations = Registry.All
                .Where(c => c.ExecutionType == ExecutionType.Mso && c.Availability != Availability.Unverified)
                .Select(c => c.Id + "=" + c.Availability)
                .ToList();

            Assert.True(violations.Count == 0,
                "以下原生命令被标为已验证，但出厂目录不可能实测过：" + string.Join(", ", violations.ToArray()));
        }

        [Fact]
        public void Catalog_InteropAndCustomCommands_AreVerified()
        {
            // 这些命令的行为由本插件代码实现，不依赖 idMso，可以直接标 Verified
            foreach (CommandDefinition c in Registry.All.Where(c =>
                c.ExecutionType == ExecutionType.Interop || c.ExecutionType == ExecutionType.Custom))
            {
                Assert.Equal(Availability.Verified, c.Availability);
            }
        }

        [Fact]
        public void Catalog_EveryMsoCommand_HasIdMsoAndCandidates()
        {
            JsonArray commands = RawCatalog.GetArray("commands");
            Assert.NotNull(commands);

            int msoCount = 0;
            foreach (JsonValue v in commands)
            {
                JsonObject o = v.AsObject();
                if (o.GetString("executionType", "") != "Mso") continue;
                msoCount++;

                string id = o.GetString("id", "?");
                Assert.False(string.IsNullOrWhiteSpace(o.GetString("commandId", null)),
                    id + " 缺少 commandId");

                JsonArray candidates = o.GetArray("idMsoCandidates");
                Assert.True(candidates != null, id + " 缺少 idMsoCandidates");
                Assert.True(candidates.Count >= 1, id + " 的候选拼写为空");

                // 首选 commandId 必须是候选之一，扫描器才能一致地覆写
                Assert.Contains(o.GetString("commandId", null), candidates.Select(x => x.AsString()));
            }

            Assert.True(msoCount > 200, "原生命令候选数量异常偏少：" + msoCount);
        }

        // ---------------- 命令库与执行器的覆盖度 ----------------

        [Fact]
        public void Executor_CoversEveryNonMsoCommand()
        {
            CommandExecutor executor = new CommandExecutor(null, Registry);
            List<string> missing = executor.FindUnhandledCommandIds();
            Assert.True(missing.Count == 0,
                "以下命令在命令库中声明但执行器没有实现：" + string.Join(", ", missing.ToArray()));
        }

        [Fact]
        public void Catalog_LayoutCommandsFromPlanSection6_AreAllPresent()
        {
            // 规划 §6 要求的 12 个基础排版命令
            string[] required =
            {
                "align_left", "align_right", "align_top", "align_bottom",
                "align_center_horizontal", "align_center_vertical",
                "distribute_horizontal", "distribute_vertical",
                "center_on_slide_horizontal", "center_on_slide_vertical",
                "equal_width", "equal_height"
            };
            foreach (string id in required)
                Assert.True(Registry.Contains(id), "缺少规划 §6 要求的命令：" + id);
        }

        [Fact]
        public void Catalog_CompositeCommand_DeclaresSubCommands()
        {
            CommandDefinition c = Registry.Get("center_on_slide");
            Assert.NotNull(c);
            Assert.Equal(ExecutionType.Composite, c.ExecutionType);
            Assert.Equal(new[] { "center_on_slide_horizontal", "center_on_slide_vertical" }, c.SubCommands.ToArray());
        }

        // ---------------- 默认方案 ----------------

        [Fact]
        public void DefaultProfile_EveryBindingPointsToAnExistingVerifiedCommand()
        {
            Profile p = DefaultProfileFactory.Create();
            Assert.NotEmpty(p.Shortcuts);

            foreach (ShortcutBinding b in p.Shortcuts)
            {
                Assert.True(b.HasValidChord, b.Key + " 解析失败：" + b.ParseError);
                CommandDefinition c = Registry.Get(b.CommandId);
                Assert.True(c != null, "默认绑定指向不存在的命令：" + b.CommandId);
                Assert.True(c.IsBindableByDefault,
                    "默认绑定指向不可直接绑定的命令：" + b.CommandId + "（" + c.Availability + "）");
            }
        }

        [Fact]
        public void DefaultProfile_HasNoInternalConflicts()
        {
            Profile p = DefaultProfileFactory.Create();
            List<ConflictGroup> groups = ShortcutMatcher.DetectInternalConflicts(p.Shortcuts);
            Assert.Empty(groups);
        }

        [Fact]
        public void DefaultProfile_HasNoDuplicateBindingIds()
        {
            Profile p = DefaultProfileFactory.Create();
            List<string> ids = p.Shortcuts.Select(b => b.Id).ToList();
            Assert.Equal(ids.Count, ids.Distinct(StringComparer.Ordinal).Count());
        }

        [Fact]
        public void DefaultProfile_KeysAreBindableAndAvoidKnownBuiltIns()
        {
            Profile p = DefaultProfileFactory.Create();
            ConflictDetector detector = new ConflictDetector(new List<ShortcutBinding>());

            foreach (ShortcutBinding b in p.Shortcuts)
            {
                string reason;
                Assert.True(b.Chord.IsBindable(out reason), b.Key + " 不适合绑定：" + reason);

                List<ConflictInfo> conflicts = detector.Check(b, b.Id);
                Assert.False(ConflictDetector.HasBlockingConflict(conflicts),
                    b.Key + " 存在阻止性冲突");

                // 出厂默认值不应覆盖任何已知 PowerPoint 原生快捷键
                Assert.DoesNotContain(conflicts, c => c.Source == "PowerPoint 原生");
            }
        }

        [Fact]
        public void DefaultSettings_ActiveProfileMatchesDefaultProfile()
        {
            AppSettings s = DefaultProfileFactory.CreateSettings();
            Assert.Equal(DefaultProfileFactory.DefaultProfileId, s.ActiveProfileId);
            Assert.False(s.AllowUnverifiedCommands);      // §5.2 默认关闭
            Assert.True(s.IgnoreInjectedKeys);            // §7.1 默认忽略注入事件
            Assert.False(s.AllowCommandsInSlideShow);     // §7.2 放映中默认禁用排版
            Assert.False(s.AllowCommandsWhileEditingText); // §7.2 编辑文本时默认放行
        }

        // ---------------- 搜索（FR-009）----------------

        [Theory]
        [InlineData("左对齐", "align_left")]
        [InlineData("align_left", "align_left")]
        [InlineData("Align Left", "align_left")]
        [InlineData("对齐", "align_left")]
        public void Search_FindsCommandsByChineseNameIdAndEnglishName(string query, string expectedTopId)
        {
            List<CommandSearchHit> hits = Registry.Search(query, 5);
            Assert.NotEmpty(hits);
            Assert.Contains(hits, h => h.Command.Id == expectedTopId);
        }

        [Fact]
        public void Search_ByKeyword_Works()
        {
            // "微调" 只出现在 keywords 字段里
            List<CommandSearchHit> hits = Registry.Search("微调", 10);
            Assert.Contains(hits, h => h.Command.Id == "nudge_left");
        }

        [Fact]
        public void Search_ByCategory_ReturnsOnlyThatCategory()
        {
            List<CommandDefinition> list = Registry.ByCategory(CommandCategories.Alignment);
            Assert.NotEmpty(list);
            Assert.All(list, c => Assert.Equal(CommandCategories.Alignment, c.Category));
        }

        [Fact]
        public void Search_NoMatch_ReturnsEmpty()
        {
            Assert.Empty(Registry.Search("zzz-not-a-real-command-zzz", 10));
        }

        [Fact]
        public void Search_EmptyQuery_ReturnsEverythingUpToLimit()
        {
            List<CommandSearchHit> hits = Registry.Search(string.Empty, 10);
            Assert.Equal(10, hits.Count);
        }
    }
}
