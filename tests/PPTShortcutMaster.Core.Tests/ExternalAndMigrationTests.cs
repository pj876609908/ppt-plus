using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;
using PPTShortcutMaster.Office.External;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>2.0 外部命令库：QAT / COM / 用户组合的持久化与命令生成。</summary>
    public class ExternalCommandStoreTests : IDisposable
    {
        private readonly string _root;
        private readonly string _file;

        public ExternalCommandStoreTests()
        {
            _root = Path.Combine(Path.GetTempPath(), "pptsm-ext-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_root);
            _file = Path.Combine(_root, "external-commands.json");
        }

        public void Dispose()
        {
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        [Fact]
        public void QatCommand_RoundTripsAndGeneratesDefinition()
        {
            ExternalCommandStore store = new ExternalCommandStore(_file);
            store.Load();
            QatCommandConfig saved = store.UpsertQat(new QatCommandConfig
            {
                DisplayName = "测试按钮",
                KeyTip = " y2 ",
                ExpectedLabel = "测试按钮",
                SourceAddIn = "TestAddin",
                Enabled = true
            });
            Assert.False(string.IsNullOrWhiteSpace(saved.CommandId));
            Assert.Equal("Y2", saved.KeyTip);

            store.Save(0);

            ExternalCommandStore back = new ExternalCommandStore(_file);
            back.Load();
            Assert.Single(back.QatCommands);
            QatCommandConfig reloaded = back.QatCommands[0];
            Assert.Equal("Y2", reloaded.KeyTip);
            Assert.Equal("测试按钮", reloaded.ExpectedLabel);

            CommandDefinition def = reloaded.ToCommandDefinition();
            Assert.Equal(ExecutionType.Qat, def.ExecutionType);
            Assert.Equal(CommandSource.ThirdParty, def.Source);
            Assert.Equal(CommandProviders.Qat, def.ProviderId);
            Assert.Equal("Y2", def.ExternalId);
            Assert.Equal(Availability.Conditional, def.Availability);
        }

        [Fact]
        public void ComCommand_RoundTripsAndValidatesArguments()
        {
            ExternalCommandStore store = new ExternalCommandStore(_file);
            store.Load();
            ComCommandConfig saved = store.UpsertCom(new ComCommandConfig
            {
                DisplayName = "COM 命令",
                ProgId = "MyAddin.Connect",
                MethodName = "DoWork",
                ArgumentsJson = "[\"slide\", 1]",
                Enabled = true
            });
            store.Save(0);

            ExternalCommandStore back = new ExternalCommandStore(_file);
            back.Load();
            Assert.Single(back.ComCommands);
            ComCommandConfig cfg = back.ComCommands[0];
            Assert.Equal("MyAddin.Connect.DoWork", cfg.BuildExternalId());

            string reason;
            Assert.True(cfg.Validate(out reason));
            Assert.Null(reason);

            cfg.ArgumentsJson = "{\"not\":\"array\"}";
            Assert.False(cfg.Validate(out reason));
            Assert.Contains("JSON 数组", reason);
        }

        [Fact]
        public void UserComposite_GeneratesCompositeCommandDefinition()
        {
            ExternalCommandStore store = new ExternalCommandStore(_file);
            store.Load();
            UserCompositeCommandConfig saved = store.UpsertUser(new UserCompositeCommandConfig
            {
                DisplayName = "宏",
                Steps = new List<string> { "align_left", "align_top" }
            });
            CommandDefinition def = saved.ToCommandDefinition();
            Assert.Equal(ExecutionType.Composite, def.ExecutionType);
            Assert.Equal(CommandSource.UserDefined, def.Source);
            Assert.Equal(new[] { "align_left", "align_top" }, def.SubCommands.ToArray());
        }

        [Fact]
        public void UiaCommand_RoundTripsAndDoesNotDuplicateSameButton()
        {
            ExternalCommandStore store = new ExternalCommandStore(_file);
            store.Load();

            UiaCommandConfig first = store.UpsertUia(new UiaCommandConfig
            {
                DisplayName = "iSlide / 对象显隐",
                TabName = "iSlide",
                ButtonName = "对象显隐",
                AutomationId = string.Empty,
                Enabled = true
            });
            Assert.False(string.IsNullOrWhiteSpace(first.CommandId));
            Assert.Equal(ExecutionType.Uia, first.ToCommandDefinition().ExecutionType);
            Assert.Equal(CommandProviders.Uia, first.ToCommandDefinition().ProviderId);
            Assert.Equal(CommandCategories.ThirdPartyUia, first.ToCommandDefinition().Category);

            // 同一选项卡 + 同名按钮：应更新而不是新增
            store.UpsertUia(new UiaCommandConfig
            {
                CommandId = null,
                DisplayName = "iSlide / 对象显隐（改名）",
                TabName = "iSlide",
                ButtonName = "对象显隐",
                Enabled = true
            });
            Assert.Single(store.UiaCommands);

            store.Save(0);
            ExternalCommandStore back = new ExternalCommandStore(_file);
            back.Load();
            Assert.Single(back.UiaCommands);
            Assert.Equal("iSlide", back.UiaCommands[0].TabName);
            Assert.Equal("对象显隐", back.UiaCommands[0].ButtonName);
        }

        [Fact]
        public void UiaMenuCommand_RoundTripsSplitPartAndDescription()
        {
            ExternalCommandStore store = new ExternalCommandStore(_file);
            store.Load();

            UiaCommandConfig menu = store.UpsertUia(new UiaCommandConfig
            {
                DisplayName = "iSlide / 设计工具 / 设置",
                TabName = "iSlide",
                AnchorName = "设计工具",
                ButtonName = "设置",
                MenuPath = "设置",
                ClickPart = "lower",
                Description = "设计工具下半部分菜单中的设置项。",
                Enabled = true
            });

            Assert.Equal("lower", menu.ClickPart);
            Assert.Equal("设计工具", menu.AnchorName);
            Assert.Equal("设置", menu.MenuPath);
            Assert.Equal("设计工具", menu.BuildExternalId().Split('/')[1].Trim());

            store.Save(0);
            ExternalCommandStore back = new ExternalCommandStore(_file);
            back.Load();
            UiaCommandConfig loaded = Assert.Single(back.UiaCommands);
            Assert.Equal("lower", loaded.ClickPart);
            Assert.Equal("设计工具", loaded.AnchorName);
            Assert.Equal("设置", loaded.MenuPath);
            Assert.Contains("设计工具", loaded.ToCommandDefinition().Description);
        }

        [Fact]
        public void UiaCommand_Validation_RejectsEmptyTabOrButton()
        {
            UiaCommandConfig c = new UiaCommandConfig { ButtonName = "按钮" };
            string reason;
            Assert.False(c.Validate(out reason));
            Assert.Contains("选项卡", reason);

            c.TabName = "iSlide";
            c.ButtonName = string.Empty;
            c.AutomationId = string.Empty;
            Assert.False(c.Validate(out reason));
            Assert.Contains("按钮名称", reason);
        }

        [Fact]
        public void RibbonInventory_JsonExport_ContainsControlMetadata()
        {
            RibbonInventoryResult result = new RibbonInventoryResult();
            result.GeneratedAtUtc = new DateTime(2026, 12, 8, 0, 0, 0, DateTimeKind.Utc);
            result.AddIns.Add(new RibbonAddInInfo
            {
                ProgId = "Demo.AddIn",
                FriendlyName = "Demo",
                BinaryPath = @"C:\Demo\Demo.dll",
                Status = "已读取"
            });
            result.Controls.Add(new RibbonControlInfo
            {
                AddInProgId = "Demo.AddIn",
                AddInName = "Demo",
                TabId = "TabDemo",
                TabLabel = "Demo",
                GroupId = "grpDemo",
                GroupLabel = "组",
                ControlId = "btnDemo",
                ControlType = "button",
                Label = "演示按钮",
                OnAction = "OnDemo",
                Path = "Demo / 组 / 演示按钮",
                Role = "Split 上半",
                Description = "上半部分：执行默认动作。"
            });

            string json = RibbonXmlScanner.ToJson(result);
            Assert.Contains("\"controlId\": \"btnDemo\"", json);
            Assert.Contains("\"onAction\": \"OnDemo\"", json);
            Assert.Contains("\"Demo.AddIn\"", json);
            Assert.Contains("\"role\": \"Split 上半\"", json);
            Assert.Contains("上半部分：执行默认动作。", json);

            PPTShortcutMaster.Core.Json.JsonValue parsed;
            string error;
            Assert.True(PPTShortcutMaster.Core.Json.JsonParser.TryParse(json, out parsed, out error), error);
        }

        [Fact]
        public void DuplicateIds_AreRejectedOnLoad()
        {
            File.WriteAllText(_file,
                "{\"schemaVersion\":2,\"qat\":[" +
                "{\"commandId\":\"dup\",\"displayName\":\"a\",\"keyTip\":\"A\"}," +
                "{\"commandId\":\"dup\",\"displayName\":\"b\",\"keyTip\":\"B\"}]," +
                "\"com\":[],\"userCommands\":[]}");

            ExternalCommandStore store = new ExternalCommandStore(_file);
            List<string> warnings = new List<string>();
            store.Warning += delegate(object s, ConfigWarningEventArgs e) { warnings.Add(e.Message); };
            store.Load();

            Assert.Single(store.QatCommands);
            Assert.Contains(warnings, w => w.Contains("重复"));
        }

        [Fact]
        public void CorruptFile_IsIgnoredWithoutOverwriting()
        {
            File.WriteAllText(_file, "{ broken");
            ExternalCommandStore store = new ExternalCommandStore(_file);
            List<string> warnings = new List<string>();
            store.Warning += delegate(object s, ConfigWarningEventArgs e) { warnings.Add(e.Message); };
            store.Load();

            Assert.Empty(store.QatCommands);
            Assert.NotEmpty(warnings);
            Assert.Equal("{ broken", File.ReadAllText(_file));
        }

        [Fact]
        public void GenerateCommandId_AvoidsCollisions()
        {
            ExternalCommandStore store = new ExternalCommandStore(Path.Combine(_root, "none.json"));
            store.Load();
            string a = store.GenerateCommandId("qat", "Y");
            Assert.StartsWith("qat.", a);
            store.UpsertQat(new QatCommandConfig { CommandId = a, DisplayName = "a", KeyTip = "Y" });
            string b = store.GenerateCommandId("qat", "Y");
            Assert.NotEqual(a, b);
        }
    }

    /// <summary>2.0 配置迁移：备份、schemaVersion 升级、保留旧绑定。</summary>
    public class ConfigMigrationTests : IDisposable
    {
        private readonly string _root;

        public ConfigMigrationTests()
        {
            _root = Path.Combine(Path.GetTempPath(), "pptsm-mig-" + Guid.NewGuid().ToString("N"));
            AppPaths.RootOverride = _root;
            AppPaths.EnsureDirectories();
        }

        public void Dispose()
        {
            AppPaths.RootOverride = null;
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        [Fact]
        public void Migrate_V1Config_UpgradesAndBacksUpWithoutLosingBindings()
        {
            File.WriteAllText(AppPaths.SettingsFile,
                "{\"version\":1,\"activeProfile\":\"default\",\"logLevel\":\"Info\"}");
            File.WriteAllText(AppPaths.ProfilesFile,
                "{\"version\":1,\"profiles\":[{\"id\":\"default\",\"name\":\"旧方案\",\"shortcuts\":[" +
                "{\"id\":\"b1\",\"key\":\"Ctrl+Alt+L\",\"commandId\":\"align_left\",\"enabled\":true}]}]}");
            File.WriteAllText(AppPaths.ExternalCommandsFile,
                "{\"version\":1,\"qat\":[],\"com\":[],\"userCommands\":[]}");

            ConfigStore store = new ConfigStore();
            AppSettings settings = store.LoadSettings();
            ProfileSet profiles = store.LoadProfiles();
            ExternalCommandStore external = new ExternalCommandStore();
            external.Load();

            ConfigMigrator migrator = new ConfigMigrator();
            ConfigMigrationResult result = migrator.Migrate(store, settings, profiles, external, false);

            Assert.True(result.Needed);
            Assert.True(result.Migrated);
            Assert.Equal(2, settings.SchemaVersion);
            Assert.Equal(2, profiles.Version);
            Assert.NotEmpty(Directory.GetDirectories(AppPaths.MigrationBackupRoot));
            Assert.True(File.Exists(Path.Combine(result.BackupDir, "settings.json")));

            // 用户原有绑定必须原样保留
            ProfileSet reloaded = store.LoadProfiles();
            Assert.Single(reloaded.Profiles);
            Assert.Single(reloaded.Profiles[0].Shortcuts);
            Assert.Equal("align_left", reloaded.Profiles[0].Shortcuts[0].CommandId);
            Assert.Equal("旧方案", reloaded.Profiles[0].Name);

            string settingsText = File.ReadAllText(AppPaths.SettingsFile);
            Assert.Contains("schemaVersion", settingsText);
        }

        [Fact]
        public void Migrate_FreshInstall_DoesNotCreateBackups()
        {
            ConfigStore store = new ConfigStore();
            AppSettings settings = new AppSettings();
            ProfileSet profiles = ConfigStore.CreateDefaultSet();
            ExternalCommandStore external = new ExternalCommandStore();
            external.Load();

            ConfigMigrationResult result = new ConfigMigrator().Migrate(store, settings, profiles, external, false);

            Assert.False(result.Needed);
            Assert.True(result.Migrated);
            Assert.False(Directory.Exists(AppPaths.MigrationBackupRoot) &&
                         Directory.GetDirectories(AppPaths.MigrationBackupRoot).Length > 0);
        }
    }

    /// <summary>2.0 冲突策略与命令启用状态。</summary>
    public class ConflictPolicyTests
    {
        private static CommandRegistry RegistryWith(CommandDefinition command)
        {
            CommandRegistry registry = new CommandRegistry();
            registry.AddOrReplace(command);
            return registry;
        }

        private static CommandDefinition Command(string id)
        {
            CommandDefinition c = new CommandDefinition(id);
            c.Name = id;
            c.ExecutionType = ExecutionType.Custom;
            c.Availability = Availability.Verified;
            c.AllowedContexts = ContextMask.Any;
            c.IsEnabled = true;
            return c;
        }

        private static KeyContext Context(bool reliable)
        {
            KeyContext ctx = new KeyContext();
            ctx.ForegroundIsHost = true;
            ctx.ListeningPaused = false;
            ctx.Host = reliable
                ? new HostContextSnapshot(ContextState.SingleShape, 1, 1, DateTime.UtcNow)
                : HostContextSnapshot.Unavailable;
            return ctx;
        }

        private static KeyEventInfo Key()
        {
            KeyEventInfo k = new KeyEventInfo();
            k.IsDown = true;
            k.VirtualKey = 0x4C;    // L
            k.Modifiers = KeyModifiers.Control | KeyModifiers.Alt;
            return k;
        }

        [Fact]
        public void PassThrough_DoesNotInterceptKey()
        {
            CommandDefinition cmd = Command("x");
            ShortcutMatcher matcher = new ShortcutMatcher(RegistryWith(cmd));
            ShortcutBinding b = new ShortcutBinding { Key = "Ctrl+Alt+L", Chord = KeyChord.Parse("Ctrl+Alt+L"), CommandId = "x" };
            b.Policy = ConflictPolicy.PassThrough;
            matcher.Rebuild(new[] { b });

            ShortcutMatch match = matcher.Match(Key(), Context(true));
            Assert.Equal(MatchStatus.NotBound, match.Status);
            Assert.False(match.ShouldSwallow);
        }

        [Fact]
        public void BindingContext_IsAnAdditionalRestriction()
        {
            CommandDefinition cmd = Command("x");
            ShortcutMatcher matcher = new ShortcutMatcher(RegistryWith(cmd));
            ShortcutBinding b = new ShortcutBinding { Key = "Ctrl+Alt+L", Chord = KeyChord.Parse("Ctrl+Alt+L"), CommandId = "x" };
            b.Context = "MultipleShapes";     // 当前是 SingleShape
            matcher.Rebuild(new[] { b });

            ShortcutMatch match = matcher.Match(Key(), Context(true));
            Assert.Equal(MatchStatus.Blocked, match.Status);
        }

        [Fact]
        public void DisabledCommand_IsBlockedWithReason()
        {
            CommandDefinition cmd = Command("x");
            cmd.IsEnabled = false;
            ShortcutMatcher matcher = new ShortcutMatcher(RegistryWith(cmd));
            ShortcutBinding b = new ShortcutBinding { Key = "Ctrl+Alt+L", Chord = KeyChord.Parse("Ctrl+Alt+L"), CommandId = "x" };
            matcher.Rebuild(new[] { b });

            ShortcutMatch match = matcher.Match(Key(), Context(true));
            Assert.Equal(MatchStatus.Blocked, match.Status);
            Assert.Contains("禁用", match.Reason);
        }

        [Fact]
        public void SyntheticInput_IsNeverMatched()
        {
            CommandDefinition cmd = Command("x");
            ShortcutMatcher matcher = new ShortcutMatcher(RegistryWith(cmd));
            ShortcutBinding b = new ShortcutBinding { Key = "Ctrl+Alt+L", Chord = KeyChord.Parse("Ctrl+Alt+L"), CommandId = "x" };
            matcher.Rebuild(new[] { b });

            KeyContext ctx = Context(true);
            ctx.SyntheticInputActive = true;
            Assert.Equal(MatchStatus.NotBound, matcher.Match(Key(), ctx).Status);
        }

        [Fact]
        public void ConflictManager_Replace_DowngradesPowerPointNativeWarning()
        {
            CommandRegistry registry = RegistryWith(Command("x"));
            ConflictManager manager = new ConflictManager(registry);
            ShortcutBinding candidate = new ShortcutBinding
            {
                Key = "Ctrl+S",
                Chord = KeyChord.Parse("Ctrl+S"),
                CommandId = "x",
                Policy = ConflictPolicy.Replace
            };

            ConflictCheckResult result = manager.Check(candidate, new List<ShortcutBinding>(), candidate.Id);
            Assert.DoesNotContain(result.Conflicts, c => c.Severity == ConflictSeverity.Warning && c.Source == "PowerPoint 原生");
        }

        [Fact]
        public void ConflictManager_Contextual_KeepsNativeWarning()
        {
            CommandRegistry registry = RegistryWith(Command("x"));
            ConflictManager manager = new ConflictManager(registry);
            ShortcutBinding candidate = new ShortcutBinding
            {
                Key = "Ctrl+S",
                Chord = KeyChord.Parse("Ctrl+S"),
                CommandId = "x",
                Policy = ConflictPolicy.Contextual
            };

            ConflictCheckResult result = manager.Check(candidate, new List<ShortcutBinding>(), candidate.Id);
            Assert.Contains(result.Conflicts, c => c.Severity == ConflictSeverity.Warning && c.Source == "PowerPoint 原生");
        }
    }
}
