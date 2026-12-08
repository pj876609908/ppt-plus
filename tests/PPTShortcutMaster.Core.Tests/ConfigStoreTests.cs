using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 配置持久化测试（规划 §8.4）。
    /// 通过 AppPaths.RootOverride 把数据目录重定向到临时目录，避免污染真实用户配置。
    /// </summary>
    public class ConfigStoreTests : IDisposable
    {
        private readonly string _root;

        public ConfigStoreTests()
        {
            _root = Path.Combine(Path.GetTempPath(), "pptsm-tests-" + Guid.NewGuid().ToString("N"));
            AppPaths.RootOverride = _root;
            AppPaths.EnsureDirectories();
        }

        public void Dispose()
        {
            AppPaths.RootOverride = null;
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        // ---------------- settings ----------------

        [Fact]
        public void Settings_RoundTrip()
        {
            ConfigStore store = new ConfigStore();
            AppSettings s = new AppSettings();
            s.ActiveProfileId = "designer";
            s.AllowUnverifiedCommands = true;
            s.ContextRefreshIntervalMs = 250;
            s.NudgeStepPoints = 2.5f;
            s.LogLevel = "Debug";
            store.SaveSettings(s);

            AppSettings back = store.LoadSettings();
            Assert.Equal("designer", back.ActiveProfileId);
            Assert.True(back.AllowUnverifiedCommands);
            Assert.Equal(250, back.ContextRefreshIntervalMs);
            Assert.Equal(2.5f, back.NudgeStepPoints);
            Assert.Equal("Debug", back.LogLevel);
        }

        [Fact]
        public void Settings_StartupNotice_RoundTrips()
        {
            ConfigStore store = new ConfigStore();
            AppSettings s = new AppSettings();
            // 默认：提示开启，且尚未展示过
            Assert.True(s.ShowStartupNotice);
            Assert.False(s.StartupNoticeShown);

            s.ShowStartupNotice = false;
            s.StartupNoticeShown = true;
            store.SaveSettings(s);

            AppSettings back = store.LoadSettings();
            Assert.False(back.ShowStartupNotice);
            Assert.True(back.StartupNoticeShown);
        }

        [Fact]
        public void Settings_StartupNotice_MissingKeysFromOlderVersion_DefaultToNoticePending()
        {
            // 升级场景：老版本写出的 settings.json 里没有这两个键。
            // 必须回落到"开启且未展示"，否则升级后用户永远看不到那唯一一次加载确认，
            // 而这个提示正是用来区分"插件没加载"和"加载了但没注意到选项卡"的。
            File.WriteAllText(AppPaths.SettingsFile,
                "{\"version\":1,\"activeProfile\":\"default\"}", new UTF8Encoding(false));

            AppSettings s = new ConfigStore().LoadSettings();
            Assert.True(s.ShowStartupNotice);
            Assert.False(s.StartupNoticeShown);
        }

        [Fact]
        public void Settings_DiagnosticToggles_RoundTrip()
        {
            ConfigStore store = new ConfigStore();
            AppSettings s = new AppSettings();
            // 两个都默认关闭：逐键日志会刷爆日志，单键绑定有误吞输入的风险
            Assert.False(s.AllowSingleKeyShortcuts);
            Assert.False(s.LogAllKeyEvents);

            s.AllowSingleKeyShortcuts = true;
            s.LogAllKeyEvents = true;
            store.SaveSettings(s);

            AppSettings back = store.LoadSettings();
            Assert.True(back.AllowSingleKeyShortcuts);
            Assert.True(back.LogAllKeyEvents);
        }

        [Fact]
        public void Settings_ForegroundGateToggles_RoundTripAndClamp()
        {
            ConfigStore store = new ConfigStore();
            AppSettings s = new AppSettings();

            // 默认值本身就是修复的一部分：
            //   foregroundGraceMs > 0  —— 否则 Alt+Tab 切换器占住前台时快捷键全灭
            //   swallowAltKeyUp = false —— 吞掉 Alt 的 key-up 会让 PowerPoint 与 explorer
            //                              都认为 Alt 仍被按住，是切换器卡住的成因
            Assert.Equal(1500, s.ForegroundGraceMs);
            Assert.False(s.SwallowAltKeyUp);

            s.ForegroundGraceMs = 400;
            s.SwallowAltKeyUp = true;
            store.SaveSettings(s);

            AppSettings back = store.LoadSettings();
            Assert.Equal(400, back.ForegroundGraceMs);
            Assert.True(back.SwallowAltKeyUp);
        }

        [Fact]
        public void Settings_OutOfRangeValues_AreClamped()        {
            File.WriteAllText(AppPaths.SettingsFile,
                "{\"version\":1,\"contextRefreshIntervalMs\":1,\"keepBackups\":9999,\"nudgeStepPoints\":0}",
                new UTF8Encoding(false));

            AppSettings s = new ConfigStore().LoadSettings();
            Assert.Equal(50, s.ContextRefreshIntervalMs);      // 下限 50ms
            Assert.Equal(200, s.KeepBackups);                  // 上限 200
            Assert.Equal(0.1f, s.NudgeStepPoints);             // 下限 0.1 磅
        }

        [Fact]
        public void Settings_CorruptFile_FallsBackToDefaultsAndWarns()
        {
            File.WriteAllText(AppPaths.SettingsFile, "{ this is not json", new UTF8Encoding(false));

            ConfigStore store = new ConfigStore();
            List<string> warnings = new List<string>();
            store.Warning += delegate(object s, ConfigWarningEventArgs e) { warnings.Add(e.Message); };

            AppSettings settings = store.LoadSettings();
            Assert.NotNull(settings);
            Assert.Equal("default", settings.ActiveProfileId);
            Assert.NotEmpty(warnings);

            // 关键：损坏的原文件不能被静默覆盖
            Assert.Equal("{ this is not json", File.ReadAllText(AppPaths.SettingsFile));
        }

        // ---------------- profiles ----------------

        [Fact]
        public void Profiles_RoundTripWithBindings()
        {
            ConfigStore store = new ConfigStore();
            ProfileSet set = ConfigStore.CreateDefaultSet();
            Profile p = set.Profiles[0];
            p.Shortcuts.Add(new ShortcutBinding
            {
                Id = "x1",
                Key = "Ctrl+Alt+Q",
                Chord = KeyChord.Parse("Ctrl+Alt+Q"),
                CommandId = "align_left",
                Enabled = true,
                OverrideBuiltIn = true,
                Notes = "备注"
            });
            store.SaveProfiles(set, 5);

            ProfileSet back = store.LoadProfiles();
            Assert.Single(back.Profiles);
            Profile bp = back.Profiles[0];
            Assert.Equal(p.Id, bp.Id);

            ShortcutBinding b = bp.Shortcuts.First(x => x.Id == "x1");
            Assert.Equal("Ctrl+Alt+Q", b.Key);
            Assert.Equal("align_left", b.CommandId);
            Assert.True(b.OverrideBuiltIn);
            Assert.Equal("备注", b.Notes);
            Assert.True(b.Chord.IsValid);
        }

        [Fact]
        public void Profiles_CorruptFile_RecoversFromShortcutsMirror()
        {
            ConfigStore store = new ConfigStore();
            ProfileSet set = ConfigStore.CreateDefaultSet();
            store.SaveProfiles(set, 5);
            store.WriteShortcutsMirror(set.Profiles[0], 5);

            // 模拟 profiles.json 被写坏（例如断电）
            File.WriteAllText(AppPaths.ProfilesFile, "{ broken", new UTF8Encoding(false));

            List<string> warnings = new List<string>();
            store.Warning += delegate(object s, ConfigWarningEventArgs e) { warnings.Add(e.Message); };

            ProfileSet recovered = store.LoadProfiles();
            Assert.NotEmpty(recovered.Profiles);
            Assert.NotEmpty(recovered.Profiles[0].Shortcuts);
            Assert.Contains(warnings, w => w.Contains("shortcuts.json"));
        }

        [Fact]
        public void Profiles_BindingWithBadKey_IsKeptButFlagged()
        {
            // 规划 §8.4：无法识别的配置要保留，不能直接丢弃
            ConfigStore store = new ConfigStore();
            ProfileSet set = new ProfileSet();
            Profile p = new Profile { Id = "p1", Name = "p1" };
            p.Shortcuts.Add(new ShortcutBinding { Id = "bad", Key = "Ctrl+NoSuchKey", CommandId = "align_left" });
            set.Profiles.Add(p);

            store.SaveProfiles(set, 5);
            ProfileSet back = store.LoadProfiles();

            ShortcutBinding b = back.Profiles[0].Shortcuts[0];
            Assert.False(b.HasValidChord);
            Assert.False(string.IsNullOrEmpty(b.ParseError));
        }

        [Fact]
        public void Save_CreatesBackup_AndPrunesOldOnes()
        {
            ConfigStore store = new ConfigStore();
            for (int i = 0; i < 6; i++)
            {
                ProfileSet set = ConfigStore.CreateDefaultSet();
                set.Profiles[0].Name = "v" + i;
                store.SaveProfiles(set, 3);      // 只保留 3 份
            }

            string[] backups = Directory.GetFiles(AppPaths.BackupDir, "profiles-*.json");
            Assert.True(backups.Length <= 3, "备份数量应被限制在 3 份以内，实际 " + backups.Length);
            Assert.True(backups.Length >= 1, "至少应留下一份备份");
        }

        [Fact]
        public void WriteAtomic_LeavesNoTempFiles()
        {
            ConfigStore store = new ConfigStore();
            store.SaveSettings(new AppSettings());
            store.SaveProfiles(ConfigStore.CreateDefaultSet(), 5);

            Assert.Empty(Directory.GetFiles(AppPaths.ConfigDir, "*.tmp"));
            Assert.True(File.Exists(AppPaths.SettingsFile));
            Assert.True(File.Exists(AppPaths.ProfilesFile));
        }

        [Fact]
        public void RestoreDefaults_RebuildsDefaultProfile()
        {
            ConfigStore store = new ConfigStore();
            ProfileSet set = ConfigStore.CreateDefaultSet();
            set.Profiles[0].Shortcuts.Clear();
            store.SaveProfiles(set, 5);

            AppSettings settings = store.LoadSettings();
            ProfileSet restored = store.RestoreDefaults(settings);

            Assert.NotEmpty(restored.Profiles);
            Assert.NotEmpty(restored.Profiles[0].Shortcuts);
        }

        // ---------------- 导入导出 ----------------

        [Fact]
        public void ExportThenImport_PreservesBindingsAndGetsNewId()
        {
            ConfigStore store = new ConfigStore();
            Profile original = DefaultProfileFactory.Create();
            string json = store.ExportProfile(original);

            ProfileSet set = new ProfileSet();
            set.Profiles.Add(DefaultProfileFactory.Create());     // 已存在同 id 的方案

            string err;
            Profile imported = store.ImportProfileJson(json, out err);
            Assert.Null(err);
            Assert.NotNull(imported);

            string newId = ConfigStore.AddProfileWithUniqueId(set, imported);
            Assert.NotEqual(DefaultProfileFactory.DefaultProfileId, newId);
            Assert.Equal(original.Shortcuts.Count, imported.Shortcuts.Count);

            // 导入的绑定必须是新 id，否则两个方案会出现重复标识
            Assert.DoesNotContain(imported.Shortcuts, b => original.Shortcuts.Any(o => o.Id == b.Id));
        }

        [Fact]
        public void Import_InvalidJson_ReportsError()
        {
            string err;
            Profile p = new ConfigStore().ImportProfileJson("not json", out err);
            Assert.Null(p);
            Assert.False(string.IsNullOrEmpty(err));
        }
    }

    /// <summary>ApplicationCore 的端到端启动路径测试。</summary>
    public class ApplicationCoreTests : IDisposable
    {
        private readonly string _root;

        public ApplicationCoreTests()
        {
            _root = Path.Combine(Path.GetTempPath(), "pptsm-core-" + Guid.NewGuid().ToString("N"));
            AppPaths.RootOverride = _root;
        }

        public void Dispose()
        {
            AppPaths.RootOverride = null;
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        [Fact]
        public void Load_OnFreshInstall_BuildsDefaultsAndMatcher()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();

            Assert.NotNull(core.Settings);
            Assert.NotNull(core.ActiveProfile);
            Assert.NotEmpty(core.ActiveProfile.Shortcuts);
            Assert.True(core.Commands.Count > 0);
            Assert.Equal(core.ActiveProfile.Shortcuts.Count(b => b.Enabled), core.Matcher.BindingCount);

            // 首次运行应释放数据文件与只读命令库副本
            Assert.True(File.Exists(AppPaths.CommandsFile));
            Assert.True(File.Exists(AppPaths.UserCommandsFile));
        }

        [Fact]
        public void SetPaused_DoesNotRebindMatcher_ButIsObservable()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();
            int before = core.Matcher.BindingCount;

            core.SetPaused(true);
            Assert.True(core.IsPaused);
            Assert.Equal(before, core.Matcher.BindingCount);   // 暂停不改变映射表，由匹配器在判定时放行
        }

        [Fact]
        public void ValidateBinding_RejectsDuplicateOfExistingBinding()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();

            ShortcutBinding first = core.ActiveProfile.Shortcuts[0];
            ShortcutBinding dup = new ShortcutBinding
            {
                Key = first.Key,
                Chord = first.Chord,
                CommandId = "align_right"
            };

            List<Core.Conflicts.ConflictInfo> conflicts;
            Assert.False(core.ValidateBinding(dup, out conflicts));
        }

        [Fact]
        public void ProfileLifecycle_CreateSwitchDuplicateDelete()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();

            Profile created = core.CreateProfile("测试方案");
            Assert.NotNull(core.Profiles.Get(created.Id));

            Profile copy = core.DuplicateProfile(DefaultProfileFactory.DefaultProfileId, "副本");
            Assert.NotNull(copy);
            Assert.Equal(core.Profiles.Get(DefaultProfileFactory.DefaultProfileId).Shortcuts.Count,
                         copy.Shortcuts.Count);

            Assert.True(core.SetActiveProfile(copy.Id));
            Assert.Equal(copy.Id, core.ActiveProfile.Id);

            Assert.True(core.DeleteProfile(created.Id));
            Assert.Null(core.Profiles.Get(created.Id));

            // 删到只剩当前方案时应被拒绝
            while (core.Profiles.Profiles.Count > 1)
                core.DeleteProfile(core.Profiles.Profiles.First(p => p.Id != core.ActiveProfile.Id).Id);
            Assert.False(core.DeleteProfile(core.ActiveProfile.Id));
        }
    }
}
