using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core
{
    /// <summary>
    /// 插件核心门面：命令库 + 全局设置 + 方案 + 匹配器。
    ///
    /// 分层约束（规划 §15 核心架构原则）：本类不引用任何 Office/Win32 类型，
    /// 因此可以脱离 PowerPoint 单元测试；快捷键引擎、命令引擎、排版引擎互不依赖。
    /// 宿主（COM 加载项）负责把 Win32 键盘事件与 PowerPoint COM 上下文接进来。
    /// </summary>
    public sealed class ApplicationCore
    {
        private const string LogSource = "Core";

        private readonly ConfigStore _store = new ConfigStore();
        private readonly CommandRegistry _commands = new CommandRegistry();
        private readonly ShortcutMatcher _matcher;

        private AppSettings _settings;
        private ProfileSet _profiles;
        private Profile _active;
        private bool _paused;

        public ApplicationCore()
        {
            _matcher = new ShortcutMatcher(_commands);
            _store.Warning += Store_Warning;
        }

        // ---------- 对外暴露 ----------

        public CommandRegistry Commands { get { return _commands; } }
        public ShortcutMatcher Matcher { get { return _matcher; } }
        public ConfigStore Store { get { return _store; } }

        public AppSettings Settings { get { return _settings; } }
        public ProfileSet Profiles { get { return _profiles; } }
        public Profile ActiveProfile { get { return _active; } }

        /// <summary>监听是否被用户暂停（FR-014）。</summary>
        public bool IsPaused
        {
            get { return _paused; }
        }

        /// <summary>配置或方案发生变化，宿主应据此重建运行时状态。</summary>
        public event EventHandler ConfigurationChanged;

        private void OnConfigurationChanged()
        {
            EventHandler h = ConfigurationChanged;
            if (h != null)
            {
                try { h(this, EventArgs.Empty); }
                catch (Exception ex) { LogService.Instance.Error(LogSource, "ConfigurationChanged 处理器异常", ex); }
            }
        }

        private void Store_Warning(object sender, ConfigWarningEventArgs e)
        {
            LogService.Instance.Warning(LogSource,
                "配置警告 [" + Path.GetFileName(e.File ?? string.Empty) + "] " + e.Message, e.Exception);
        }

        // ---------- 加载 ----------

        /// <summary>
        /// 首次启动时把内嵌的命令库副本释放到 %AppData%\Database\commands.json 供查阅。
        /// 该副本只作参考，不参与加载——否则插件升级后旧副本会覆盖新的内嵌命令库。
        /// 用户要新增自定义命令，应写 user-commands.json。
        /// </summary>
        public void EnsureDataFiles()
        {
            try
            {
                AppPaths.EnsureDirectories();

                if (!File.Exists(AppPaths.CommandsFile))
                {
                    string embedded = CommandRegistry.ReadEmbeddedText(
                        typeof(ApplicationCore).Assembly, "PPTShortcutMaster.Data.commands.json");
                    if (!string.IsNullOrEmpty(embedded))
                        ConfigStore.WriteAtomic(AppPaths.CommandsFile, embedded);
                }

                if (!File.Exists(AppPaths.UserCommandsFile))
                {
                    JsonObject seed = new JsonObject();
                    seed.Set("_comment",
                        "在此文件中添加自定义命令；插件升级不会覆盖它。字段结构同 commands.json。");
                    seed.Set("version", CommandCatalogFormat.CurrentVersion);
                    seed.Set("commands", new JsonArray());
                    ConfigStore.WriteAtomic(AppPaths.UserCommandsFile, JsonWriter.Write(seed, true));
                }
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, "释放数据文件失败：" + ex.Message, ex);
            }
        }

        /// <summary>构建命令库：内嵌基础库 → 用户自定义命令 → 扫描工具验证结果。</summary>
        public void LoadCommandCatalog()
        {
            _commands.Clear();

            Assembly asm = typeof(ApplicationCore).Assembly;
            string embedded = CommandRegistry.ReadEmbeddedText(asm, "PPTShortcutMaster.Data.commands.json");
            if (!string.IsNullOrEmpty(embedded))
            {
                JsonValue root;
                string err;
                if (JsonParser.TryParse(embedded, out root, out err))
                {
                    _commands.Load(root);
                }
                else
                {
                    LogService.Instance.Error(LogSource, "内嵌命令库解析失败：" + err);
                }
            }
            else
            {
                LogService.Instance.Error(LogSource, "未找到内嵌命令库资源，命令库为空。");
            }

            MergeOverlayFile(AppPaths.UserCommandsFile, "用户自定义命令");
            MergeOverlayFile(AppPaths.VerificationFile, "命令验证结果");

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "命令库加载完成：共 {0} 条（Verified {1} / Conditional {2} / Unverified {3} / Unsupported {4}）",
                _commands.Count,
                _commands.CountByAvailability(Availability.Verified),
                _commands.CountByAvailability(Availability.Conditional),
                _commands.CountByAvailability(Availability.Unverified),
                _commands.CountByAvailability(Availability.Unsupported)));
        }

        private void MergeOverlayFile(string path, string label)
        {
            try
            {
                string text = ConfigStore.ReadTextOrNull(path);
                if (string.IsNullOrWhiteSpace(text)) return;

                JsonValue root;
                string err;
                if (!JsonParser.TryParse(text, out root, out err))
                {
                    LogService.Instance.Warning(LogSource,
                        label + " 文件解析失败，已跳过：" + err);
                    return;
                }

                int n = _commands.MergeOverrides(root);
                if (n > 0)
                    LogService.Instance.Info(LogSource,
                        label + " 合并 " + n + " 条（" + Path.GetFileName(path) + "）");
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, label + " 合并失败：" + ex.Message, ex);
            }
        }

        /// <summary>加载设置与方案，并构建匹配表。</summary>
        public void Load()
        {
            EnsureDataFiles();
            LoadCommandCatalog();

            _settings = _store.LoadSettings();
            if (_settings == null) _settings = DefaultProfileFactory.CreateSettings();

            LogService.Instance.MinLevel = LogService.ParseLevel(_settings.LogLevel, LogLevel.Info);

            _profiles = _store.LoadProfiles();
            if (_profiles == null || _profiles.Profiles.Count == 0)
                _profiles = ConfigStore.CreateDefaultSet();

            _active = _profiles.Get(_settings.ActiveProfileId);
            if (_active == null)
            {
                _active = _profiles.Profiles.Count > 0 ? _profiles.Profiles[0] : DefaultProfileFactory.Create();
                if (_profiles.Get(_active.Id) == null) _profiles.Profiles.Add(_active);
                _settings.ActiveProfileId = _active.Id;
            }

            _paused = _settings.StartPaused;
            ApplyRuntimeState();
            ReportBindingHealth();

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "配置加载完成，当前方案：{0}（{1}），映射 {2} 条，监听{3}",
                _active.Name, _active.Id, _active.Shortcuts.Count, _paused ? "已暂停" : "已启用"));
        }

        /// <summary>把设置与当前方案推送到匹配器（不写盘）。</summary>
        public void ApplyRuntimeState()
        {
            _matcher.Options = new MatcherOptions
            {
                AllowUnverifiedCommands = _settings.AllowUnverifiedCommands,
                AllowCommandsInSlideShow = _settings.AllowCommandsInSlideShow,
                AllowCommandsWhileEditingText = _settings.AllowCommandsWhileEditingText
            };
            _matcher.Rebuild(_active != null ? _active.Shortcuts : null);
        }

        /// <summary>统计并记录无效映射（规划 §8.4：无法识别的命令 ID 保留配置但标记为不可用）。</summary>
        public void ReportBindingHealth()
        {
            if (_active == null) return;
            int badKey = 0, unknownCommand = 0, unbindable = 0;
            foreach (ShortcutBinding b in _active.Shortcuts)
            {
                if (b == null) continue;
                if (!b.HasValidChord) { badKey++; continue; }
                CommandDefinition c = _commands.Get(b.CommandId);
                if (c == null) unknownCommand++;
                else if (c.Availability == Availability.Unsupported ||
                         (c.Availability == Availability.Unverified && !b.AllowUnverified && !_settings.AllowUnverifiedCommands))
                    unbindable++;
            }
            if (badKey + unknownCommand + unbindable > 0)
            {
                LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                    "方案中存在不可用映射：快捷键格式错误 {0} 条，命令不存在 {1} 条，命令未验证或不支持 {2} 条。",
                    badKey, unknownCommand, unbindable));
            }
        }

        // ---------- 保存 ----------

        /// <summary>持久化设置、方案与当前方案镜像，并立即生效（FR-008）。</summary>
        public void Save()
        {
            if (_active != null) _active.UpdatedAtUtc = DateTime.UtcNow;
            _store.SaveSettings(_settings);
            _store.SaveProfiles(_profiles, _settings.KeepBackups);
            _store.WriteShortcutsMirror(_active, _settings.KeepBackups);
            ApplyRuntimeState();
            OnConfigurationChanged();
        }

        public void SetPaused(bool paused)
        {
            if (_paused == paused) return;
            _paused = paused;
            LogService.Instance.Info(LogSource, paused ? "快捷键监听已暂停。" : "快捷键监听已恢复。");
            OnConfigurationChanged();
        }

        // ---------- 方案管理（FR-011）----------

        public bool SetActiveProfile(string profileId)
        {
            Profile p = _profiles.Get(profileId);
            if (p == null) return false;
            _active = p;
            _settings.ActiveProfileId = p.Id;
            Save();
            LogService.Instance.Info(LogSource, "已切换到方案：" + p.Name);
            return true;
        }

        public Profile CreateProfile(string name)
        {
            Profile p = new Profile();
            p.Name = string.IsNullOrWhiteSpace(name) ? "新方案" : name.Trim();
            string baseId = "profile-" + DateTime.Now.ToString("HHmmss", CultureInfo.InvariantCulture);
            p.Id = ConfigStore.AddProfileWithUniqueId(_profiles, p);
            return p;
        }

        public Profile DuplicateProfile(string profileId, string newName)
        {
            Profile src = _profiles.Get(profileId);
            if (src == null) return null;
            Profile copy = src.Clone(null, string.IsNullOrWhiteSpace(newName) ? src.Name + " 副本" : newName.Trim());
            copy.Id = ConfigStore.AddProfileWithUniqueId(_profiles, copy);
            return copy;
        }

        public bool DeleteProfile(string profileId)
        {
            Profile p = _profiles.Get(profileId);
            if (p == null) return false;
            if (_profiles.Profiles.Count <= 1) return false;   // 至少保留一个方案

            _profiles.Profiles.Remove(p);
            if (_active == p)
            {
                _active = _profiles.Profiles[0];
                _settings.ActiveProfileId = _active.Id;
            }
            Save();
            return true;
        }

        // ---------- 映射增删改（FR-006）----------

        public void AddBinding(ShortcutBinding binding)
        {
            if (binding == null) throw new ArgumentNullException("binding");
            _active.Shortcuts.Add(binding);
        }

        public bool RemoveBinding(string bindingId)
        {
            for (int i = 0; i < _active.Shortcuts.Count; i++)
            {
                if (string.Equals(_active.Shortcuts[i].Id, bindingId, StringComparison.Ordinal))
                {
                    _active.Shortcuts.RemoveAt(i);
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// 保存前的完整校验（规划 §4.4 步骤 3–5）。
        /// 返回阻塞性冲突时 success = false。
        /// </summary>
        public bool ValidateBinding(ShortcutBinding candidate, out List<ConflictInfo> conflicts)
        {
            ConflictDetector detector = new ConflictDetector(_active.Shortcuts);
            // 必须把单键开关传进去：否则即使用户在设置里开启了 allowSingleKeyShortcuts，
            // 这里仍会按"单键一律不可绑定"判成不可覆盖的 Error，保存被拦下——
            // 界面上录入框明明已经收到了单键，点应用却报错，看起来像是界面坏了。
            detector.AllowSingleKeyShortcuts = _settings != null && _settings.AllowSingleKeyShortcuts;
            conflicts = detector.Check(candidate, candidate != null ? candidate.Id : null);
            return !ConflictDetector.HasBlockingConflict(conflicts);
        }

        public List<ConflictGroup> DetectInternalConflicts()
        {
            return ShortcutMatcher.DetectInternalConflicts(_active.Shortcuts);
        }

        // ---------- 导入导出与恢复 ----------

        public string ExportActiveProfile()
        {
            return _store.ExportProfile(_active);
        }

        public Profile ImportProfile(string jsonText, out string error)
        {
            Profile p = _store.ImportProfileJson(jsonText, out error);
            if (p == null) return null;
            ConfigStore.AddProfileWithUniqueId(_profiles, p);
            return p;
        }

        public void RestoreDefaults()
        {
            LogService.Instance.Info(LogSource, "恢复默认配置（已自动备份原有配置）。");
            _profiles = _store.RestoreDefaults(_settings);
            _settings = DefaultProfileFactory.CreateSettings();
            _settings.ActiveProfileId = _profiles.Profiles.Count > 0 ? _profiles.Profiles[0].Id : DefaultProfileFactory.DefaultProfileId;
            _active = _profiles.Get(_settings.ActiveProfileId);
            if (_active == null && _profiles.Profiles.Count > 0) _active = _profiles.Profiles[0];
            _paused = _settings.StartPaused;
            LoadCommandCatalog();
            Save();
        }

        /// <summary>供界面显示的诊断摘要。</summary>
        public string GetStatusSummary()
        {
            return string.Format(CultureInfo.InvariantCulture,
                "方案：{0} | 映射：{1} 条（启用 {2}） | 命令库：{3} 条 | 监听：{4}",
                _active != null ? _active.Name : "-",
                _active != null ? _active.Shortcuts.Count : 0,
                CountEnabled(),
                _commands.Count,
                _paused ? "已暂停" : "已启用");
        }

        private int CountEnabled()
        {
            if (_active == null) return 0;
            int n = 0;
            foreach (ShortcutBinding b in _active.Shortcuts)
                if (b != null && b.Enabled && b.HasValidChord) n++;
            return n;
        }
    }
}
