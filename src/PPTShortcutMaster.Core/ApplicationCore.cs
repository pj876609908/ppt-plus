using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core
{
    /// <summary>
    /// 插件核心门面：命令库 + 全局设置 + 方案 + 匹配器 + 外部命令库。
    ///
    /// 分层约束（规划 §15 核心架构原则）：本类不引用任何 Office/Win32 类型，
    /// 因此可以脱离 PowerPoint 单元测试；快捷键引擎、命令引擎、排版引擎互不依赖。
    /// 宿主（COM 加载项）负责把 Win32 键盘事件与 PowerPoint COM 上下文接进来。
    ///
    /// 2.0 新增：统一命令目录（内置 + Office + 第三方 + 用户自定义）、外部命令库、
    /// 配置迁移/校验、冲突策略与收藏。执行由 Office 层的 ProviderRegistry 完成。
    /// </summary>
    public sealed class ApplicationCore
    {
        private const string LogSource = "Core";

        private readonly ConfigStore _store = new ConfigStore();
        private readonly CommandRegistry _commands = new CommandRegistry();
        private readonly ExternalCommandStore _external = new ExternalCommandStore();
        private readonly ShortcutMatcher _matcher;
        private readonly ConfigMigrator _migrator = new ConfigMigrator();
        private readonly ConflictManager _conflictManager;

        private CommandCatalog _catalog;
        private CommandResolver _resolver;
        private AppSettings _settings;
        private ProfileSet _profiles;
        private Profile _active;
        private bool _paused;

        public ApplicationCore()
        {
            _matcher = new ShortcutMatcher(_commands);
            _conflictManager = new ConflictManager(_commands);
            _catalog = new CommandCatalog(_commands, GetFavoriteIds, SetFavoriteInternal);
            _resolver = new CommandResolver(_commands);

            _store.Warning += Store_Warning;
            _external.Warning += Store_Warning;
            _migrator.Warning += Store_Warning;
        }

        // ---------- 对外暴露 ----------

        public CommandRegistry Commands { get { return _commands; } }
        public CommandCatalog Catalog { get { return _catalog; } }
        public CommandResolver Resolver { get { return _resolver; } }
        public ExternalCommandStore External { get { return _external; } }
        public ShortcutMatcher Matcher { get { return _matcher; } }
        public ConfigStore Store { get { return _store; } }
        public ConflictManager Conflicts { get { return _conflictManager; } }

        public AppSettings Settings { get { return _settings; } }
        public ProfileSet Profiles { get { return _profiles; } }
        public Profile ActiveProfile { get { return _active; } }

        /// <summary>最近一次配置迁移结果，供加载报告显示。</summary>
        public ConfigMigrationResult LastMigration { get; private set; }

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
                    seed.Set("version", 2);
                    seed.Set("schemaVersion", 2);
                    seed.Set("commands", new JsonArray());
                    ConfigStore.WriteAtomic(AppPaths.UserCommandsFile, JsonWriter.Write(seed, true));
                }

                if (!File.Exists(AppPaths.ExternalCommandsFile))
                {
                    JsonObject seed = new JsonObject();
                    seed.Set("schemaVersion", ExternalCommandStore.CurrentSchemaVersion);
                    seed.Set("version", ExternalCommandStore.CurrentSchemaVersion);
                    seed.Set("_comment",
                        "由命令管理器维护：qat = 第三方快速访问工具栏按钮，com = 第三方 COM 自动化，userCommands = 自定义组合命令。");
                    seed.Set("qat", new JsonArray());
                    seed.Set("com", new JsonArray());
                    seed.Set("userCommands", new JsonArray());
                    ConfigStore.WriteAtomic(AppPaths.ExternalCommandsFile, JsonWriter.Write(seed, true));
                }
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, "释放数据文件失败：" + ex.Message, ex);
            }
        }

        /// <summary>构建命令库：内嵌基础库 → 用户自定义命令 → 扫描工具验证结果 → 外部命令库。</summary>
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
            MergeExternalCommands();

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "命令库加载完成：共 {0} 条（Verified {1} / Conditional {2} / Unverified {3} / Unsupported {4}）；{5}",
                _commands.Count,
                _commands.CountByAvailability(Availability.Verified),
                _commands.CountByAvailability(Availability.Conditional),
                _commands.CountByAvailability(Availability.Unverified),
                _commands.CountByAvailability(Availability.Unsupported),
                _external.DescribeCounts()));
        }

        /// <summary>加载并合并外部命令库。必须在基础命令库加载之后调用。</summary>
        private void MergeExternalCommands()
        {
            _external.Load();
            int merged = 0;
            foreach (CommandDefinition c in _external.ToCommandDefinitions())
            {
                if (c == null || string.IsNullOrWhiteSpace(c.Id)) continue;
                if (_commands.Contains(c.Id))
                {
                    LogService.Instance.Warning(LogSource,
                        "外部命令 ID 与内置命令冲突，已跳过：" + c.Id + "（" + c.Name + "）");
                    continue;
                }
                _commands.AddOrReplace(c);
                merged++;
            }
            if (merged > 0)
                LogService.Instance.Info(LogSource, "外部命令库合并 " + merged + " 条（" + _external.FilePath + "）");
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

            // 2.0 配置迁移（schemaVersion 1 → 2）：先备份，失败自动回滚。
            // 放在设置/方案/外部命令都已读入之后，避免迁移器重复解析文件。
            try
            {
                LastMigration = _migrator.Migrate(_store, _settings, _profiles, _external, false);
                LogService.Instance.Info(LogSource, LastMigration.ToString());
            }
            catch (Exception ex)
            {
                // 迁移失败不阻塞启动：旧配置仍然可用，但明确记录并提示用户。
                LogService.Instance.Error(LogSource, "配置迁移失败，继续使用原配置。", ex);
            }

            ApplyFavorites();

            _paused = _settings.StartPaused;
            ApplyRuntimeState();
            ReportBindingHealth();

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "配置加载完成，当前方案：{0}（{1}），映射 {2} 条，监听{3}",
                _active.Name, _active.Id, _active.Shortcuts.Count, _paused ? "已暂停" : "已启用"));

            // 配置校验只报告，不修改用户数据（规划 §8.4）
            ConfigValidationReport report = ValidateConfig();
            if (!report.IsClean)
                LogService.Instance.Warning(LogSource, report.Describe());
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
            if (_conflictManager != null)
                _conflictManager.AllowSingleKeyShortcuts = _settings != null && _settings.AllowSingleKeyShortcuts;
        }

        /// <summary>统计并记录无效映射（规划 §8.4：无法识别的命令 ID 保留配置但标记为不可用）。</summary>
        public void ReportBindingHealth()
        {
            if (_active == null) return;
            int badKey = 0, unknownCommand = 0, unbindable = 0, disabled = 0;
            foreach (ShortcutBinding b in _active.Shortcuts)
            {
                if (b == null) continue;
                if (!b.HasValidChord) { badKey++; continue; }
                CommandDefinition c = _commands.Get(b.CommandId);
                if (c == null) unknownCommand++;
                else if (!c.IsEnabled) disabled++;
                else if (c.Availability == Availability.Unsupported ||
                         (c.Availability == Availability.Unverified && !b.AllowUnverified && !_settings.AllowUnverifiedCommands))
                    unbindable++;
            }
            if (badKey + unknownCommand + unbindable + disabled > 0)
            {
                LogService.Instance.Warning(LogSource, string.Format(CultureInfo.InvariantCulture,
                    "方案中存在不可用映射：快捷键格式错误 {0} 条，命令不存在 {1} 条，命令未验证或不支持 {2} 条，命令已禁用 {3} 条。",
                    badKey, unknownCommand, unbindable, disabled));
            }
        }

        // ---------- 收藏（2.0 规划 §9）----------

        private IReadOnlyCollection<string> GetFavoriteIds()
        {
            if (_settings == null || _settings.FavoriteCommandIds == null)
                return new List<string>();
            return _settings.FavoriteCommandIds;
        }

        private void SetFavoriteInternal(string commandId, bool favorite)
        {
            if (_settings == null || string.IsNullOrEmpty(commandId)) return;
            if (_settings.FavoriteCommandIds == null) _settings.FavoriteCommandIds = new List<string>();
            _settings.FavoriteCommandIds.RemoveAll(delegate(string id)
            {
                return string.Equals(id, commandId, StringComparison.OrdinalIgnoreCase);
            });
            if (favorite) _settings.FavoriteCommandIds.Add(commandId);

            CommandDefinition c = _commands.Get(commandId);
            if (c != null) c.IsFavorite = favorite;
            _store.SaveSettings(_settings);
        }

        public bool IsFavorite(string commandId)
        {
            return _catalog != null && _catalog.IsFavorite(commandId);
        }

        public void SetFavorite(string commandId, bool favorite)
        {
            SetFavoriteInternal(commandId, favorite);
            OnConfigurationChanged();
        }

        private void ApplyFavorites()
        {
            if (_settings == null) return;
            HashSet<string> favs = new HashSet<string>(
                _settings.FavoriteCommandIds ?? new List<string>(), StringComparer.OrdinalIgnoreCase);
            int missing = 0;
            foreach (CommandDefinition c in _commands.All)
            {
                c.IsFavorite = favs.Contains(c.Id);
                if (c.IsFavorite) favs.Remove(c.Id);
            }
            // 收藏列表里剩下的 ID 已不存在（第三方命令被删/命令库升级），只提示不删除
            if (favs.Count > 0)
            {
                missing = favs.Count;
                LogService.Instance.Info(LogSource,
                    "有 " + missing + " 个收藏命令当前不存在（配置已保留）。");
            }
        }

        // ---------- 外部命令管理（2.0 规划 §9）----------

        /// <summary>新增/更新 QAT 命令并立即生效。</summary>
        public QatCommandConfig SaveQatCommand(QatCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            QatCommandConfig saved = _external.UpsertQat(config);
            SaveExternalAndReload();
            return saved;
        }

        public ComCommandConfig SaveComCommand(ComCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            ComCommandConfig saved = _external.UpsertCom(config);
            SaveExternalAndReload();
            return saved;
        }

        public UserCompositeCommandConfig SaveUserCommand(UserCompositeCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            UserCompositeCommandConfig saved = _external.UpsertUser(config);
            SaveExternalAndReload();
            return saved;
        }

        public UiaCommandConfig SaveUiaCommand(UiaCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            UiaCommandConfig saved = _external.UpsertUia(config);
            SaveExternalAndReload();
            return saved;
        }

        /// <summary>
        /// 批量保存扫描到的功能区按钮。只落盘/重建命令库一次，
        /// 避免扫描 50 个按钮时触发 50 次配置重载。
        /// </summary>
        public int SaveUiaCommands(IEnumerable<UiaCommandConfig> configs)
        {
            if (configs == null) return 0;
            int count = 0;
            foreach (UiaCommandConfig config in configs)
            {
                if (config == null) continue;
                _external.UpsertUia(config);
                count++;
            }
            if (count > 0) SaveExternalAndReload();
            return count;
        }

        public bool RemoveExternalCommand(string commandId)
        {
            if (string.IsNullOrWhiteSpace(commandId)) return false;
            bool removed = _external.Remove(commandId);
            if (!removed) return false;
            SaveExternalAndReload();
            return true;
        }

        private void SaveExternalAndReload()
        {
            _external.Save(_settings != null ? _settings.KeepBackups : 20);
            ReloadCommands();
            OnConfigurationChanged();
        }

        /// <summary>重新读取命令库（内置 + 用户 + 验证 + 外部）并重建运行时映射。</summary>
        public void ReloadCommands()
        {
            LoadCommandCatalog();
            ApplyFavorites();
            ApplyRuntimeState();
            ReportBindingHealth();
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
            ConflictCheckResult result = _conflictManager.Check(candidate, _active.Shortcuts,
                candidate != null ? candidate.Id : null);
            conflicts = result.Conflicts;
            return !result.Blocking;
        }

        /// <summary>2.0：带策略的完整冲突检查（界面可直接显示策略影响）。</summary>
        public ConflictCheckResult CheckConflict(ShortcutBinding candidate)
        {
            return _conflictManager.Check(candidate, _active.Shortcuts,
                candidate != null ? candidate.Id : null);
        }

        public List<ConflictGroup> DetectInternalConflicts()
        {
            return ShortcutMatcher.DetectInternalConflicts(_active.Shortcuts);
        }

        // ---------- 配置校验 / 迁移 ----------

        public ConfigValidationReport ValidateConfig()
        {
            return ConfigValidator.Validate(_commands, _profiles, _external);
        }

        /// <summary>强制重新执行配置迁移（界面「重新迁移配置」用）。</summary>
        public ConfigMigrationResult MigrateConfigNow()
        {
            ConfigMigrationResult result = _migrator.Migrate(_store, _settings, _profiles, _external, true);
            LastMigration = result;
            LogService.Instance.Info(LogSource, result.ToString());
            return result;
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
            ApplyFavorites();
            Save();
        }

        /// <summary>供界面显示的诊断摘要。</summary>
        public string GetStatusSummary()
        {
            return string.Format(CultureInfo.InvariantCulture,
                "方案：{0} | 映射：{1} 条（启用 {2}） | 命令库：{3} 条 | 外部命令：{4} 条 | 监听：{5}",
                _active != null ? _active.Name : "-",
                _active != null ? _active.Shortcuts.Count : 0,
                CountEnabled(),
                _commands.Count,
                _external.Count,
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
