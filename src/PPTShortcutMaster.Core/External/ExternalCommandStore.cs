using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Core.External
{
    /// <summary>
    /// 外部命令库（2.0 规划 §9）：统一保存第三方 QAT 按钮、第三方 COM 调用
    /// 与用户自定义组合命令。
    ///
    /// 文件：<c>%AppData%\PPTShortcutMaster\Database\external-commands.json</c>
    /// （1.x 的 Database 目录保持不变，避免升级时移动用户数据）。
    ///
    /// 命令 ID 与执行配置分离：用户在快捷键里只引用 commandId，修改 KeyTip / 方法名
    /// 不会破坏已有绑定（规划 §13 工程原则 6）。
    /// </summary>
    public sealed class ExternalCommandStore
    {
        public const int CurrentSchemaVersion = 2;

        private readonly List<QatCommandConfig> _qat = new List<QatCommandConfig>();
        private readonly List<ComCommandConfig> _com = new List<ComCommandConfig>();
        private readonly List<UserCompositeCommandConfig> _user = new List<UserCompositeCommandConfig>();
        private readonly List<UiaCommandConfig> _uia = new List<UiaCommandConfig>();

        /// <summary>非致命问题（文件损坏、重复 ID），由 ApplicationCore 写入日志。</summary>
        public event EventHandler<ConfigWarningEventArgs> Warning;

        public string FilePath { get; private set; }

        /// <summary>上次 <see cref="Load"/> 读到的 schemaVersion；文件不存在时为当前版本。</summary>
        public int LoadedSchemaVersion { get; private set; }

        public ExternalCommandStore()
        {
            FilePath = AppPaths.ExternalCommandsFile;
        }

        public ExternalCommandStore(string filePath)
        {
            FilePath = filePath;
        }

        public IReadOnlyList<QatCommandConfig> QatCommands { get { return _qat; } }
        public IReadOnlyList<ComCommandConfig> ComCommands { get { return _com; } }
        public IReadOnlyList<UserCompositeCommandConfig> UserCommands { get { return _user; } }
        public IReadOnlyList<UiaCommandConfig> UiaCommands { get { return _uia; } }

        public int Count { get { return _qat.Count + _com.Count + _user.Count + _uia.Count; } }

        private void RaiseWarning(string file, string message, Exception ex)
        {
            EventHandler<ConfigWarningEventArgs> h = Warning;
            if (h == null) return;
            try { h(this, new ConfigWarningEventArgs(file, message, ex)); }
            catch { }
        }

        // ---------------- 加载 / 保存 ----------------

        public void Load()
        {
            _qat.Clear();
            _com.Clear();
            _user.Clear();
            _uia.Clear();
            LoadedSchemaVersion = CurrentSchemaVersion;

            string text = ConfigStore.ReadTextOrNull(FilePath);
            if (string.IsNullOrWhiteSpace(text)) return;

            JsonValue root;
            string err;
            if (!JsonParser.TryParse(text, out root, out err))
            {
                RaiseWarning(FilePath, "external-commands.json 解析失败，已忽略外部命令（原文件未改动）：" + err, null);
                return;
            }

            JsonObject o = root as JsonObject;
            if (o == null)
            {
                RaiseWarning(FilePath, "external-commands.json 顶层不是对象，已忽略。", null);
                return;
            }

            int version = o.GetInt("schemaVersion", o.GetInt("version", 1));
            LoadedSchemaVersion = version;
            if (version > CurrentSchemaVersion)
            {
                RaiseWarning(FilePath, string.Format(CultureInfo.InvariantCulture,
                    "external-commands.json 版本 {0} 高于当前插件支持的 {1}，未知字段会被忽略。",
                    version, CurrentSchemaVersion), null);
            }

            LoadArray(o.GetArray("qat"), delegate(JsonObject item) { return QatCommandConfig.FromJson(item); }, _qat);
            LoadArray(o.GetArray("com"), delegate(JsonObject item) { return ComCommandConfig.FromJson(item); }, _com);
            LoadArray(o.GetArray("userCommands"), delegate(JsonObject item) { return UserCompositeCommandConfig.FromJson(item); }, _user);
            LoadArray(o.GetArray("uia"), delegate(JsonObject item) { return UiaCommandConfig.FromJson(item); }, _uia);

            // 跨类型重复 ID：保留先出现的，后面的跳过并在日志里点名
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            RemoveDuplicates(_qat, seen, "QAT");
            RemoveDuplicates(_com, seen, "COM");
            RemoveDuplicates(_user, seen, "自定义组合");
            RemoveDuplicates(_uia, seen, "功能区按钮");
        }

        private void LoadArray<T>(JsonArray arr, Func<JsonObject, T> factory, List<T> target)
        {
            if (arr == null) return;
            foreach (JsonValue v in arr)
            {
                JsonObject item = v as JsonObject;
                if (item == null) continue;
                T parsed;
                try { parsed = factory(item); }
                catch (Exception ex)
                {
                    RaiseWarning(FilePath, "外部命令条目解析异常，已跳过：" + ex.Message, ex);
                    continue;
                }
                if (parsed != null) target.Add(parsed);
            }
        }

        private void RemoveDuplicates<T>(List<T> list, HashSet<string> seen, string kind)
        {
            for (int i = list.Count - 1; i >= 0; i--)
            {
                string id = GetCommandId(list[i]);
                if (string.IsNullOrWhiteSpace(id) || !seen.Add(id))
                {
                    RaiseWarning(FilePath, "外部命令 ID 重复或为空（" + kind + "：" + (id ?? "(空)") + "），已跳过该条。", null);
                    list.RemoveAt(i);
                }
            }
        }

        private static string GetCommandId<T>(T item)
        {
            QatCommandConfig qat = item as QatCommandConfig;
            if (qat != null) return qat.CommandId;
            ComCommandConfig com = item as ComCommandConfig;
            if (com != null) return com.CommandId;
            UserCompositeCommandConfig user = item as UserCompositeCommandConfig;
            if (user != null) return user.CommandId;
            UiaCommandConfig uia = item as UiaCommandConfig;
            if (uia != null) return uia.CommandId;
            return null;
        }

        /// <summary>保存到磁盘（原子写 + 备份）。</summary>
        public void Save(int keepBackups)
        {
            JsonObject o = new JsonObject();
            o.Set("schemaVersion", CurrentSchemaVersion);
            o.Set("version", CurrentSchemaVersion);
            o.Set("_comment", "本文件由 PPT Shortcut Master 2.0 命令管理器维护。直接编辑前请先备份；升级不会覆盖已有条目。");

            JsonArray qat = new JsonArray();
            foreach (QatCommandConfig c in _qat) qat.Add(c.ToJson());
            o.Set("qat", qat);

            JsonArray com = new JsonArray();
            foreach (ComCommandConfig c in _com) com.Add(c.ToJson());
            o.Set("com", com);

            JsonArray user = new JsonArray();
            foreach (UserCompositeCommandConfig c in _user) user.Add(c.ToJson());
            o.Set("userCommands", user);

            JsonArray uia = new JsonArray();
            foreach (UiaCommandConfig c in _uia) uia.Add(c.ToJson());
            o.Set("uia", uia);

            string json = JsonWriter.Write(o, true);
            JsonValue reparsed;
            string err;
            if (!JsonParser.TryParse(json, out reparsed, out err))
                throw new InvalidOperationException("生成的外部命令配置未通过完整性校验：" + err);

            if (keepBackups > 0) new ConfigStore().BackupFile(FilePath, keepBackups);
            ConfigStore.WriteAtomic(FilePath, json);
        }

        // ---------------- 查询 ----------------

        public QatCommandConfig FindQat(string commandId)
        {
            foreach (QatCommandConfig c in _qat)
                if (string.Equals(c.CommandId, commandId, StringComparison.OrdinalIgnoreCase)) return c;
            return null;
        }

        public ComCommandConfig FindCom(string commandId)
        {
            foreach (ComCommandConfig c in _com)
                if (string.Equals(c.CommandId, commandId, StringComparison.OrdinalIgnoreCase)) return c;
            return null;
        }

        public UserCompositeCommandConfig FindUser(string commandId)
        {
            foreach (UserCompositeCommandConfig c in _user)
                if (string.Equals(c.CommandId, commandId, StringComparison.OrdinalIgnoreCase)) return c;
            return null;
        }

        public UiaCommandConfig FindUia(string commandId)
        {
            foreach (UiaCommandConfig c in _uia)
                if (string.Equals(c.CommandId, commandId, StringComparison.OrdinalIgnoreCase)) return c;
            return null;
        }

        /// <summary>按完整去重键查重（选项卡 + 锚点 + 菜单路径 + 按钮 + 点击方式）。</summary>
        public UiaCommandConfig FindUiaByKey(string key)
        {
            if (string.IsNullOrEmpty(key)) return null;
            foreach (UiaCommandConfig c in _uia)
                if (string.Equals(c.BuildKey(), key, StringComparison.OrdinalIgnoreCase)) return c;
            return null;
        }

        public UiaCommandConfig FindUiaByKey(UiaCommandConfig config)
        {
            return config != null ? FindUiaByKey(config.BuildKey()) : null;
        }

        public bool Contains(string commandId)
        {
            return FindQat(commandId) != null || FindCom(commandId) != null ||
                   FindUser(commandId) != null || FindUia(commandId) != null;
        }

        /// <summary>把四类外部命令转换为统一的命令定义。</summary>
        public List<CommandDefinition> ToCommandDefinitions()
        {
            List<CommandDefinition> result = new List<CommandDefinition>();
            foreach (QatCommandConfig c in _qat) result.Add(c.ToCommandDefinition());
            foreach (ComCommandConfig c in _com) result.Add(c.ToCommandDefinition());
            foreach (UserCompositeCommandConfig c in _user) result.Add(c.ToCommandDefinition());
            foreach (UiaCommandConfig c in _uia) result.Add(c.ToCommandDefinition());
            return result;
        }

        // ---------------- 增删改 ----------------

        /// <summary>
        /// 生成稳定且可读的命令 ID。已有同 ID 时追加序号，绝不静默覆盖别人的配置。
        /// </summary>
        public string GenerateCommandId(string prefix, string hint)
        {
            string baseId = MakeSlug(prefix, hint);
            string id = baseId;
            int n = 2;
            while (Contains(id))
            {
                id = baseId + "-" + n.ToString(CultureInfo.InvariantCulture);
                n++;
            }
            return id;
        }

        private static string MakeSlug(string prefix, string hint)
        {
            string raw = (prefix ?? "ext") + "." + (hint ?? string.Empty);
            StringBuilder sb = new StringBuilder();
            foreach (char c in raw)
            {
                if ((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') ||
                    c == '.' || c == '_' || c == '-' || c == '+')
                    sb.Append(char.ToLowerInvariant(c));
                else if (sb.Length > 0 && sb[sb.Length - 1] != '-')
                    sb.Append('-');
            }
            string s = sb.ToString().Trim('-', '.');
            if (s.Length == 0) s = prefix + "." + Guid.NewGuid().ToString("N").Substring(0, 6);
            if (s.Length > 64) s = s.Substring(0, 64).TrimEnd('-', '.');
            return s;
        }

        /// <summary>新增或更新 QAT 配置。commandId 为空或不存在时生成新 ID。</summary>
        public QatCommandConfig UpsertQat(QatCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            config.KeyTip = QatCommandConfig.NormalizeKeyTip(config.KeyTip);
            QatCommandConfig existing = FindQat(config.CommandId);
            if (existing == null)
            {
                if (string.IsNullOrWhiteSpace(config.CommandId))
                    config.CommandId = GenerateCommandId("qat", config.KeyTip ?? config.DisplayName);
                else if (Contains(config.CommandId))
                    config.CommandId = GenerateCommandId("qat", config.KeyTip ?? config.DisplayName);
                RemoveAny(config.CommandId);
                _qat.Add(config);
                return config;
            }
            existing.DisplayName = config.DisplayName;
            existing.KeyTip = QatCommandConfig.NormalizeKeyTip(config.KeyTip);
            existing.ExpectedLabel = config.ExpectedLabel;
            existing.SourceAddIn = config.SourceAddIn;
            existing.Notes = config.Notes;
            existing.Enabled = config.Enabled;
            existing.LastVerifiedUtc = config.LastVerifiedUtc ?? existing.LastVerifiedUtc;
            existing.LastValidationMessage = config.LastValidationMessage ?? existing.LastValidationMessage;
            return existing;
        }

        public ComCommandConfig UpsertCom(ComCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            ComCommandConfig existing = FindCom(config.CommandId);
            if (existing == null)
            {
                if (string.IsNullOrWhiteSpace(config.CommandId))
                    config.CommandId = GenerateCommandId("com", config.BuildExternalId());
                else if (Contains(config.CommandId))
                    config.CommandId = GenerateCommandId("com", config.BuildExternalId());
                RemoveAny(config.CommandId);
                _com.Add(config);
                return config;
            }
            existing.ProgId = config.ProgId;
            existing.MethodName = config.MethodName;
            existing.ArgumentsJson = config.ArgumentsJson;
            existing.DisplayName = config.DisplayName;
            existing.Notes = config.Notes;
            existing.Enabled = config.Enabled;
            existing.LastVerifiedUtc = config.LastVerifiedUtc ?? existing.LastVerifiedUtc;
            existing.LastValidationMessage = config.LastValidationMessage ?? existing.LastValidationMessage;
            return existing;
        }

        public UserCompositeCommandConfig UpsertUser(UserCompositeCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            UserCompositeCommandConfig existing = FindUser(config.CommandId);
            if (existing == null)
            {
                if (string.IsNullOrWhiteSpace(config.CommandId))
                    config.CommandId = GenerateCommandId("user", config.DisplayName);
                else if (Contains(config.CommandId))
                    config.CommandId = GenerateCommandId("user", config.DisplayName);
                RemoveAny(config.CommandId);
                _user.Add(config);
                return config;
            }
            existing.DisplayName = config.DisplayName;
            existing.Steps = config.Steps != null ? new List<string>(config.Steps) : new List<string>();
            existing.Notes = config.Notes;
            existing.Enabled = config.Enabled;
            return existing;
        }

        /// <summary>
        /// 新增或更新功能区按钮配置。扫描器按「选项卡 + 按钮名」查重；
        /// commandId 为空时自动生成，已有同键条目则更新而不是重复添加。
        /// </summary>
        public UiaCommandConfig UpsertUia(UiaCommandConfig config)
        {
            if (config == null) throw new ArgumentNullException("config");
            UiaCommandConfig existing = FindUia(config.CommandId);
            if (existing == null && !string.IsNullOrWhiteSpace(config.TabName))
                existing = FindUiaByKey(config);

            if (existing == null)
            {
                if (string.IsNullOrWhiteSpace(config.CommandId))
                    config.CommandId = GenerateCommandId("uia", config.TabName + "-" + config.AnchorName + "-" + config.ButtonName);
                else if (Contains(config.CommandId))
                    config.CommandId = GenerateCommandId("uia", config.TabName + "-" + config.AnchorName + "-" + config.ButtonName);
                RemoveAny(config.CommandId);
                _uia.Add(config);
                return config;
            }

            existing.DisplayName = config.DisplayName;
            existing.TabName = config.TabName;
            existing.ButtonName = config.ButtonName;
            existing.AutomationId = config.AutomationId;
            existing.AnchorName = config.AnchorName;
            existing.MenuPath = config.MenuPath;
            existing.ClickPart = config.ClickPart;
            existing.Description = config.Description;
            existing.Notes = config.Notes;
            existing.Enabled = config.Enabled;
            existing.LastVerifiedUtc = config.LastVerifiedUtc ?? existing.LastVerifiedUtc;
            existing.LastValidationMessage = config.LastValidationMessage ?? existing.LastValidationMessage;
            return existing;
        }

        public bool Remove(string commandId)
        {
            for (int i = 0; i < _qat.Count; i++)
                if (string.Equals(_qat[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _qat.RemoveAt(i); return true; }
            for (int i = 0; i < _com.Count; i++)
                if (string.Equals(_com[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _com.RemoveAt(i); return true; }
            for (int i = 0; i < _user.Count; i++)
                if (string.Equals(_user[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _user.RemoveAt(i); return true; }
            for (int i = 0; i < _uia.Count; i++)
                if (string.Equals(_uia[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _uia.RemoveAt(i); return true; }
            return false;
        }

        private void RemoveAny(string commandId)
        {
            if (string.IsNullOrWhiteSpace(commandId)) return;
            for (int i = 0; i < _qat.Count; i++)
                if (string.Equals(_qat[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _qat.RemoveAt(i); break; }
            for (int i = 0; i < _com.Count; i++)
                if (string.Equals(_com[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _com.RemoveAt(i); break; }
            for (int i = 0; i < _user.Count; i++)
                if (string.Equals(_user[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _user.RemoveAt(i); break; }
            for (int i = 0; i < _uia.Count; i++)
                if (string.Equals(_uia[i].CommandId, commandId, StringComparison.OrdinalIgnoreCase)) { _uia.RemoveAt(i); break; }
        }

        public string DescribeCounts()
        {
            return string.Format(CultureInfo.InvariantCulture,
                "外部命令：QAT {0} 条、COM {1} 条、功能区按钮 {2} 条、自定义组合 {3} 条",
                _qat.Count, _com.Count, _uia.Count, _user.Count);
        }

        /// <summary>供界面显示的一行摘要。</summary>
        public static string DescribeCommand(CommandDefinition c)
        {
            if (c == null) return "—";
            return string.Format(CultureInfo.InvariantCulture, "{0}（{1}，{2}）",
                c.Name, CommandProviders.GetDisplayName(c.EffectiveProviderId), c.Id);
        }
    }
}
