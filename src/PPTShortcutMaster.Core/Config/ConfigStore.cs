using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Config
{
    /// <summary>
    /// 配置文件读写（规划 §8.4）：
    /// - 保存前验证 JSON 完整性；
    /// - 临时文件写入后替换，降低异常中断造成损坏的风险；
    /// - 重大修改前自动备份，并按 keepBackups 数量滚动清理；
    /// - 无法解析时保留原文件不覆盖，并走恢复路径。
    /// </summary>
    public sealed class ConfigStore
    {
        private readonly object _ioLock = new object();

        /// <summary>非致命问题通知（配置损坏、迁移、回退），由调用方写入日志。</summary>
        public event EventHandler<ConfigWarningEventArgs> Warning;

        private void RaiseWarning(string file, string message, Exception ex)
        {
            EventHandler<ConfigWarningEventArgs> h = Warning;
            if (h != null)
            {
                try { h(this, new ConfigWarningEventArgs(file, message, ex)); }
                catch { /* 日志回调自身异常不得影响配置流程 */ }
            }
        }

        // ---------- 通用原子 IO ----------

        /// <summary>UTF-8（无 BOM）写出，先写临时文件再替换目标。</summary>
        public static void WriteAtomic(string path, string content)
        {
            if (path == null) throw new ArgumentNullException("path");
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            string tmp = path + "." + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp";
            byte[] bytes = new UTF8Encoding(false).GetBytes(content ?? string.Empty);

            using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                fs.Write(bytes, 0, bytes.Length);
                fs.Flush(true);
            }

            try
            {
                if (File.Exists(path))
                {
                    string bak = path + ".prev";
                    try { if (File.Exists(bak)) File.Delete(bak); } catch { }
                    File.Replace(tmp, path, bak);
                }
                else
                {
                    File.Move(tmp, path);
                }
            }
            catch (Exception)
            {
                // File.Replace 在某些卷/权限组合下会失败，退化为覆盖写
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                File.WriteAllBytes(path, bytes);
            }
        }

        public static string ReadTextOrNull(string path)
        {
            try
            {
                if (!File.Exists(path)) return null;
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (StreamReader sr = new StreamReader(fs, Encoding.UTF8, true))
                    return sr.ReadToEnd();
            }
            catch
            {
                return null;
            }
        }

        // ---------- settings.json ----------

        public AppSettings LoadSettings()
        {
            string path = AppPaths.SettingsFile;
            string text = ReadTextOrNull(path);
            if (string.IsNullOrWhiteSpace(text)) return new AppSettings();

            JsonValue root;
            string err;
            if (!JsonParser.TryParse(text, out root, out err))
            {
                RaiseWarning(path, "settings.json 解析失败，已使用默认设置。原因：" + err, null);
                return new AppSettings();
            }

            AppSettings s = AppSettings.FromJson(root as JsonObject);
            MigrateSettings(s, path);
            return s;
        }

        public void SaveSettings(AppSettings settings)
        {
            if (settings == null) throw new ArgumentNullException("settings");
            lock (_ioLock)
            {
                string path = AppPaths.SettingsFile;
                BackupFile(path, settings.KeepBackups);
                settings.Version = AppSettings.CurrentVersion;
                settings.SchemaVersion = AppSettings.CurrentSchemaVersion;
                WriteAtomic(path, JsonWriter.Write(settings.ToJson(), true));
            }
        }

        private void MigrateSettings(AppSettings s, string path)
        {
            // 结构性迁移由 ConfigMigrator 负责（备份 + 回滚）。这里只做版本告警，
            // 不在读取路径上写盘——否则用户只想看一眼配置也会产生备份。
            if (s.SchemaVersion > AppSettings.CurrentSchemaVersion)
                RaiseWarning(path, string.Format(CultureInfo.InvariantCulture,
                    "settings.json 结构版本 {0} 高于当前插件支持的 {1}，部分新选项可能被忽略。",
                    s.SchemaVersion, AppSettings.CurrentSchemaVersion), null);
        }

        // ---------- profiles.json ----------

        public ProfileSet LoadProfiles()
        {
            string path = AppPaths.ProfilesFile;
            string text = ReadTextOrNull(path);

            if (!string.IsNullOrWhiteSpace(text))
            {
                JsonValue root;
                string err;
                if (JsonParser.TryParse(text, out root, out err))
                {
                    ProfileSet set = ProfileSet.FromJson(root as JsonObject);
                    if (set.Profiles.Count > 0) return set;
                    RaiseWarning(path, "profiles.json 中没有有效方案，将重建默认方案。", null);
                }
                else
                {
                    RaiseWarning(path, "profiles.json 解析失败（" + err + "），尝试从 shortcuts.json 恢复。", null);
                    Profile recovered = TryRecoverFromShortcutsMirror();
                    if (recovered != null)
                    {
                        ProfileSet fallback = new ProfileSet();
                        fallback.Profiles.Add(recovered);
                        return fallback;
                    }
                }
            }

            return CreateDefaultSet();
        }

        /// <summary>
        /// profiles.json 损坏时的恢复路径：把 shortcuts.json 镜像读回成一个方案。
        /// </summary>
        public Profile TryRecoverFromShortcutsMirror()
        {
            string text = ReadTextOrNull(AppPaths.ShortcutsFile);
            if (string.IsNullOrWhiteSpace(text)) return null;

            JsonValue root;
            string err;
            if (!JsonParser.TryParse(text, out root, out err)) return null;
            JsonObject o = root as JsonObject;
            if (o == null) return null;

            Profile p = new Profile();
            p.Id = o.GetString("profileId", "recovered");
            p.Name = o.GetString("profileName", "已恢复方案");
            p.Description = "由 shortcuts.json 镜像恢复（原 profiles.json 损坏）。";
            JsonArray arr = o.GetArray("shortcuts");
            if (arr != null)
            {
                foreach (JsonValue v in arr)
                {
                    ShortcutBinding b = ShortcutBinding.FromJson(v as JsonObject);
                    if (b != null) p.Shortcuts.Add(b);
                }
            }
            return p;
        }

        public void SaveProfiles(ProfileSet set, int keepBackups)
        {
            if (set == null) throw new ArgumentNullException("set");
            lock (_ioLock)
            {
                string path = AppPaths.ProfilesFile;
                BackupFile(path, keepBackups);

                set.Version = ProfileSet.CurrentVersion;
                string json = JsonWriter.Write(set.ToJson(), true);

                // 保存前验证 JSON 完整性（规划 §8.4）
                JsonValue reparsed;
                string err;
                if (!JsonParser.TryParse(json, out reparsed, out err))
                    throw new InvalidOperationException("生成的配置无法通过完整性校验，已放弃写入：" + err);

                WriteAtomic(path, json);
            }
        }

        /// <summary>
        /// 写出当前生效方案的只读镜像。
        /// 引擎不以它为准（唯一真相是 profiles.json），但它有两个用途：
        /// 1) 让用户和第三方工具能直接看到"现在生效的是什么"；
        /// 2) profiles.json 损坏时的恢复来源。
        /// </summary>
        public void WriteShortcutsMirror(Profile active, int keepBackups)
        {
            if (active == null) return;
            lock (_ioLock)
            {
                JsonObject o = new JsonObject();
                o.Set("version", ProfileSet.CurrentVersion);
                o.Set("schemaVersion", ProfileSet.CurrentVersion);
                o.Set("profileId", active.Id);
                o.Set("profileName", active.Name);
                o.Set("generatedAtUtc", DateTime.UtcNow.ToString("o"));
                o.Set("note", "本文件由插件自动生成，用于查看与灾难恢复。修改请通过插件界面，直接编辑可能被覆盖。");
                JsonArray arr = new JsonArray();
                foreach (ShortcutBinding b in active.Shortcuts)
                    if (b != null) arr.Add(b.ToJson());
                o.Set("shortcuts", arr);

                string path = AppPaths.ShortcutsFile;
                BackupFile(path, keepBackups);
                WriteAtomic(path, JsonWriter.Write(o, true));
            }
        }

        // ---------- 备份 ----------

        /// <summary>把现有文件复制进 Backup\ 目录，并滚动清理旧备份。</summary>
        public void BackupFile(string path, int keepBackups)
        {
            try
            {
                if (!File.Exists(path)) return;
                Directory.CreateDirectory(AppPaths.BackupDir);

                string name = Path.GetFileNameWithoutExtension(path);
                string stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff", CultureInfo.InvariantCulture);
                string target = Path.Combine(AppPaths.BackupDir, name + "-" + stamp + ".json");
                File.Copy(path, target, true);
                PruneBackups(name, keepBackups);
            }
            catch (Exception ex)
            {
                RaiseWarning(path, "创建备份失败：" + ex.Message, ex);
            }
        }

        private void PruneBackups(string baseName, int keep)
        {
            if (keep <= 0) return;
            try
            {
                string dir = AppPaths.BackupDir;
                if (!Directory.Exists(dir)) return;
                string prefix = baseName + "-";
                List<string> files = new List<string>();
                foreach (string f in Directory.GetFiles(dir, prefix + "*.json")) files.Add(f);
                if (files.Count <= keep) return;

                files.Sort(delegate(string a, string b)
                {
                    return string.Compare(Path.GetFileName(a), Path.GetFileName(b), StringComparison.Ordinal);
                });

                int remove = files.Count - keep;
                for (int i = 0; i < remove; i++)
                {
                    try { File.Delete(files[i]); } catch { }
                }
            }
            catch { }
        }

        // ---------- 默认方案 ----------

        public static ProfileSet CreateDefaultSet()
        {
            ProfileSet set = new ProfileSet();
            set.Version = ProfileSet.CurrentVersion;
            set.Profiles.Add(DefaultProfileFactory.Create());
            return set;
        }

        /// <summary>
        /// 恢复默认配置：先备份现有文件，再写回内置默认方案（规划 §4.1）。
        /// </summary>
        public ProfileSet RestoreDefaults(AppSettings settings)
        {
            int keep = settings != null ? settings.KeepBackups : 20;
            BackupFile(AppPaths.ProfilesFile, keep);
            BackupFile(AppPaths.SettingsFile, keep);
            BackupFile(AppPaths.ShortcutsFile, keep);

            ProfileSet set = CreateDefaultSet();
            SaveProfiles(set, keep);
            if (settings != null)
            {
                settings.ActiveProfileId = set.Profiles.Count > 0 ? set.Profiles[0].Id : "default";
                SaveSettings(settings);
            }
            if (set.Profiles.Count > 0) WriteShortcutsMirror(set.Profiles[0], keep);
            return set;
        }

        // ---------- 导入导出（FR-012）----------

        public string ExportProfile(Profile profile)
        {
            if (profile == null) throw new ArgumentNullException("profile");
            JsonObject o = new JsonObject();
            o.Set("format", "ppt-shortcut-master/profile");
            o.Set("version", ProfileSet.CurrentVersion);
            o.Set("exportedAtUtc", DateTime.UtcNow.ToString("o"));
            o.Set("profile", profile.ToJson());
            return JsonWriter.Write(o, true);
        }

        public Profile ImportProfileJson(string jsonText, out string error)
        {
            error = null;
            JsonValue root;
            if (!JsonParser.TryParse(jsonText, out root, out error)) return null;

            JsonObject o = root as JsonObject;
            if (o == null) { error = "导入文件顶层必须是 JSON 对象。"; return null; }

            JsonObject profileObj = o.GetObject("profile");
            Profile p = Profile.FromJson(profileObj ?? o);
            if (p == null) { error = "导入文件中未找到有效的方案数据。"; return null; }

            // 重新生成绑定 ID：导入的方案可能与现有方案并存，
            // 沿用文件里的 ID 会让两个方案出现相同的绑定标识，给界面选择与去重带来歧义。
            foreach (ShortcutBinding b in p.Shortcuts)
            {
                if (b != null) b.Id = Guid.NewGuid().ToString("N").Substring(0, 8);
            }

            return p;
        }

        /// <summary>把方案加入集合，必要时重命名以避免 ID 冲突。</summary>
        public static string AddProfileWithUniqueId(ProfileSet set, Profile incoming)
        {
            string baseId = string.IsNullOrEmpty(incoming.Id) ? "imported" : incoming.Id;
            string id = baseId;
            int n = 2;
            while (set.Get(id) != null)
            {
                id = baseId + "-" + n.ToString(CultureInfo.InvariantCulture);
                n++;
            }
            incoming.Id = id;
            if (set.Get(incoming.Name ?? string.Empty) != null || string.IsNullOrEmpty(incoming.Name))
                incoming.Name = id;
            set.Profiles.Add(incoming);
            return id;
        }
    }

    public sealed class ConfigWarningEventArgs : EventArgs
    {
        public ConfigWarningEventArgs(string file, string message, Exception exception)
        {
            File = file;
            Message = message;
            Exception = exception;
        }

        public string File { get; private set; }
        public string Message { get; private set; }
        public Exception Exception { get; private set; }
    }
}
