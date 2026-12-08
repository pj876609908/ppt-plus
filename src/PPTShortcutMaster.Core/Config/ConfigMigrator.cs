using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Config
{
    /// <summary>一次配置迁移的结果（2.0 规划 §8）。</summary>
    public sealed class ConfigMigrationResult
    {
        public bool Needed { get; set; }
        public bool Migrated { get; set; }
        public int FromSchemaVersion { get; set; }
        public int ToSchemaVersion { get; set; }
        public string BackupDir { get; set; }
        public string Message { get; set; }

        public override string ToString()
        {
            if (!Needed) return "配置已是最新结构（schemaVersion " + ToSchemaVersion + "），无需迁移。";
            return (Migrated ? "配置已迁移" : "配置迁移未执行") +
                   "：schemaVersion " + FromSchemaVersion + " → " + ToSchemaVersion +
                   (string.IsNullOrEmpty(BackupDir) ? string.Empty : "，备份：" + BackupDir);
        }
    }

    /// <summary>
    /// 配置迁移器（2.0 规划 §8、§13 工程原则 7）。
    ///
    /// 规则：
    /// - **先备份后写入**：迁移前把 Config 与 Database 下的关键文件复制到
    ///   <c>Backup\migration\migration-时间戳\</c>；
    /// - **失败自动回滚**：任何一步抛异常，都把备份文件复制回原位，绝不留下半迁移状态；
    /// - **不覆盖用户旧配置**：只提升 schemaVersion 并补齐新字段，原有命令/快捷键保持不变；
    /// - 迁移后重新解析每个写出的文件，确认没有产生损坏的 JSON。
    /// </summary>
    public sealed class ConfigMigrator
    {
        public const int CurrentSchemaVersion = AppSettings.CurrentSchemaVersion;
        private const int KeepMigrationBackups = 10;

        /// <summary>
        /// 必须在调用时现取 AppPaths —— 不能在静态字段里缓存。
        /// 测试会把 AppPaths.RootOverride 重定向到临时目录；静态缓存会让后一个测试
        /// 继续备份到前一个测试的路径，甚至落到真实 %AppData%。
        /// </summary>
        private static string[] GetBackupFiles()
        {
            return new[]
            {
                AppPaths.SettingsFile,
                AppPaths.ProfilesFile,
                AppPaths.ShortcutsFile,
                AppPaths.ExternalCommandsFile,
                AppPaths.UserCommandsFile,
                AppPaths.VerificationFile
            };
        }

        /// <summary>非致命问题（备份失败、旧版本过高等）。</summary>
        public event EventHandler<ConfigWarningEventArgs> Warning;

        private void RaiseWarning(string file, string message, Exception ex)
        {
            EventHandler<ConfigWarningEventArgs> h = Warning;
            if (h == null) return;
            try { h(this, new ConfigWarningEventArgs(file, message, ex)); } catch { }
        }

        /// <summary>
        /// 按需迁移。调用方应先加载 settings / profiles / external，再调用本方法。
        /// </summary>
        public ConfigMigrationResult Migrate(
            ConfigStore store,
            AppSettings settings,
            ProfileSet profiles,
            ExternalCommandStore external,
            bool force)
        {
            if (store == null) throw new ArgumentNullException("store");
            if (settings == null) throw new ArgumentNullException("settings");

            int from = settings.SchemaVersion;
            if (from <= 0) from = 1;
            int profilesVersion = profiles != null ? profiles.Version : CurrentSchemaVersion;
            int externalVersion = external != null ? external.LoadedSchemaVersion : CurrentSchemaVersion;

            bool needed = force || from < CurrentSchemaVersion ||
                          profilesVersion < CurrentSchemaVersion ||
                          externalVersion < CurrentSchemaVersion;

            ConfigMigrationResult result = new ConfigMigrationResult
            {
                Needed = needed,
                FromSchemaVersion = from,
                ToSchemaVersion = CurrentSchemaVersion
            };

            if (!needed)
            {
                result.Migrated = true;
                result.Message = result.ToString();
                return result;
            }

            string backupDir = CreateBackupDirectory();
            result.BackupDir = backupDir;
            List<string> createdFiles = new List<string>();
            foreach (string path in GetBackupFiles())
                if (!File.Exists(path)) createdFiles.Add(path);
            try
            {
                // 1) 备份（即使目录里没有任何文件也保留目录，便于事后定位）
                BackupExistingFiles(backupDir);

                // 2) 结构调整（只补字段，不动用户数据）
                settings.SchemaVersion = CurrentSchemaVersion;
                if (settings.Version < AppSettings.CurrentVersion) settings.Version = AppSettings.CurrentVersion;
                DropMissingFavorites(settings);
                if (profiles != null) profiles.Version = CurrentSchemaVersion;

                // 3) 落盘
                store.SaveSettings(settings);
                if (profiles != null)
                {
                    store.SaveProfiles(profiles, settings.KeepBackups);
                    Profile active = profiles.Get(settings.ActiveProfileId);
                    if (active == null && profiles.Profiles.Count > 0) active = profiles.Profiles[0];
                    if (active != null) store.WriteShortcutsMirror(active, settings.KeepBackups);
                }
                if (external != null) external.Save(settings.KeepBackups);

                // 4) 校验：重新解析，确保写出的是合法 JSON
                VerifyJson(AppPaths.SettingsFile);
                VerifyJson(AppPaths.ProfilesFile);
                if (File.Exists(AppPaths.ExternalCommandsFile)) VerifyJson(AppPaths.ExternalCommandsFile);

                result.Migrated = true;
                result.Message = result.ToString();
                return result;
            }
            catch (Exception ex)
            {
                bool rolledBack = TryRollback(backupDir, createdFiles);
                string message = "配置迁移失败：" + ex.Message +
                                 (rolledBack
                                     ? "。已从备份回滚，原配置保持不变。"
                                     : "。**回滚也失败**，请手动用备份目录恢复：" + backupDir);
                RaiseWarning(AppPaths.ConfigDir, message, ex);
                throw new InvalidOperationException(message, ex);
            }
        }

        /// <summary>收藏列表里引用了已不存在的命令时清理掉，避免界面出现空行。</summary>
        private static void DropMissingFavorites(AppSettings settings)
        {
            // 这里只做去重/去空；命令是否存在由 ApplicationCore 在命令库加载后校验，
            // 因为迁移器在 Core 里不持有 CommandRegistry。
            if (settings.FavoriteCommandIds == null)
            {
                settings.FavoriteCommandIds = new List<string>();
                return;
            }
            List<string> cleaned = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string id in settings.FavoriteCommandIds)
            {
                if (string.IsNullOrWhiteSpace(id)) continue;
                if (seen.Add(id.Trim())) cleaned.Add(id.Trim());
            }
            settings.FavoriteCommandIds = cleaned;
        }

        private string CreateBackupDirectory()
        {
            string stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff", CultureInfo.InvariantCulture);
            string dir = Path.Combine(AppPaths.MigrationBackupRoot, "migration-" + stamp);
            Directory.CreateDirectory(dir);
            PruneOldBackups();
            return dir;
        }

        private void PruneOldBackups()
        {
            try
            {
                if (!Directory.Exists(AppPaths.MigrationBackupRoot)) return;
                string[] dirs = Directory.GetDirectories(AppPaths.MigrationBackupRoot, "migration-*");
                if (dirs.Length <= KeepMigrationBackups) return;
                Array.Sort(dirs, StringComparer.Ordinal);
                int remove = dirs.Length - KeepMigrationBackups;
                for (int i = 0; i < remove; i++)
                {
                    try { Directory.Delete(dirs[i], true); } catch { }
                }
            }
            catch { }
        }

        private void BackupExistingFiles(string backupDir)
        {
            foreach (string source in GetBackupFiles())
            {
                try
                {
                    if (!File.Exists(source)) continue;
                    string target = Path.Combine(backupDir, Path.GetFileName(source));
                    // Config 与 Database 下可能同名（当前不会），加序号避免互相覆盖
                    int n = 2;
                    while (File.Exists(target))
                    {
                        target = Path.Combine(backupDir,
                            Path.GetFileNameWithoutExtension(source) + "-" + n.ToString(CultureInfo.InvariantCulture) +
                            Path.GetExtension(source));
                        n++;
                    }
                    File.Copy(source, target, false);
                }
                catch (Exception ex)
                {
                    RaiseWarning(source, "备份配置文件失败（继续迁移）：" + ex.Message, ex);
                }
            }
        }

        private bool TryRollback(string backupDir, List<string> createdFiles)
        {
            if (string.IsNullOrEmpty(backupDir) || !Directory.Exists(backupDir)) return false;
            bool ok = true;
            try
            {
                foreach (string target in GetBackupFiles())
                {
                    string name = Path.GetFileName(target);
                    string backup = Path.Combine(backupDir, name);
                    if (!File.Exists(backup)) continue;
                    try
                    {
                        Directory.CreateDirectory(Path.GetDirectoryName(target));
                        File.Copy(backup, target, true);
                    }
                    catch (Exception ex)
                    {
                        ok = false;
                        RaiseWarning(target, "回滚复制失败：" + ex.Message, ex);
                    }
                }

                // 迁移过程中新建的文件在备份里没有对应项：回滚时必须删掉，
                // 否则会留下「半个新配置」，比迁移失败本身更难查。
                if (createdFiles != null)
                {
                    foreach (string created in createdFiles)
                    {
                        try { if (File.Exists(created)) File.Delete(created); }
                        catch (Exception ex)
                        {
                            ok = false;
                            RaiseWarning(created, "回滚删除新建文件失败：" + ex.Message, ex);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ok = false;
                RaiseWarning(backupDir, "回滚失败：" + ex.Message, ex);
            }
            return ok;
        }

        private void VerifyJson(string path)
        {
            string text = ConfigStore.ReadTextOrNull(path);
            if (string.IsNullOrWhiteSpace(text)) return;
            JsonValue root;
            string err;
            if (!JsonParser.TryParse(text, out root, out err))
                throw new InvalidOperationException("迁移后 " + Path.GetFileName(path) + " 不是合法 JSON：" + err);
        }
    }
}
