using System;
using System.Collections.Generic;
using System.IO;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Config
{
    /// <summary>
    /// 用户数据目录布局（规划 §8.1）。
    /// 全部位于 %AppData% 下，避免安装目录的写权限问题。
    /// </summary>
    public static class AppPaths
    {
        private static string _rootOverride;

        /// <summary>
        /// 仅供测试使用：把数据根目录重定向到临时目录，
        /// 避免单元/集成测试写入并污染用户真实的 %AppData% 配置。
        /// 生产代码不要设置它。
        /// </summary>
        public static string RootOverride
        {
            get { return _rootOverride; }
            set { _rootOverride = string.IsNullOrWhiteSpace(value) ? null : value; }
        }

        public static string Root
        {
            get
            {
                if (_rootOverride != null) return _rootOverride;
                string p = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "PPTShortcutMaster");
                return p;
            }
        }

        public static string ConfigDir { get { return Path.Combine(Root, "Config"); } }
        public static string DatabaseDir { get { return Path.Combine(Root, "Database"); } }
        public static string BackupDir { get { return Path.Combine(Root, "Backup"); } }
        public static string LogsDir { get { return Path.Combine(Root, "Logs"); } }

        public static string SettingsFile { get { return Path.Combine(ConfigDir, "settings.json"); } }
        public static string ShortcutsFile { get { return Path.Combine(ConfigDir, "shortcuts.json"); } }
        public static string ProfilesFile { get { return Path.Combine(ConfigDir, "profiles.json"); } }
        public static string CommandsFile { get { return Path.Combine(DatabaseDir, "commands.json"); } }

        /// <summary>命令扫描工具写回的验证结果，优先级高于内置命令库。</summary>
        public static string VerificationFile { get { return Path.Combine(DatabaseDir, "verification.json"); } }

        /// <summary>用户自定义命令（不随插件升级被覆盖）。</summary>
        public static string UserCommandsFile { get { return Path.Combine(DatabaseDir, "user-commands.json"); } }

        public static void EnsureDirectories()
        {
            Directory.CreateDirectory(ConfigDir);
            Directory.CreateDirectory(DatabaseDir);
            Directory.CreateDirectory(BackupDir);
            Directory.CreateDirectory(LogsDir);
        }
    }

    /// <summary>settings.json 的全局开关。</summary>
    public sealed class AppSettings
    {
        public const int CurrentVersion = 1;

        public AppSettings()
        {
            Version = CurrentVersion;
            ActiveProfileId = "default";
            AllowUnverifiedCommands = false;
            IgnoreInjectedKeys = true;
            AllowCommandsInSlideShow = false;
            AllowCommandsWhileEditingText = false;
            StartPaused = false;
            ContextRefreshIntervalMs = 150;
            LogLevel = "Info";
            KeepBackups = 20;
            ShowHookHealthWarning = true;
            TreatCtrlAltAsAltGr = false;
            NudgeStepPoints = 1.0f;
        }

        public int Version { get; set; }
        /// <summary>当前生效的方案 ID。</summary>
        public string ActiveProfileId { get; set; }

        /// <summary>允许执行 Unverified 状态的命令（规划 §5.2 默认关闭）。</summary>
        public bool AllowUnverifiedCommands { get; set; }

        /// <summary>
        /// 忽略软件注入的按键事件（规划 §7.1）。默认开启以避免递归触发；
        /// 但远程桌面、触摸键盘、部分辅助输入工具的事件带有注入标记，
        /// 若这些场景下快捷键失效，可关闭本选项。
        /// </summary>
        public bool IgnoreInjectedKeys { get; set; }

        public bool AllowCommandsInSlideShow { get; set; }
        public bool AllowCommandsWhileEditingText { get; set; }
        /// <summary>随 PowerPoint 启动时保持暂停状态。</summary>
        public bool StartPaused { get; set; }

        /// <summary>上下文快照刷新间隔（毫秒）。钩子线程只读快照，该值决定状态滞后的上限。</summary>
        public int ContextRefreshIntervalMs { get; set; }

        /// <summary>Debug / Info / Warning / Error</summary>
        public string LogLevel { get; set; }

        public int KeepBackups { get; set; }

        /// <summary>钩子健康检查失败时是否弹出提示。</summary>
        public bool ShowHookHealthWarning { get; set; }

        /// <summary>
        /// 把 Ctrl+Alt+X 视为 AltGr 字符输入而不作为快捷键。
        /// 德语/法语等布局需要开启；中文与美式布局保持关闭（规划 §13 输入法风险）。
        /// </summary>
        public bool TreatCtrlAltAsAltGr { get; set; }

        /// <summary>微调命令（nudge_*）每次移动的磅数。1 磅 ≈ 0.353 毫米。</summary>
        public float NudgeStepPoints { get; set; }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("version", Version);
            o.Set("activeProfile", ActiveProfileId);
            o.Set("allowUnverifiedCommands", AllowUnverifiedCommands);
            o.Set("ignoreInjectedKeys", IgnoreInjectedKeys);
            o.Set("allowCommandsInSlideShow", AllowCommandsInSlideShow);
            o.Set("allowCommandsWhileEditingText", AllowCommandsWhileEditingText);
            o.Set("startPaused", StartPaused);
            o.Set("contextRefreshIntervalMs", ContextRefreshIntervalMs);
            o.Set("logLevel", LogLevel);
            o.Set("keepBackups", KeepBackups);
            o.Set("showHookHealthWarning", ShowHookHealthWarning);
            o.Set("treatCtrlAltAsAltGr", TreatCtrlAltAsAltGr);
            o.Set("nudgeStepPoints", (double)NudgeStepPoints);
            return o;
        }

        public static AppSettings FromJson(JsonObject o)
        {
            AppSettings s = new AppSettings();
            if (o == null) return s;
            s.Version = o.GetInt("version", CurrentVersion);
            s.ActiveProfileId = o.GetString("activeProfile", s.ActiveProfileId);
            s.AllowUnverifiedCommands = o.GetBool("allowUnverifiedCommands", s.AllowUnverifiedCommands);
            s.IgnoreInjectedKeys = o.GetBool("ignoreInjectedKeys", s.IgnoreInjectedKeys);
            s.AllowCommandsInSlideShow = o.GetBool("allowCommandsInSlideShow", s.AllowCommandsInSlideShow);
            s.AllowCommandsWhileEditingText = o.GetBool("allowCommandsWhileEditingText", s.AllowCommandsWhileEditingText);
            s.StartPaused = o.GetBool("startPaused", s.StartPaused);
            s.ContextRefreshIntervalMs = Clamp(o.GetInt("contextRefreshIntervalMs", s.ContextRefreshIntervalMs), 50, 2000);
            s.LogLevel = o.GetString("logLevel", s.LogLevel);
            s.KeepBackups = Clamp(o.GetInt("keepBackups", s.KeepBackups), 0, 200);
            s.ShowHookHealthWarning = o.GetBool("showHookHealthWarning", s.ShowHookHealthWarning);
            s.TreatCtrlAltAsAltGr = o.GetBool("treatCtrlAltAsAltGr", s.TreatCtrlAltAsAltGr);
            s.NudgeStepPoints = ClampFloat((float)o.GetDouble("nudgeStepPoints", s.NudgeStepPoints), 0.1f, 100f);
            return s;
        }

        private static int Clamp(int v, int lo, int hi) { return v < lo ? lo : (v > hi ? hi : v); }

        private static float ClampFloat(float v, float lo, float hi) { return v < lo ? lo : (v > hi ? hi : v); }
    }

    /// <summary>一套快捷键方案（规划 FR-011）。</summary>
    public sealed class Profile
    {
        public Profile()
        {
            Shortcuts = new List<ShortcutBinding>();
            CreatedAtUtc = DateTime.UtcNow;
            UpdatedAtUtc = DateTime.UtcNow;
        }

        public string Id { get; set; }
        public string Name { get; set; }
        public string Description { get; set; }
        public DateTime CreatedAtUtc { get; set; }
        public DateTime UpdatedAtUtc { get; set; }
        public List<ShortcutBinding> Shortcuts { get; set; }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("id", Id);
            o.Set("name", Name);
            if (!string.IsNullOrEmpty(Description)) o.Set("description", Description);
            o.Set("createdAt", CreatedAtUtc.ToString("o"));
            o.Set("updatedAt", UpdatedAtUtc.ToString("o"));
            JsonArray arr = new JsonArray();
            if (Shortcuts != null)
                foreach (ShortcutBinding b in Shortcuts)
                    if (b != null) arr.Add(b.ToJson());
            o.Set("shortcuts", arr);
            return o;
        }

        public static Profile FromJson(JsonObject o)
        {
            if (o == null) return null;
            Profile p = new Profile();
            p.Id = o.GetString("id", null);
            if (string.IsNullOrWhiteSpace(p.Id)) return null;
            p.Name = o.GetString("name", p.Id);
            p.Description = o.GetString("description", string.Empty);
            p.Shortcuts = new List<ShortcutBinding>();
            JsonArray arr = o.GetArray("shortcuts");
            if (arr != null)
            {
                foreach (JsonValue v in arr)
                {
                    JsonObject bo = v as JsonObject;
                    if (bo == null) continue;
                    ShortcutBinding b = ShortcutBinding.FromJson(bo);
                    if (b != null) p.Shortcuts.Add(b);
                }
            }
            return p;
        }

        public Profile Clone(string newId, string newName)
        {
            Profile copy = new Profile();
            copy.Id = newId;
            copy.Name = newName;
            copy.Description = Description;
            copy.CreatedAtUtc = DateTime.UtcNow;
            copy.UpdatedAtUtc = DateTime.UtcNow;
            copy.Shortcuts = new List<ShortcutBinding>();
            foreach (ShortcutBinding src in this.Shortcuts)
            {
                if (src == null) continue;
                copy.Shortcuts.Add(new ShortcutBinding
                {
                    // 复制体必须是新 ID，否则两个方案会出现相同的绑定标识
                    Id = Guid.NewGuid().ToString("N").Substring(0, 8),
                    Key = src.Key,
                    Chord = src.Chord,
                    ParseError = src.ParseError,
                    CommandId = src.CommandId,
                    Enabled = src.Enabled,
                    OverrideBuiltIn = src.OverrideBuiltIn,
                    AllowUnverified = src.AllowUnverified,
                    Notes = src.Notes
                });
            }
            return copy;
        }
    }

    /// <summary>全部方案 + 当前生效方案（profiles.json）。</summary>
    public sealed class ProfileSet
    {
        public const int CurrentVersion = 1;

        public ProfileSet()
        {
            Profiles = new List<Profile>();
        }

        public int Version { get; set; }
        public List<Profile> Profiles { get; set; }

        public Profile Get(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            foreach (Profile p in Profiles)
                if (string.Equals(p.Id, id, StringComparison.OrdinalIgnoreCase)) return p;
            return null;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("version", CurrentVersion);
            JsonArray arr = new JsonArray();
            foreach (Profile p in Profiles) if (p != null) arr.Add(p.ToJson());
            o.Set("profiles", arr);
            return o;
        }

        public static ProfileSet FromJson(JsonObject o)
        {
            ProfileSet set = new ProfileSet();
            if (o == null) return set;
            set.Version = o.GetInt("version", CurrentVersion);
            JsonArray arr = o.GetArray("profiles");
            if (arr != null)
            {
                foreach (JsonValue v in arr)
                {
                    Profile p = Profile.FromJson(v as JsonObject);
                    if (p != null) set.Profiles.Add(p);
                }
            }
            return set;
        }
    }
}
