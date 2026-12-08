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

        /// <summary>
        /// 2.0 外部命令库：第三方 QAT 按钮、第三方 COM 自动化、用户自定义组合命令。
        /// 与 1.x 的 Database 目录保持一致，避免升级时移动用户数据。
        /// </summary>
        public static string ExternalCommandsFile { get { return Path.Combine(DatabaseDir, "external-commands.json"); } }

        /// <summary>
        /// 2.0 配置迁移日志与回滚点目录。迁移前会把整个 Config 目录与外部命令文件
        /// 复制到 <c>Backup\migration-YYYYMMDD-HHmmss\</c>，失败时自动回滚。
        /// </summary>
        public static string MigrationBackupRoot { get { return Path.Combine(BackupDir, "migration"); } }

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
        public const int CurrentVersion = 2;

        /// <summary>
        /// 2.0 配置结构版本（规划 §8）。与 <see cref="Version"/> 分开：
        /// Version 表示插件写配置的行为版本，SchemaVersion 只描述字段结构，
        /// 迁移逻辑按它判断是否需要备份/升级。
        /// </summary>
        public const int CurrentSchemaVersion = 2;

        public AppSettings()
        {
            Version = CurrentVersion;
            SchemaVersion = CurrentSchemaVersion;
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
            ShowStartupNotice = true;
            StartupNoticeShown = false;
            AllowSingleKeyShortcuts = false;
            LogAllKeyEvents = false;
            ForegroundGraceMs = 1500;
            SwallowAltKeyUp = false;
            QatSimulationTimeoutMs = 1500;
            QatVerifyBeforeExecute = true;
            FavoriteCommandIds = new List<string>();
        }

        public int Version { get; set; }

        /// <summary>配置结构版本。读到旧值（0/1）时由 ConfigMigrator 升级并备份。</summary>
        public int SchemaVersion { get; set; }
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

        /// <summary>
        /// 首次成功加载后在 PowerPoint 里弹出一次确认提示。
        ///
        /// 为什么需要：加载项加载失败时 Office 是**完全静默**的——不报错、不弹窗，
        /// 只是把 LoadBehavior 改掉，用户唯一能观察到的就是"功能区没有那个选项卡"。
        /// 而"没有选项卡"和"根本没加载"从界面上无法区分。一个主动的成功提示把这个
        /// 二义性消掉了：看到提示 = 一定加载成功；没看到 = 一定没走到初始化完成。
        /// </summary>
        public bool ShowStartupNotice { get; set; }

        /// <summary>
        /// 确认提示是否已经展示过。只在提示**成功弹出之后**才写盘，
        /// 这样若弹出本身失败，下次启动仍会重试，不会静默吞掉这唯一一次机会。
        /// </summary>
        public bool StartupNoticeShown { get; set; }

        /// <summary>
        /// 允许绑定**无修饰键的单键**（如把水平居中绑到 C、左对齐绑到 L）。
        ///
        /// 默认关闭，因为单键与文本输入天然冲突：在文本框里打 "c" 必须打出字符 c，
        /// 不能被解释成"居中"。开启后仍有一层保护——命令自己声明的 contexts 会挡住
        /// TextEditing 状态（<see cref="Shortcuts.ShortcutMatcher.Match"/> 里的 CanRunIn 检查），
        /// 所以只要命令限定在 MultipleShapes / SingleShape，编辑文本时按键会原样放行。
        ///
        /// 残余风险：上下文快照是周期刷新的（默认 150ms），刚双击进入文本编辑的瞬间
        /// 快照可能还停留在 SingleShape，此时敲下的第一个字母有被吞掉的可能。
        /// 因此这是显式 opt-in，界面上会给出警告。
        /// </summary>
        public bool AllowSingleKeyShortcuts { get; set; }

        /// <summary>
        /// 把**每一次按键**的判定结果写进日志（含放行的）。
        ///
        /// 排障用：快捷键"没反应"时，这是唯一能区分「钩子没收到按键」/
        /// 「收到了但没匹配上」/「匹配上了但被上下文挡住」的手段。
        /// 常态开启会快速刷日志，所以默认关闭。
        /// </summary>
        public bool LogAllKeyEvents { get; set; }

        /// <summary>
        /// 前台被**系统临时窗口**（Alt+Tab 切换器、前台交接暂存窗口、任务栏、触摸键盘等）
        /// 占住时，仍然认为用户在本 PowerPoint 里的宽容上限（毫秒）。0 = 关闭宽容。
        ///
        /// 为什么需要：低级键盘钩子的回调发生在系统把按键投递给目标窗口**之前**，
        /// 于是切窗口的那一瞬间前台往往属于 explorer 而不是 PowerPoint。
        /// 只按「前台窗口属于本进程」硬判会导致快捷键在 alt-tab 之后一直不生效，
        /// 且现象与「钩子没收到按键」完全一样（见 IMPLEMENTATION_NOTES §6.3）。
        ///
        /// 取值上限的意义：宽容期越长，越可能把本该发给别的应用的快捷键吞掉。
        /// 1500ms 足够覆盖切换器动画（约 250–500ms），又远小于一次真实的换窗口操作。
        /// </summary>
        public int ForegroundGraceMs { get; set; }

        /// <summary>
        /// 命中的组合键含 Alt 时，是否连 Alt 的 key-up 一起吞掉。**默认 false**。
        ///
        /// 关掉的理由：Alt 的 key-down 是正常放行的，只吞 key-up 会让 PowerPoint 和
        /// 资源管理器都收不到这次 Alt 的释放，于是它们认为 Alt 仍被按住。之后用户
        /// Alt+Tab 时切换器（explorer 的 MultitaskingViewFrame / ForegroundStaging）
        /// 会卡在屏幕上占住前台，把「前台是不是 PowerPoint」永久判成否——这正是
        /// 「第一次按成功、后面全不生效」的成因之一（见 IMPLEMENTATION_NOTES §6.3）。
        ///
        /// 打开它只解决一个视觉小问题：不让 PowerPoint 在 Alt 抬起时弹 KeyTip 字母提示。
        /// 只有在确实被 KeyTip 打扰时才开，且此时插件内部会按时过期这个挂起，
        /// 不会再污染后续无关的 Alt 按键。
        /// </summary>
        public bool SwallowAltKeyUp { get; set; }

        /// <summary>
        /// QAT 模拟输入保护窗口（毫秒，2.0 规划 §6）。注入 Alt + KeyTip 期间，
        /// 键盘钩子会直接放行，避免模拟按键回流触发快捷键。窗口越短越安全，
        /// 但必须覆盖 PowerPoint 处理 KeyTip 的时间；默认 1500ms。
        /// </summary>
        public int QatSimulationTimeoutMs { get; set; }

        /// <summary>
        /// 执行 QAT 按钮前先验证 KeyTip 是否仍指向预期按钮（2.0 规划 §4.4）。
        /// 默认开启；无法枚举 QAT 时验证会降级为「跳过」，不会阻止执行。
        /// </summary>
        public bool QatVerifyBeforeExecute { get; set; }

        /// <summary>收藏的命令 ID（2.0 规划 §9：命令管理器支持收藏）。</summary>
        public List<string> FavoriteCommandIds { get; set; }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("version", Version);
            o.Set("schemaVersion", SchemaVersion);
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
            o.Set("showStartupNotice", ShowStartupNotice);
            o.Set("startupNoticeShown", StartupNoticeShown);
            o.Set("allowSingleKeyShortcuts", AllowSingleKeyShortcuts);
            o.Set("logAllKeyEvents", LogAllKeyEvents);
            o.Set("foregroundGraceMs", ForegroundGraceMs);
            o.Set("swallowAltKeyUp", SwallowAltKeyUp);
            o.Set("qatSimulationTimeoutMs", QatSimulationTimeoutMs);
            o.Set("qatVerifyBeforeExecute", QatVerifyBeforeExecute);
            if (FavoriteCommandIds != null && FavoriteCommandIds.Count > 0)
                o.Set("favoriteCommandIds", FavoriteCommandIds);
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
            s.ShowStartupNotice = o.GetBool("showStartupNotice", s.ShowStartupNotice);
            s.StartupNoticeShown = o.GetBool("startupNoticeShown", s.StartupNoticeShown);
            s.AllowSingleKeyShortcuts = o.GetBool("allowSingleKeyShortcuts", s.AllowSingleKeyShortcuts);
            s.LogAllKeyEvents = o.GetBool("logAllKeyEvents", s.LogAllKeyEvents);
            s.ForegroundGraceMs = Clamp(o.GetInt("foregroundGraceMs", s.ForegroundGraceMs), 0, 10000);
            s.SwallowAltKeyUp = o.GetBool("swallowAltKeyUp", s.SwallowAltKeyUp);
            s.SchemaVersion = o.GetInt("schemaVersion", o.GetInt("version", 1));
            s.QatSimulationTimeoutMs = Clamp(o.GetInt("qatSimulationTimeoutMs", s.QatSimulationTimeoutMs), 300, 5000);
            s.QatVerifyBeforeExecute = o.GetBool("qatVerifyBeforeExecute", s.QatVerifyBeforeExecute);
            s.FavoriteCommandIds = o.GetStringList("favoriteCommandIds");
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
                    Policy = src.Policy,
                    Context = src.Context,
                    Notes = src.Notes
                });
            }
            return copy;
        }
    }

    /// <summary>全部方案 + 当前生效方案（profiles.json）。</summary>
    public sealed class ProfileSet
    {
        public const int CurrentVersion = 2;

        public ProfileSet()
        {
            Profiles = new List<Profile>();
            Version = CurrentVersion;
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
            o.Set("schemaVersion", CurrentVersion);
            JsonArray arr = new JsonArray();
            foreach (Profile p in Profiles) if (p != null) arr.Add(p.ToJson());
            o.Set("profiles", arr);
            return o;
        }

        public static ProfileSet FromJson(JsonObject o)
        {
            ProfileSet set = new ProfileSet();
            if (o == null) return set;
            set.Version = o.GetInt("schemaVersion", o.GetInt("version", CurrentVersion));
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
