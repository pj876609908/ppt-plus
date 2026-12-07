using System;
using System.Collections.Generic;
using System.Reflection;
using System.Text;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Config
{
    /// <summary>
    /// 出厂默认配置的唯一来源是内嵌资源 data/defaults.json（规划 §10）。
    /// 这里只负责读取与容错，不再在代码里重复维护一份默认映射表，避免两处真相漂移。
    /// </summary>
    public static class DefaultProfileFactory
    {
        public const string DefaultProfileId = "default";
        public const string DefaultProfileName = "默认方案";

        private const string ResourceName = "PPTShortcutMaster.Data.defaults.json";
        private const string LogSource = "Defaults";

        private static JsonObject _cachedRoot;

        private static JsonObject LoadRoot()
        {
            if (_cachedRoot != null) return _cachedRoot;

            string text = CommandRegistry.ReadEmbeddedText(
                typeof(DefaultProfileFactory).Assembly, ResourceName);

            if (string.IsNullOrWhiteSpace(text))
            {
                LogService.Instance.Warning(LogSource,
                    "未找到内嵌默认配置资源 " + ResourceName + "，将使用空方案。");
                return null;
            }

            JsonValue root;
            string err;
            if (!JsonParser.TryParse(text, out root, out err))
            {
                LogService.Instance.Error(LogSource,
                    "内嵌默认配置解析失败：" + err);
                return null;
            }

            _cachedRoot = root as JsonObject;
            return _cachedRoot;
        }

        /// <summary>创建默认方案。读取失败时返回一个空的合法方案，保证插件仍可启动。</summary>
        public static Profile Create()
        {
            JsonObject root = LoadRoot();
            if (root != null)
            {
                Profile p = Profile.FromJson(root.GetObject("profile"));
                if (p != null)
                {
                    if (string.IsNullOrEmpty(p.Id)) p.Id = DefaultProfileId;
                    if (string.IsNullOrEmpty(p.Name)) p.Name = DefaultProfileName;
                    return p;
                }
                LogService.Instance.Warning(LogSource, "默认配置中缺少有效的 profile 节点。");
            }
            return CreateEmpty();
        }

        public static Profile CreateEmpty()
        {
            Profile p = new Profile();
            p.Id = DefaultProfileId;
            p.Name = DefaultProfileName;
            p.Description = "空方案（默认配置不可用时的回退）。";
            return p;
        }

        /// <summary>创建默认设置。</summary>
        public static AppSettings CreateSettings()
        {
            JsonObject root = LoadRoot();
            if (root != null)
            {
                JsonObject s = root.GetObject("settings");
                if (s != null) return AppSettings.FromJson(s);
            }
            return new AppSettings();
        }

        public static IEnumerable<string> DefaultCommandIds()
        {
            Profile p = Create();
            foreach (ShortcutBinding b in p.Shortcuts)
                if (b != null && !string.IsNullOrEmpty(b.CommandId)) yield return b.CommandId;
        }

        public static string DescribeDefaults()
        {
            Profile p = Create();
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("PPT Shortcut Master 默认快捷键：");
            foreach (ShortcutBinding b in p.Shortcuts)
            {
                sb.AppendLine(string.Format("  {0,-24} {1}", b.Key, b.Notes));
            }
            return sb.ToString();
        }
    }
}
