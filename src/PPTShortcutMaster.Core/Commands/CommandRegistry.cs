using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>命令搜索命中项，带相关度分值用于排序。</summary>
    public sealed class CommandSearchHit
    {
        public CommandDefinition Command { get; set; }
        public int Score { get; set; }
        /// <summary>命中原因，界面可提示"匹配到英文名/关键词"。</summary>
        public string MatchedBy { get; set; }
    }

    /// <summary>
    /// 命令注册表：内置命令库 + 用户覆盖层 + 扫描工具验证结果三者合并后的最终视图。
    /// 只读使用；修改通过 Load/Merge 重建。
    /// </summary>
    public sealed class CommandRegistry
    {
        private const string EmbeddedCommandsResource = "PPTShortcutMaster.Data.commands.json";

        private readonly Dictionary<string, CommandDefinition> _byId =
            new Dictionary<string, CommandDefinition>(StringComparer.OrdinalIgnoreCase);
        private readonly List<CommandDefinition> _ordered = new List<CommandDefinition>();

        public int Count { get { return _ordered.Count; } }

        public IReadOnlyList<CommandDefinition> All { get { return _ordered; } }

        public CommandDefinition Get(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            CommandDefinition c;
            return _byId.TryGetValue(id, out c) ? c : null;
        }

        public bool Contains(string id) { return Get(id) != null; }

        /// <summary>按 CommandCategories.DisplayNames 的顺序返回出现过的分类。</summary>
        public List<string> GetCategories()
        {
            List<string> result = new List<string>();
            foreach (KeyValuePair<string, string> kv in CommandCategories.DisplayNames)
                if (HasCategory(kv.Key)) result.Add(kv.Key);
            foreach (CommandDefinition c in _ordered)
                if (!string.IsNullOrEmpty(c.Category) && result.IndexOf(c.Category) < 0) result.Add(c.Category);
            return result;
        }

        public bool HasCategory(string category)
        {
            foreach (CommandDefinition c in _ordered)
                if (string.Equals(c.Category, category, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public List<CommandDefinition> ByCategory(string category)
        {
            List<CommandDefinition> result = new List<CommandDefinition>();
            foreach (CommandDefinition c in _ordered)
                if (string.Equals(c.Category, category, StringComparison.OrdinalIgnoreCase)) result.Add(c);
            return result;
        }

        public int CountByAvailability(Availability availability)
        {
            int n = 0;
            foreach (CommandDefinition c in _ordered) if (c.Availability == availability) n++;
            return n;
        }

        /// <summary>
        /// 新增或替换一条命令（2.0 外部命令库合并入口）。
        /// 与 <see cref="MergeOverrides"/> 不同：这里提供完整定义，不做字段级合并。
        /// </summary>
        public void AddOrReplace(CommandDefinition command)
        {
            Add(command);
        }

        /// <summary>移除一条命令，返回是否移除。</summary>
        public bool Remove(string id)
        {
            if (string.IsNullOrEmpty(id)) return false;
            CommandDefinition existing;
            if (!_byId.TryGetValue(id, out existing)) return false;
            _byId.Remove(id);
            _ordered.Remove(existing);
            return true;
        }

        /// <summary>批量合并完整命令定义（外部命令库）。返回实际加入/覆盖的条数。</summary>
        public int MergeExternal(IEnumerable<CommandDefinition> commands)
        {
            int n = 0;
            if (commands == null) return 0;
            foreach (CommandDefinition c in commands)
            {
                if (c == null || string.IsNullOrEmpty(c.Id)) continue;
                Add(c);
                n++;
            }
            return n;
        }

        private void Add(CommandDefinition c)
        {
            if (c == null || string.IsNullOrEmpty(c.Id)) return;
            CommandDefinition existing;
            if (_byId.TryGetValue(c.Id, out existing))
            {
                // 覆盖已有定义（用户层或验证结果层），保持原有顺序位置
                int idx = _ordered.IndexOf(existing);
                _byId[c.Id] = c;
                if (idx >= 0) _ordered[idx] = c; else _ordered.Add(c);
                return;
            }
            _byId[c.Id] = c;
            _ordered.Add(c);
        }

        public void Clear()
        {
            _byId.Clear();
            _ordered.Clear();
        }

        /// <summary>从 JSON 根对象加载命令数组。</summary>
        public int Load(JsonValue root)
        {
            int added = 0;
            JsonArray arr = ExtractCommandArray(root);
            if (arr == null) return 0;
            foreach (JsonValue item in arr)
            {
                JsonObject o = item as JsonObject;
                if (o == null) continue;
                CommandDefinition c = CommandDefinition.FromJson(o);
                if (c == null) continue;
                Add(c);
                added++;
            }
            return added;
        }

        /// <summary>
        /// 合并覆盖层：只覆盖显式给出的字段，用于用户自定义命令与扫描工具的验证结果。
        /// 规划 §8.4：命令库升级时必须保留用户已有映射与自定义命令。
        /// </summary>
        public int MergeOverrides(JsonValue root)
        {
            int merged = 0;
            JsonArray arr = ExtractCommandArray(root);
            if (arr == null) return 0;

            foreach (JsonValue item in arr)
            {
                JsonObject o = item as JsonObject;
                if (o == null) continue;
                string id = o.GetString("id", null);
                if (string.IsNullOrWhiteSpace(id)) continue;

                CommandDefinition existing = Get(id);
                if (existing == null)
                {
                    // 用户新增的自定义命令
                    CommandDefinition c = CommandDefinition.FromJson(o);
                    if (c != null) { Add(c); merged++; }
                    continue;
                }

                if (o.ContainsKey("name")) existing.Name = o.GetString("name", existing.Name);
                if (o.ContainsKey("nameEn")) existing.NameEn = o.GetString("nameEn", existing.NameEn);
                if (o.ContainsKey("category")) existing.Category = o.GetString("category", existing.Category);
                if (o.ContainsKey("executionType")) existing.ExecutionType = o.GetEnum("executionType", existing.ExecutionType);
                if (o.ContainsKey("source")) existing.Source = o.GetEnum("source", existing.Source);
                if (o.ContainsKey("providerId")) existing.ProviderId = o.GetString("providerId", existing.ProviderId);
                if (o.ContainsKey("externalId")) existing.ExternalId = o.GetString("externalId", existing.ExternalId);
                if (o.ContainsKey("icon")) existing.Icon = o.GetString("icon", existing.Icon);
                if (o.ContainsKey("isEnabled")) existing.IsEnabled = o.GetBool("isEnabled", existing.IsEnabled);
                if (o.ContainsKey("favorite")) existing.IsFavorite = o.GetBool("favorite", existing.IsFavorite);
                if (o.ContainsKey("commandId")) existing.IdMso = o.GetString("commandId", existing.IdMso);
                if (o.ContainsKey("availability")) existing.Availability = o.GetEnum("availability", existing.Availability);
                if (o.ContainsKey("description")) existing.Description = o.GetString("description", existing.Description);
                if (o.ContainsKey("keywords")) existing.Keywords = o.GetString("keywords", existing.Keywords);
                if (o.ContainsKey("minShapeCount")) existing.MinShapeCount = o.GetInt("minShapeCount", existing.MinShapeCount);
                if (o.ContainsKey("maxShapeCount")) existing.MaxShapeCount = o.GetInt("maxShapeCount", existing.MaxShapeCount);
                if (o.ContainsKey("verifiedOnVersion")) existing.VerifiedOnVersion = o.GetString("verifiedOnVersion", existing.VerifiedOnVersion);
                if (o.ContainsKey("verifiedOnDate")) existing.VerifiedOnDate = o.GetString("verifiedOnDate", existing.VerifiedOnDate);
                if (o.ContainsKey("failureReason")) existing.FailureReason = o.GetString("failureReason", existing.FailureReason);
                if (o.ContainsKey("contexts"))
                {
                    List<string> ctx = o.GetStringList("contexts");
                    if (ctx.Count > 0) existing.AllowedContexts = Context.ContextMaskExtensions.Parse(ctx);
                }
                if (o.ContainsKey("subCommands")) existing.SubCommands = o.GetStringList("subCommands");
                merged++;
            }
            return merged;
        }

        private static JsonArray ExtractCommandArray(JsonValue root)
        {
            if (root == null) return null;
            JsonArray direct = root as JsonArray;
            if (direct != null) return direct;
            JsonObject o = root as JsonObject;
            if (o == null) return null;
            JsonArray arr = o.GetArray("commands");
            return arr;
        }

        /// <summary>
        /// 命令搜索（FR-009）：按中文名、英文名、命令 ID 与关键词匹配，相关度排序。
        /// 中文按子串匹配；英文与 ID 不区分大小写。
        /// </summary>
        public List<CommandSearchHit> Search(string query, int maxResults)
        {
            List<CommandSearchHit> hits = new List<CommandSearchHit>();
            if (string.IsNullOrWhiteSpace(query))
            {
                foreach (CommandDefinition c in _ordered)
                {
                    hits.Add(new CommandSearchHit { Command = c, Score = 0, MatchedBy = "全部" });
                    if (maxResults > 0 && hits.Count >= maxResults) break;
                }
                return hits;
            }

            string q = query.Trim();
            string qLower = q.ToLowerInvariant();

            foreach (CommandDefinition c in _ordered)
            {
                int score = 0;
                string matchedBy = null;

                if (string.Equals(c.Id, q, StringComparison.OrdinalIgnoreCase))
                {
                    score = 1000; matchedBy = "命令 ID 完全匹配";
                }
                else if (string.Equals(c.Name, q, StringComparison.Ordinal))
                {
                    score = 950; matchedBy = "中文名完全匹配";
                }
                else if (!string.IsNullOrEmpty(c.NameEn) && string.Equals(c.NameEn, q, StringComparison.OrdinalIgnoreCase))
                {
                    score = 900; matchedBy = "英文名完全匹配";
                }
                else if (!string.IsNullOrEmpty(c.Name) && c.Name.IndexOf(q, StringComparison.Ordinal) >= 0)
                {
                    score = 700 - Math.Min(c.Name.Length, 100); matchedBy = "中文名";
                }
                else if (!string.IsNullOrEmpty(c.NameEn) && c.NameEn.ToLowerInvariant().Contains(qLower))
                {
                    score = 600 - Math.Min(c.NameEn.Length, 100); matchedBy = "英文名";
                }
                else if (c.Id.ToLowerInvariant().Contains(qLower))
                {
                    score = 500 - Math.Min(c.Id.Length, 100); matchedBy = "命令 ID";
                }
                else if (!string.IsNullOrEmpty(c.IdMso) && c.IdMso.ToLowerInvariant().Contains(qLower))
                {
                    score = 450; matchedBy = "idMso";
                }
                else if (!string.IsNullOrEmpty(c.Keywords) && c.Keywords.ToLowerInvariant().Contains(qLower))
                {
                    score = 300; matchedBy = "关键词";
                }
                else if (!string.IsNullOrEmpty(c.Keywords) && c.Keywords.IndexOf(q, StringComparison.Ordinal) >= 0)
                {
                    score = 290; matchedBy = "关键词";
                }

                if (score > 0) hits.Add(new CommandSearchHit { Command = c, Score = score, MatchedBy = matchedBy });
            }

            hits.Sort(delegate(CommandSearchHit a, CommandSearchHit b)
            {
                int cmp = b.Score.CompareTo(a.Score);
                if (cmp != 0) return cmp;
                return string.Compare(a.Command.Name, b.Command.Name, StringComparison.Ordinal);
            });

            if (maxResults > 0 && hits.Count > maxResults) hits.RemoveRange(maxResults, hits.Count - maxResults);
            return hits;
        }

        public JsonObject ToJson()
        {
            JsonObject root = new JsonObject();
            root.Set("version", CommandCatalogFormat.CurrentVersion);
            JsonArray arr = new JsonArray();
            foreach (CommandDefinition c in _ordered) arr.Add(c.ToJson());
            root.Set("commands", arr);
            return root;
        }

        /// <summary>从程序集内嵌资源加载内置命令库。</summary>
        public static CommandRegistry FromEmbedded(Assembly assembly)
        {
            CommandRegistry r = new CommandRegistry();
            string text = ReadEmbeddedText(assembly ?? typeof(CommandRegistry).Assembly, EmbeddedCommandsResource);
            if (string.IsNullOrEmpty(text)) return r;

            JsonValue root;
            string err;
            if (!JsonParser.TryParse(text, out root, out err)) return r;
            r.Load(root);
            return r;
        }

        public static string ReadEmbeddedText(Assembly assembly, string resourceName)
        {
            if (assembly == null) return null;
            using (Stream s = assembly.GetManifestResourceStream(resourceName))
            {
                if (s == null) return null;
                using (StreamReader sr = new StreamReader(s, Encoding.UTF8)) return sr.ReadToEnd();
            }
        }
    }

    /// <summary>commands.json 的顶层结构与版本约定。</summary>
    public static class CommandCatalogFormat
    {
        public const int CurrentVersion = 1;

        public static JsonValue ParseCatalog(string jsonText, out string error, out int version)
        {
            version = 0;
            JsonValue root;
            if (!JsonParser.TryParse(jsonText, out root, out error)) return null;
            JsonObject o = root as JsonObject;
            if (o != null) version = o.GetInt("version", CurrentVersion);
            error = null;
            return root;
        }

        public static string FormatOfficeVersion(string rawVersion)
        {
            if (string.IsNullOrEmpty(rawVersion)) return "unknown";
            // 16.0.20326.20100 -> 保留前两段作为产品线标识
            string[] parts = rawVersion.Split('.');
            return parts.Length >= 2
                ? string.Format(CultureInfo.InvariantCulture, "{0}.{1}", parts[0], parts[1])
                : rawVersion;
        }
    }
}
