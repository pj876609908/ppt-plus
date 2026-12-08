using System;
using System.Collections.Generic;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>
    /// 命令目录（2.0 规划 §2.3 CommandCatalog）：在内置命令库 + 外部命令之上提供
    /// 界面需要的视图（分类、搜索、收藏、第三方命令）。
    /// 不持有配置，收藏状态由 ApplicationCore 注入。
    /// </summary>
    public sealed class CommandCatalog
    {
        private readonly CommandRegistry _registry;
        private readonly Func<IReadOnlyCollection<string>> _favorites;
        private readonly Action<string, bool> _setFavorite;

        public CommandCatalog(
            CommandRegistry registry,
            Func<IReadOnlyCollection<string>> favorites,
            Action<string, bool> setFavorite)
        {
            if (registry == null) throw new ArgumentNullException("registry");
            _registry = registry;
            _favorites = favorites;
            _setFavorite = setFavorite;
        }

        public CommandRegistry Registry { get { return _registry; } }

        public IReadOnlyList<CommandDefinition> All { get { return _registry.All; } }

        public CommandDefinition Find(string id) { return _registry.Get(id); }

        public List<string> GetCategories() { return _registry.GetCategories(); }

        public List<CommandDefinition> ByCategory(string category) { return _registry.ByCategory(category); }

        public List<CommandSearchHit> Search(string query, int maxResults)
        {
            return _registry.Search(query, maxResults);
        }

        public bool IsFavorite(string commandId)
        {
            if (_favorites == null || string.IsNullOrEmpty(commandId)) return false;
            IReadOnlyCollection<string> favs = _favorites();
            if (favs == null) return false;
            foreach (string id in favs)
                if (string.Equals(id, commandId, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public void SetFavorite(string commandId, bool favorite)
        {
            if (_setFavorite != null) _setFavorite(commandId, favorite);
        }

        public List<CommandDefinition> GetFavorites()
        {
            List<CommandDefinition> result = new List<CommandDefinition>();
            foreach (CommandDefinition c in _registry.All)
                if (IsFavorite(c.Id)) result.Add(c);
            return result;
        }

        public List<CommandDefinition> GetThirdParty()
        {
            List<CommandDefinition> result = new List<CommandDefinition>();
            foreach (CommandDefinition c in _registry.All)
                if (c.Source == CommandSource.ThirdParty) result.Add(c);
            return result;
        }

        /// <summary>命令管理器的「全部 / 已绑定 / 收藏 / 第三方」筛选。</summary>
        public List<CommandDefinition> Filter(string category, string query, bool favoriteOnly, bool thirdPartyOnly, int max)
        {
            List<CommandDefinition> result = new List<CommandDefinition>();
            IEnumerable<CommandDefinition> source;
            if (!string.IsNullOrWhiteSpace(query))
            {
                List<CommandDefinition> found = new List<CommandDefinition>();
                foreach (CommandSearchHit hit in _registry.Search(query, max > 0 ? max : 400)) found.Add(hit.Command);
                source = found;
            }
            else if (!string.IsNullOrWhiteSpace(category) && category != "*")
            {
                source = _registry.ByCategory(category);
            }
            else
            {
                source = _registry.All;
            }

            foreach (CommandDefinition c in source)
            {
                if (favoriteOnly && !IsFavorite(c.Id)) continue;
                if (thirdPartyOnly && c.Source != CommandSource.ThirdParty) continue;
                result.Add(c);
                if (max > 0 && result.Count >= max) break;
            }
            return result;
        }
    }
}
