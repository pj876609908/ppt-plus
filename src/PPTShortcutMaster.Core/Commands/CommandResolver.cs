using System;
using System.Collections.Generic;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>
    /// 命令解析器（2.0 规划 §2.3 CommandResolver）：把「命令 ID / 快捷键」解析成
    /// 可执行对象，供界面与诊断使用。快捷键引擎本身仍然走 O(1) 字典，不经由这里。
    /// </summary>
    public sealed class CommandResolver
    {
        private readonly CommandRegistry _registry;

        public CommandResolver(CommandRegistry registry)
        {
            if (registry == null) throw new ArgumentNullException("registry");
            _registry = registry;
        }

        public CommandDefinition Resolve(string commandId)
        {
            return _registry.Get(commandId);
        }

        public List<ShortcutBinding> BindingsFor(string commandId, Config.Profile profile)
        {
            List<ShortcutBinding> result = new List<ShortcutBinding>();
            if (profile == null || profile.Shortcuts == null || string.IsNullOrEmpty(commandId)) return result;
            foreach (ShortcutBinding b in profile.Shortcuts)
            {
                if (b == null) continue;
                if (string.Equals(b.CommandId, commandId, StringComparison.OrdinalIgnoreCase)) result.Add(b);
            }
            return result;
        }

        /// <summary>按组合键反查绑定。多方案/多个绑定时返回第一个。</summary>
        public ShortcutBinding ResolveChord(KeyChord chord, Config.Profile profile)
        {
            if (profile == null || profile.Shortcuts == null) return null;
            foreach (ShortcutBinding b in profile.Shortcuts)
            {
                if (b == null || !b.HasValidChord) continue;
                if (b.Chord == chord) return b;
            }
            return null;
        }

        /// <summary>列出所有无法解析到命令的绑定（诊断/界面修复用）。</summary>
        public List<ShortcutBinding> FindOrphanBindings(Config.Profile profile)
        {
            List<ShortcutBinding> result = new List<ShortcutBinding>();
            if (profile == null || profile.Shortcuts == null) return result;
            foreach (ShortcutBinding b in profile.Shortcuts)
            {
                if (b == null) continue;
                if (_registry.Get(b.CommandId) == null) result.Add(b);
            }
            return result;
        }
    }
}
