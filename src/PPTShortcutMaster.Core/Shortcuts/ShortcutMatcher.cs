using System;
using System.Collections.Generic;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Keyboard;

namespace PPTShortcutMaster.Core.Shortcuts
{
    /// <summary>一条用户快捷键映射（规划 §8.2）。</summary>
    public sealed class ShortcutBinding
    {
        public ShortcutBinding()
        {
            Id = Guid.NewGuid().ToString("N").Substring(0, 8);
            Enabled = true;
            Notes = string.Empty;
            Policy = ConflictPolicy.Contextual;
            Context = string.Empty;
        }

        public ShortcutBinding(string id, string key, string commandId)
            : this()
        {
            Id = id;
            Key = key;
            CommandId = commandId;
        }

        public string Id { get; set; }
        /// <summary>原始写法，例如 "Ctrl+Shift+L"。规范化后的结果见 <see cref="Chord"/>。</summary>
        public string Key { get; set; }
        public string CommandId { get; set; }
        public bool Enabled { get; set; }
        /// <summary>用户已确认覆盖 PowerPoint 原生快捷键（规划 §4.5）。</summary>
        public bool OverrideBuiltIn { get; set; }
        /// <summary>用户已确认绑定 Unverified 状态的命令（规划 §5.2）。</summary>
        public bool AllowUnverified { get; set; }

        /// <summary>冲突处理策略（2.0 规划 §3.4）。默认按上下文。</summary>
        public ConflictPolicy Policy { get; set; }

        /// <summary>
        /// 绑定额外的上下文限制，逗号/空格分隔的 ContextState 名称。
        /// 为空时使用命令自身声明的 contexts；非空时两者都要满足。
        /// </summary>
        public string Context
        {
            get { return _context; }
            set
            {
                _context = value;
                _contextMask = null;
            }
        }

        private string _context = string.Empty;
        private ContextMask? _contextMask;

        /// <summary>解析 <see cref="Context"/> 得到的掩码；未设置时返回 null。</summary>
        public ContextMask? ContextMask
        {
            get
            {
                if (string.IsNullOrWhiteSpace(Context)) return null;
                if (!_contextMask.HasValue)
                {
                    System.Collections.Generic.List<string> names =
                        new System.Collections.Generic.List<string>(Context.Split(
                            new[] { ',', ';', ' ', '|' }, StringSplitOptions.RemoveEmptyEntries));
                    _contextMask = ContextMaskExtensions.Parse(names);
                }
                return _contextMask;
            }
        }

        public string Notes { get; set; }

        /// <summary>解析后的组合键；解析失败时为 <see cref="KeyChord.Empty"/>。</summary>
        public KeyChord Chord { get; set; }

        /// <summary>Key 字段的解析错误，非空表示该条配置无效。</summary>
        public string ParseError { get; set; }

        public bool HasValidChord { get { return Chord.IsValid && string.IsNullOrEmpty(ParseError); } }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("id", Id);
            o.Set("key", Chord.IsValid ? Chord.ToDisplayString() : Key);
            o.Set("commandId", CommandId);
            o.Set("enabled", Enabled);
            if (OverrideBuiltIn) o.Set("overrideBuiltIn", true);
            if (AllowUnverified) o.Set("allowUnverified", true);
            if (Policy != ConflictPolicy.Contextual) o.Set("conflictPolicy", Policy.ToString());
            if (!string.IsNullOrEmpty(Context)) o.Set("context", Context);
            if (!string.IsNullOrEmpty(Notes)) o.Set("notes", Notes);
            return o;
        }

        public static ShortcutBinding FromJson(JsonObject o)
        {
            if (o == null) return null;
            ShortcutBinding b = new ShortcutBinding();
            b.Id = o.GetString("id", b.Id);
            b.Key = o.GetString("key", string.Empty);
            b.CommandId = o.GetString("commandId", null);
            b.Enabled = o.GetBool("enabled", true);
            b.OverrideBuiltIn = o.GetBool("overrideBuiltIn", false);
            b.AllowUnverified = o.GetBool("allowUnverified", false);
            b.Policy = o.GetEnum("conflictPolicy", ConflictPolicy.Contextual);
            b.Context = o.GetString("context", string.Empty);
            b.Notes = o.GetString("notes", string.Empty);

            KeyChord chord;
            string err;
            if (KeyChord.TryParse(b.Key, out chord, out err))
            {
                b.Chord = chord;
                b.ParseError = null;
                // 回写规范化形式，让配置文件保持稳定
                b.Key = chord.ToDisplayString();
            }
            else
            {
                b.Chord = KeyChord.Empty;
                b.ParseError = err;
            }
            return b;
        }
    }

    public enum MatchStatus
    {
        /// <summary>没有绑定，或上下文不可信——按键必须原样传递给 PowerPoint。</summary>
        NotBound = 0,
        /// <summary>命中且允许执行——按键应被拦截，命令投递到 UI 线程。</summary>
        Hit = 1,
        /// <summary>命中绑定但当前不允许执行——按键仍传递给 PowerPoint，仅记录日志。</summary>
        Blocked = 2
    }

    public sealed class ShortcutMatch
    {
        private static readonly ShortcutMatch _notBound = new ShortcutMatch
        {
            Status = MatchStatus.NotBound
        };

        public static ShortcutMatch NotBound { get { return _notBound; } }

        public MatchStatus Status { get; set; }
        public ShortcutBinding Binding { get; set; }
        public CommandDefinition Command { get; set; }
        /// <summary>Blocked 时的原因，用于日志与界面提示。</summary>
        public string Reason { get; set; }

        /// <summary>是否应拦截该按键（FR-002）。上下文不明确时不拦截（规划 §7.2）。</summary>
        public bool ShouldSwallow { get { return Status == MatchStatus.Hit; } }

        public static ShortcutMatch Hit_(ShortcutBinding b, CommandDefinition c)
        {
            return new ShortcutMatch { Status = MatchStatus.Hit, Binding = b, Command = c };
        }

        public static ShortcutMatch Blocked_(ShortcutBinding b, CommandDefinition c, string reason)
        {
            return new ShortcutMatch { Status = MatchStatus.Blocked, Binding = b, Command = c, Reason = reason };
        }
    }

    /// <summary>匹配器的全局开关，来自 settings.json。</summary>
    public sealed class MatcherOptions
    {
        /// <summary>是否允许执行 Unverified 状态的命令。</summary>
        public bool AllowUnverifiedCommands { get; set; }
        /// <summary>放映中是否允许执行排版类命令（默认否，规划 §7.2）。</summary>
        public bool AllowCommandsInSlideShow { get; set; }
        /// <summary>正在编辑文本时是否允许执行未显式声明 TextEditing 的命令（默认否）。</summary>
        public bool AllowCommandsWhileEditingText { get; set; }

        public MatcherOptions()
        {
            AllowUnverifiedCommands = false;
            AllowCommandsInSlideShow = false;
            AllowCommandsWhileEditingText = false;
        }
    }

    /// <summary>
    /// 快捷键匹配引擎。必须在钩子线程上以 O(1) 完成，因此内部只用一个不可变字典；
    /// 重建时整体替换引用，保证钩子线程读到的永远是一致快照。
    /// </summary>
    public sealed class ShortcutMatcher
    {
        private readonly CommandRegistry _registry;
        private volatile Dictionary<KeyChord, ShortcutBinding> _byChord =
            new Dictionary<KeyChord, ShortcutBinding>();
        private volatile MatcherOptions _options = new MatcherOptions();

        public ShortcutMatcher(CommandRegistry registry)
        {
            if (registry == null) throw new ArgumentNullException("registry");
            _registry = registry;
        }

        public CommandRegistry Registry { get { return _registry; } }

        public MatcherOptions Options
        {
            get { return _options; }
            set { _options = value ?? new MatcherOptions(); }
        }

        public int BindingCount
        {
            get { return _byChord.Count; }
        }

        /// <summary>
        /// 重建映射表。同一组合键出现多次时，后出现的记录胜出，
        /// 但 <see cref="DetectInternalConflicts"/> 会在保存前拦住这种情况。
        /// </summary>
        public void Rebuild(IEnumerable<ShortcutBinding> bindings)
        {
            Dictionary<KeyChord, ShortcutBinding> map = new Dictionary<KeyChord, ShortcutBinding>();
            if (bindings != null)
            {
                foreach (ShortcutBinding b in bindings)
                {
                    if (b == null || !b.Enabled || !b.HasValidChord) continue;
                    map[b.Chord] = b;
                }
            }
            _byChord = map;
        }

        public ShortcutBinding FindBinding(KeyChord chord)
        {
            ShortcutBinding b;
            return _byChord.TryGetValue(chord, out b) ? b : null;
        }

        /// <summary>
        /// 判定一次按键。此方法在键盘钩子回调内被调用，
        /// 严禁在其中进行任何 COM 调用、IO 或加锁。
        /// </summary>
        public ShortcutMatch Match(KeyEventInfo key, KeyContext ctx)
        {
            if (!key.IsDown) return ShortcutMatch.NotBound;

            // 模拟输入（QAT 的 Alt+KeyTip）期间：不匹配、不拦截，原样交给 PowerPoint。
            // 否则插件自己的注入键会再次命中快捷键，形成递归（2.0 规划 §6）。
            if (ctx.SyntheticInputActive) return ShortcutMatch.NotBound;

            // 前台不是本 PowerPoint 实例：完全不干预（规划 §7.1、§13 多实例风险）
            if (!ctx.ForegroundIsHost) return ShortcutMatch.NotBound;
            if (ctx.ListeningPaused) return ShortcutMatch.NotBound;

            Dictionary<KeyChord, ShortcutBinding> map = _byChord;
            ShortcutBinding binding;
            if (!map.TryGetValue(key.ToChord(), out binding)) return ShortcutMatch.NotBound;

            // PassThrough：用户明确要求让给宿主/系统，键直接放行（绑定保留以便以后改回）
            if (binding.Policy == ConflictPolicy.PassThrough)
                return ShortcutMatch.NotBound;

            // 上下文不可信（快照过期等）——优先放行
            if (!ctx.IsContextReliable)
                return ShortcutMatch.Blocked_(binding, null, "上下文信息不可用，已放行按键。");

            ContextState state = ctx.EffectiveState;

            // 模态对话框：默认放行按键，不执行自定义命令（规划 §7.2）
            if (state == ContextState.ModalDialog)
                return ShortcutMatch.Blocked_(binding, null, "存在模态对话框，已放行按键。");

            CommandDefinition cmd = _registry.Get(binding.CommandId);
            if (cmd == null)
                return ShortcutMatch.Blocked_(binding, null, "命令 '" + binding.CommandId + "' 不存在于命令库。");

            if (!cmd.IsEnabled)
                return ShortcutMatch.Blocked_(binding, cmd, "命令已被禁用（命令管理器中可重新启用）。");

            // 绑定级上下文是命令上下文的额外收窄：两者都满足才执行（2.0 规划 §3.3）。
            ContextMask? bindingMask = binding.ContextMask;
            if (bindingMask.HasValue && (bindingMask.Value & state.ToMask()) == ContextMask.None)
                return ShortcutMatch.Blocked_(binding, cmd,
                    "该绑定仅在 " + string.Join(", ", ContextMaskExtensions.ToNames(bindingMask.Value).ToArray()) +
                    " 下生效，当前上下文为 " + ContextMaskExtensions.Describe(state) + "。");

            if (cmd.Availability == Availability.Unsupported)
                return ShortcutMatch.Blocked_(binding, cmd,
                    string.IsNullOrEmpty(cmd.FailureReason)
                        ? "命令在当前 Office 版本不受支持。"
                        : "命令不受支持：" + cmd.FailureReason);

            MatcherOptions opt = _options;
            if (cmd.Availability == Availability.Unverified && !binding.AllowUnverified && !opt.AllowUnverifiedCommands)
                return ShortcutMatch.Blocked_(binding, cmd,
                    "命令尚未经过验证（Unverified）。请在命令扫描工具中验证，或在设置中允许执行未验证命令。");

            if (!cmd.CanRunIn(state))
            {
                if (state == ContextState.SlideShow && !opt.AllowCommandsInSlideShow)
                    return ShortcutMatch.Blocked_(binding, cmd, "放映中默认禁用该命令。");
                if (state == ContextState.TextEditing && !opt.AllowCommandsWhileEditingText)
                    return ShortcutMatch.Blocked_(binding, cmd, "正在编辑文本，已放行按键以避免破坏输入。");
                return ShortcutMatch.Blocked_(binding, cmd,
                    "当前上下文（" + ContextMaskExtensions.Describe(state) + "）不允许执行该命令。");
            }

            int shapeCount = ctx.Host != null ? ctx.Host.SelectedShapeCount : 0;
            string countReason;
            if (!cmd.CheckShapeCount(shapeCount, out countReason))
                return ShortcutMatch.Blocked_(binding, cmd, countReason);

            return ShortcutMatch.Hit_(binding, cmd);
        }

        /// <summary>
        /// 内部重复映射检测（FR-007）。返回按组合键分组的冲突项，默认禁止保存。
        /// </summary>
        public static List<ConflictGroup> DetectInternalConflicts(IEnumerable<ShortcutBinding> bindings)
        {
            Dictionary<KeyChord, List<ShortcutBinding>> groups = new Dictionary<KeyChord, List<ShortcutBinding>>();
            List<KeyChord> order = new List<KeyChord>();

            if (bindings != null)
            {
                foreach (ShortcutBinding b in bindings)
                {
                    if (b == null || !b.HasValidChord) continue;
                    List<ShortcutBinding> list;
                    if (!groups.TryGetValue(b.Chord, out list))
                    {
                        list = new List<ShortcutBinding>();
                        groups[b.Chord] = list;
                        order.Add(b.Chord);
                    }
                    list.Add(b);
                }
            }

            List<ConflictGroup> result = new List<ConflictGroup>();
            foreach (KeyChord chord in order)
            {
                List<ShortcutBinding> list = groups[chord];
                if (list.Count > 1) result.Add(new ConflictGroup { Chord = chord, Bindings = list });
            }
            return result;
        }
    }

    /// <summary>一组指向同一组合键的映射。</summary>
    public sealed class ConflictGroup
    {
        public KeyChord Chord { get; set; }
        public List<ShortcutBinding> Bindings { get; set; }
    }
}
