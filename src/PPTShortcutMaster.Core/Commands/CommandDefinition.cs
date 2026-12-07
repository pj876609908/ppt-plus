using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>命令执行方式（规划 §2.3）。</summary>
    public enum ExecutionType
    {
        /// <summary>通过 CommandBars.ExecuteMso 调用 PowerPoint 内置 Ribbon 命令。</summary>
        Mso = 0,
        /// <summary>通过 PowerPoint 对象模型（COM）实现，用于精细排版。</summary>
        Interop = 1,
        /// <summary>插件自身实现的独有功能。</summary>
        Custom = 2,
        /// <summary>多个命令串联执行。</summary>
        Composite = 3
    }

    /// <summary>命令可用性分级（规划 §5.2）。</summary>
    public enum Availability
    {
        /// <summary>在目标 Office 版本中实际执行成功。</summary>
        Verified = 0,
        /// <summary>仅在特定选择或编辑上下文中可执行。</summary>
        Conditional = 1,
        /// <summary>仅收录，尚未完成执行验证——默认不允许绑定。</summary>
        Unverified = 2,
        /// <summary>无法通过已知公开接口稳定执行。</summary>
        Unsupported = 3
    }

    /// <summary>命令分类（规划 §5.1，并补充实际功能区上的其余选项卡）。</summary>
    public static class CommandCategories
    {
        public const string Alignment = "Alignment";
        public const string Arrange = "Arrange";
        public const string Group = "Group";
        public const string Shape = "Shape";
        public const string Text = "Text";
        public const string Table = "Table";
        public const string Picture = "Picture";
        public const string Insert = "Insert";
        public const string Slide = "Slide";
        public const string SlideMaster = "SlideMaster";
        public const string Transition = "Transition";
        public const string Animation = "Animation";
        public const string Design = "Design";
        public const string View = "View";
        public const string Review = "Review";
        public const string Draw = "Draw";
        public const string File = "File";
        public const string Export = "Export";
        public const string Security = "Security";
        public const string Edit = "Edit";
        public const string Custom = "Custom";

        /// <summary>分类 ID -> 中文名，用于界面左侧导航。顺序即界面显示顺序。</summary>
        public static readonly KeyValuePair<string, string>[] DisplayNames =
        {
            new KeyValuePair<string, string>(Alignment, "对齐与分布"),
            new KeyValuePair<string, string>(Arrange, "对象层级"),
            new KeyValuePair<string, string>(Group, "组合管理"),
            new KeyValuePair<string, string>(Shape, "形状操作"),
            new KeyValuePair<string, string>(Text, "文本排版"),
            new KeyValuePair<string, string>(Table, "表格"),
            new KeyValuePair<string, string>(Picture, "图片处理"),
            new KeyValuePair<string, string>(Insert, "插入操作"),
            new KeyValuePair<string, string>(Slide, "幻灯片"),
            new KeyValuePair<string, string>(SlideMaster, "母版视图"),
            new KeyValuePair<string, string>(Transition, "切换"),
            new KeyValuePair<string, string>(Animation, "动画"),
            new KeyValuePair<string, string>(Draw, "绘图与墨迹"),
            new KeyValuePair<string, string>(Design, "设计"),
            new KeyValuePair<string, string>(View, "视图管理"),
            new KeyValuePair<string, string>(Review, "审阅"),
            new KeyValuePair<string, string>(File, "文件"),
            new KeyValuePair<string, string>(Export, "导出与共享"),
            new KeyValuePair<string, string>(Security, "安全与保护"),
            new KeyValuePair<string, string>(Edit, "编辑"),
            new KeyValuePair<string, string>(Custom, "自定义命令")
        };

        public static string GetDisplayName(string categoryId)
        {
            foreach (KeyValuePair<string, string> kv in DisplayNames)
                if (string.Equals(kv.Key, categoryId, StringComparison.OrdinalIgnoreCase)) return kv.Value;
            return string.IsNullOrEmpty(categoryId) ? "未分类" : categoryId;
        }
    }

    /// <summary>
    /// 一条可绑定命令的元数据。对应 commands.json 中的一条记录（规划 §8.3）。
    /// </summary>
    public sealed class CommandDefinition
    {
        public CommandDefinition(string id)
        {
            Id = id;
            Name = id;
            NameEn = string.Empty;
            Category = CommandCategories.Custom;
            ExecutionType = ExecutionType.Custom;
            IdMso = null;
            Availability = Availability.Unverified;
            AllowedContexts = ContextMask.Any;
            Description = string.Empty;
            Keywords = string.Empty;
            MinShapeCount = 0;
            MaxShapeCount = int.MaxValue;
            SubCommands = new List<string>();
        }

        /// <summary>稳定的内部标识，用户配置引用它。不随显示名变化。</summary>
        public string Id { get; set; }
        /// <summary>中文显示名。</summary>
        public string Name { get; set; }
        /// <summary>英文显示名，便于按英文搜索。</summary>
        public string NameEn { get; set; }
        public string Category { get; set; }
        public ExecutionType ExecutionType { get; set; }
        /// <summary>ExecutionType == Mso 时的内置控件 ID。</summary>
        public string IdMso { get; set; }
        public Availability Availability { get; set; }
        /// <summary>允许执行的上下文掩码。</summary>
        public ContextMask AllowedContexts { get; set; }
        public string Description { get; set; }
        /// <summary>搜索关键词（空格分隔），支持中文别名。</summary>
        public string Keywords { get; set; }

        /// <summary>对选中形状数量的要求，0 表示不要求。</summary>
        public int MinShapeCount { get; set; }
        public int MaxShapeCount { get; set; }

        /// <summary>ExecutionType == Composite 时按顺序执行的子命令 ID。</summary>
        public List<string> SubCommands { get; set; }

        /// <summary>验证信息：Office 版本与验证日期，由命令扫描工具写入。</summary>
        public string VerifiedOnVersion { get; set; }
        public string VerifiedOnDate { get; set; }
        /// <summary>验证失败原因，Availability == Unsupported 时填写。</summary>
        public string FailureReason { get; set; }

        /// <summary>
        /// 是否可以被绑定。规划 §5.2：Unverified 与 Unsupported 默认不允许绑定，
        /// 需用户在设置中显式开启"允许绑定未验证命令"。
        /// </summary>
        public bool IsBindableByDefault
        {
            get
            {
                return Availability == Availability.Verified || Availability == Availability.Conditional;
            }
        }

        public bool CanRunIn(ContextState state)
        {
            return (AllowedContexts & state.ToMask()) != ContextMask.None;
        }

        /// <summary>检查选中形状数量是否满足要求；不满足时给出原因。</summary>
        public bool CheckShapeCount(int selectedShapeCount, out string reason)
        {
            reason = null;
            if (MinShapeCount > 0 && selectedShapeCount < MinShapeCount)
            {
                reason = MinShapeCount == MaxShapeCount
                    ? string.Format(CultureInfo.InvariantCulture, "该命令需要正好选中 {0} 个对象，当前选中 {1} 个。", MinShapeCount, selectedShapeCount)
                    : string.Format(CultureInfo.InvariantCulture, "该命令至少需要选中 {0} 个对象，当前选中 {1} 个。", MinShapeCount, selectedShapeCount);
                return false;
            }
            if (MaxShapeCount < int.MaxValue && selectedShapeCount > MaxShapeCount)
            {
                reason = string.Format(CultureInfo.InvariantCulture, "该命令最多支持 {0} 个对象，当前选中 {1} 个。", MaxShapeCount, selectedShapeCount);
                return false;
            }
            return true;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("id", Id);
            o.Set("name", Name);
            o.Set("nameEn", NameEn);
            o.Set("category", Category);
            o.Set("executionType", ExecutionType.ToString());
            o.Set("commandId", string.IsNullOrEmpty(IdMso) ? null : IdMso);
            o.Set("availability", Availability.ToString());
            o.Set("contexts", ContextMaskExtensions.ToNames(AllowedContexts));
            o.Set("description", Description);
            o.Set("keywords", Keywords);
            if (MinShapeCount > 0) o.Set("minShapeCount", MinShapeCount);
            if (MaxShapeCount < int.MaxValue) o.Set("maxShapeCount", MaxShapeCount);
            if (SubCommands != null && SubCommands.Count > 0) o.Set("subCommands", SubCommands);
            if (!string.IsNullOrEmpty(VerifiedOnVersion)) o.Set("verifiedOnVersion", VerifiedOnVersion);
            if (!string.IsNullOrEmpty(VerifiedOnDate)) o.Set("verifiedOnDate", VerifiedOnDate);
            if (!string.IsNullOrEmpty(FailureReason)) o.Set("failureReason", FailureReason);
            return o;
        }

        public static CommandDefinition FromJson(JsonObject o)
        {
            if (o == null) return null;
            string id = o.GetString("id", null);
            if (string.IsNullOrWhiteSpace(id)) return null;

            CommandDefinition c = new CommandDefinition(id);
            c.Name = o.GetString("name", id);
            c.NameEn = o.GetString("nameEn", string.Empty);
            c.Category = o.GetString("category", CommandCategories.Custom);
            c.ExecutionType = o.GetEnum("executionType", ExecutionType.Custom);
            c.IdMso = o.GetString("commandId", null);
            if (string.IsNullOrWhiteSpace(c.IdMso)) c.IdMso = null;
            c.Availability = o.GetEnum("availability", Availability.Unverified);
            c.Description = o.GetString("description", string.Empty);
            c.Keywords = o.GetString("keywords", string.Empty);
            c.MinShapeCount = o.GetInt("minShapeCount", 0);
            c.MaxShapeCount = o.GetInt("maxShapeCount", int.MaxValue);
            c.VerifiedOnVersion = o.GetString("verifiedOnVersion", null);
            c.VerifiedOnDate = o.GetString("verifiedOnDate", null);
            c.FailureReason = o.GetString("failureReason", null);

            List<string> contexts = o.GetStringList("contexts");
            c.AllowedContexts = contexts.Count > 0 ? ContextMaskExtensions.Parse(contexts) : ContextMask.Any;

            c.SubCommands = o.GetStringList("subCommands");
            return c;
        }
    }
}
