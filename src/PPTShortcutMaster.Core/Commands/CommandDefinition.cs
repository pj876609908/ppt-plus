using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Core.Commands
{
    /// <summary>命令执行方式（规划 §2.3，2.0 起扩展为 Provider 体系）。</summary>
    public enum ExecutionType
    {
        /// <summary>通过 CommandBars.ExecuteMso 调用 PowerPoint 内置 Ribbon 命令。</summary>
        Mso = 0,
        /// <summary>通过 PowerPoint 对象模型（COM）实现，用于精细排版。</summary>
        Interop = 1,
        /// <summary>插件自身实现的独有功能。</summary>
        Custom = 2,
        /// <summary>多个命令串联执行。</summary>
        Composite = 3,
        /// <summary>第三方插件按钮：通过快速访问工具栏（QAT）模拟 KeyTip 执行。</summary>
        Qat = 4,
        /// <summary>第三方插件公开的 COM Automation Object。</summary>
        Com = 5,
        /// <summary>第三方功能区按钮：通过 UI Automation 按“选项卡 + 按钮名”点击。</summary>
        Uia = 6
    }

    /// <summary>
    /// 命令来源（2.0 规划 §3.2）。快捷键引擎只认命令 ID，不关心来源；
    /// 真正执行由对应 Provider 完成，因此新增来源只需要新增 Provider。
    /// </summary>
    public enum CommandSource
    {
        /// <summary>插件内置功能（排版、分布、等宽等）。</summary>
        BuiltIn = 0,
        /// <summary>PowerPoint 原生命令（idMso）。</summary>
        Office = 1,
        /// <summary>第三方插件提供的命令（QAT 按钮或 COM Automation）。</summary>
        ThirdParty = 2,
        /// <summary>用户自定义命令（含组合命令）。</summary>
        UserDefined = 3
    }

    /// <summary>
    /// Provider 的稳定标识。Core 不引用 Office 程序集，因此这里只定义字符串常量；
    /// 具体的 Provider 实现在 PPTShortcutMaster.Office 中。
    /// </summary>
    public static class CommandProviders
    {
        public const string Office = "office";
        public const string Internal = "internal";
        public const string Qat = "qat";
        public const string Com = "com";
        /// <summary>功能区按钮（UI Automation）。用于没有公开 COM 对象、按钮也不在 QAT 的第三方插件。</summary>
        public const string Uia = "uia";
        /// <summary>组合命令的 Provider。必须与 Internal 分开：否则注册时后注册的
        /// Composite Provider 会覆盖 Internal Provider，导致普通内置命令找不到执行器。</summary>
        public const string Composite = "composite";

        public static string GetDisplayName(string providerId)
        {
            switch ((providerId ?? string.Empty).ToLowerInvariant())
            {
                case Office: return "PowerPoint 原生命令";
                case Internal: return "插件内置功能";
                case Qat: return "第三方 QAT 按钮";
                case Com: return "第三方 COM 自动化";
                case Uia: return "第三方功能区按钮";
                case Composite: return "组合命令";
                default: return string.IsNullOrEmpty(providerId) ? "未指定" : providerId;
            }
        }

        /// <summary>按执行方式推导默认 Provider。用旧配置（没有 providerId 字段）时靠这条兼容。</summary>
        public static string FromExecutionType(ExecutionType type)
        {
            switch (type)
            {
                case ExecutionType.Mso: return Office;
                case ExecutionType.Qat: return Qat;
                case ExecutionType.Com: return Com;
                case ExecutionType.Uia: return Uia;
                case ExecutionType.Composite: return Composite;
                default: return Internal;
            }
        }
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
        /// <summary>第三方 QAT 按钮。</summary>
        public const string ThirdPartyQat = "ThirdPartyQat";
        /// <summary>第三方 COM 自动化。</summary>
        public const string ThirdPartyCom = "ThirdPartyCom";
        /// <summary>第三方功能区按钮（UIA）。</summary>
        public const string ThirdPartyUia = "ThirdPartyUia";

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
            new KeyValuePair<string, string>(ThirdPartyQat, "第三方 QAT 按钮"),
            new KeyValuePair<string, string>(ThirdPartyCom, "第三方 COM 自动化"),
            new KeyValuePair<string, string>(ThirdPartyUia, "第三方功能区按钮（UIA）"),
            new KeyValuePair<string, string>(Custom, "自定义命令")
        };

        public static string GetDisplayName(string categoryId)
        {
            foreach (KeyValuePair<string, string> kv in DisplayNames)
                if (string.Equals(kv.Key, categoryId, StringComparison.OrdinalIgnoreCase)) return kv.Value;
            return string.IsNullOrEmpty(categoryId) ? "未分类" : categoryId;
        }

        /// <summary>按命令来源给出默认分类，供外部命令管理器使用。</summary>
        public static string ForSource(CommandSource source, ExecutionType type)
        {
            if (source == CommandSource.ThirdParty)
            {
                if (type == ExecutionType.Com) return ThirdPartyCom;
                if (type == ExecutionType.Uia) return ThirdPartyUia;
                return ThirdPartyQat;
            }
            if (source == CommandSource.UserDefined) return Custom;
            if (source == CommandSource.Office) return Custom;
            return Custom;
        }
    }

    /// <summary>
    /// 一条可绑定命令的元数据。对应 commands.json / external-commands.json 中的一条记录。
    ///
    /// 2.0 变化（规划 §3.1、§4）：在原 ExecutionType 之上增加 Source / ProviderId /
    /// ExternalId / IsEnabled / RequiresSelection，使「命令」与「谁来执行」解耦。
    /// 旧配置没有这些字段时按 ExecutionType 推导，保证升级后原有命令与快捷键不变。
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
            Source = CommandSource.BuiltIn;
            IdMso = null;
            ExternalId = null;
            Icon = null;
            ProviderId = null;
            IsEnabled = true;
            IsFavorite = false;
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

        /// <summary>命令来源（规划 §3.2）。</summary>
        public CommandSource Source { get; set; }

        /// <summary>
        /// 负责执行的 Provider 标识（<see cref="CommandProviders"/>）。
        /// 为空时按 <see cref="ExecutionType"/> 推导，兼容 1.x 配置。
        /// </summary>
        public string ProviderId { get; set; }

        /// <summary>
        /// 第三方侧的稳定标识：Office 命令为 idMso；QAT 为 KeyTip；COM 为 ProgId.Method。
        /// 与 <see cref="Id"/> 分离，QAT 顺序变化或插件升级时可以重新验证而不改用户绑定。
        /// </summary>
        public string ExternalId { get; set; }

        /// <summary>功能区图标（imageMso 名称）。为空时界面用默认图标。</summary>
        public string Icon { get; set; }

        /// <summary>用户是否启用该命令。禁用的命令保留绑定，但执行时会被放行并给出原因。</summary>
        public bool IsEnabled { get; set; }

        /// <summary>用户是否收藏该命令（命令管理器里可快速筛选）。</summary>
        public bool IsFavorite { get; set; }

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

        /// <summary>是否需要先选中对象（规划 §3.1 的 RequiresSelection）。</summary>
        public bool RequiresSelection
        {
            get { return MinShapeCount > 0 || (AllowedContexts & ContextMask.ShapeSelected) == ContextMask.ShapeSelected; }
        }

        /// <summary>ExecutionType == Composite 时按顺序执行的子命令 ID。</summary>
        public List<string> SubCommands { get; set; }

        /// <summary>验证信息：Office 版本与验证日期，由命令扫描工具写入。</summary>
        public string VerifiedOnVersion { get; set; }
        public string VerifiedOnDate { get; set; }
        /// <summary>验证失败原因，Availability == Unsupported 时填写。</summary>
        public string FailureReason { get; set; }

        /// <summary>实际使用的 Provider 标识。旧配置没有该字段时按执行方式推导。</summary>
        public string EffectiveProviderId
        {
            get
            {
                return string.IsNullOrWhiteSpace(ProviderId)
                    ? CommandProviders.FromExecutionType(ExecutionType)
                    : ProviderId;
            }
        }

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

        /// <summary>生成一份仅用于运行时覆盖的浅拷贝（合并用户覆盖层时使用）。</summary>
        public CommandDefinition Clone()
        {
            CommandDefinition c = (CommandDefinition)MemberwiseClone();
            c.SubCommands = SubCommands != null ? new List<string>(SubCommands) : new List<string>();
            return c;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("id", Id);
            o.Set("name", Name);
            o.Set("nameEn", NameEn);
            o.Set("category", Category);
            o.Set("executionType", ExecutionType.ToString());
            o.Set("source", Source.ToString());
            o.Set("providerId", EffectiveProviderId);
            if (!string.IsNullOrEmpty(ExternalId)) o.Set("externalId", ExternalId);
            if (!string.IsNullOrEmpty(Icon)) o.Set("icon", Icon);
            o.Set("isEnabled", IsEnabled);
            if (IsFavorite) o.Set("favorite", true);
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
            c.Source = o.GetEnum("source", InferSource(c.ExecutionType));
            c.ProviderId = o.GetString("providerId", null);
            if (string.IsNullOrWhiteSpace(c.ProviderId)) c.ProviderId = null;
            c.ExternalId = o.GetString("externalId", null);
            c.Icon = o.GetString("icon", null);
            c.IsEnabled = o.GetBool("isEnabled", true);
            c.IsFavorite = o.GetBool("favorite", false) || o.GetBool("isFavorite", false);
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

        private static CommandSource InferSource(ExecutionType type)
        {
            if (type == ExecutionType.Mso) return CommandSource.Office;
            if (type == ExecutionType.Qat || type == ExecutionType.Com || type == ExecutionType.Uia)
                return CommandSource.ThirdParty;
            return CommandSource.BuiltIn;
        }
    }
}
