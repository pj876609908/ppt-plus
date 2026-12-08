using System;
using System.Collections.Generic;
using System.Globalization;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Core.External
{
    /// <summary>
    /// 第三方 QAT 按钮配置（2.0 规划 §4.4）。
    ///
    /// 设计取舍：
    /// - 优先保存 **KeyTip** 而不是按钮位置。QAT 顺序会随用户操作变化，位置不可靠；
    ///   KeyTip 是 Office 命令的稳定标识，QAT 重排后仍然可验证。
    /// - <see cref="ExpectedLabel"/> 只用于「验证绑定是否失效」：QAT 重排后
    ///   KeyTip 可能指向别的按钮，执行前对比标签就能给出明确提示，而不是静默执行错命令。
    /// - QAT 只是兼容性桥接，不能保证所有第三方按钮都能用（规划 §4.4 末段）。
    /// </summary>
    public sealed class QatCommandConfig
    {
        public QatCommandConfig()
        {
            Enabled = true;
            Notes = string.Empty;
            ExpectedLabel = string.Empty;
            SourceAddIn = string.Empty;
        }

        /// <summary>稳定命令 ID，用户在快捷键配置里引用它。</summary>
        public string CommandId { get; set; }
        public string DisplayName { get; set; }

        /// <summary>QAT 按钮的 KeyTip（例如 "Y"、"Y2"）。保存前会被规范化为大写。</summary>
        public string KeyTip { get; set; }

        /// <summary>预期按钮文字，用于检测 QAT 重排导致的绑定失效。</summary>
        public string ExpectedLabel { get; set; }

        /// <summary>按钮来自哪个加载项（用户填写，便于排查）。</summary>
        public string SourceAddIn { get; set; }
        public string Notes { get; set; }
        public bool Enabled { get; set; }

        /// <summary>最近一次验证/测试时间（UTC），用于界面提示。</summary>
        public string LastVerifiedUtc { get; set; }

        /// <summary>最近一次验证结果（true/false + 原因）。</summary>
        public string LastValidationMessage { get; set; }

        /// <summary>规范化 KeyTip：去掉空白、转大写；为空时返回空串。</summary>
        public static string NormalizeKeyTip(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return value.Replace(" ", string.Empty).Trim().ToUpperInvariant();
        }

        /// <summary>KeyTip 只允许字母、数字与少量分隔符（Office KeyTip 的实际形态）。</summary>
        public static bool IsValidKeyTip(string value, out string reason)
        {
            reason = null;
            string keyTip = NormalizeKeyTip(value);
            if (keyTip.Length == 0)
            {
                reason = "KeyTip 不能为空。请把第三方按钮加入 PowerPoint 快速访问工具栏，按 Alt 查看它的字母提示。";
                return false;
            }
            if (keyTip.Length > 6)
            {
                reason = "KeyTip 过长（" + keyTip.Length + " 个字符）。Office KeyTip 通常为 1–3 个字母/数字。";
                return false;
            }
            foreach (char c in keyTip)
            {
                bool ok = (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_';
                if (!ok)
                {
                    reason = "KeyTip 含非法字符 '" + c + "'，只允许字母、数字、'-'、'_'。";
                    return false;
                }
            }
            return true;
        }

        public CommandDefinition ToCommandDefinition()
        {
            CommandDefinition c = new CommandDefinition(CommandId);
            c.Name = string.IsNullOrWhiteSpace(DisplayName) ? ("QAT 按钮 " + NormalizeKeyTip(KeyTip)) : DisplayName;
            c.NameEn = string.Empty;
            c.Category = CommandCategories.ThirdPartyQat;
            c.ExecutionType = ExecutionType.Qat;
            c.Source = CommandSource.ThirdParty;
            c.ProviderId = CommandProviders.Qat;
            c.ExternalId = NormalizeKeyTip(KeyTip);
            c.Availability = Availability.Conditional;   // 用户手动添加并验证后即可绑定
            c.AllowedContexts = ContextMask.Any;
            c.Description = string.IsNullOrWhiteSpace(Notes)
                ? "通过快速访问工具栏（QAT）模拟 KeyTip 执行第三方按钮。QAT 顺序变化后请重新验证。"
                : Notes;
            c.Keywords = "第三方 QAT 按钮 KeyTip " + NormalizeKeyTip(KeyTip) + " " + (SourceAddIn ?? string.Empty);
            c.MinShapeCount = 0;
            c.MaxShapeCount = int.MaxValue;
            c.IsEnabled = Enabled;
            c.VerifiedOnDate = LastVerifiedUtc;
            c.FailureReason = LastValidationMessage;
            return c;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("commandId", CommandId);
            o.Set("displayName", DisplayName);
            o.Set("keyTip", NormalizeKeyTip(KeyTip));
            if (!string.IsNullOrEmpty(ExpectedLabel)) o.Set("expectedLabel", ExpectedLabel);
            if (!string.IsNullOrEmpty(SourceAddIn)) o.Set("sourceAddIn", SourceAddIn);
            if (!string.IsNullOrEmpty(Notes)) o.Set("notes", Notes);
            o.Set("enabled", Enabled);
            if (!string.IsNullOrEmpty(LastVerifiedUtc)) o.Set("lastVerifiedUtc", LastVerifiedUtc);
            if (!string.IsNullOrEmpty(LastValidationMessage)) o.Set("lastValidationMessage", LastValidationMessage);
            return o;
        }

        public static QatCommandConfig FromJson(JsonObject o)
        {
            if (o == null) return null;
            string id = o.GetString("commandId", null);
            if (string.IsNullOrWhiteSpace(id)) return null;
            QatCommandConfig c = new QatCommandConfig();
            c.CommandId = id;
            c.DisplayName = o.GetString("displayName", id);
            c.KeyTip = NormalizeKeyTip(o.GetString("keyTip", string.Empty));
            c.ExpectedLabel = o.GetString("expectedLabel", string.Empty);
            c.SourceAddIn = o.GetString("sourceAddIn", string.Empty);
            c.Notes = o.GetString("notes", string.Empty);
            c.Enabled = o.GetBool("enabled", true);
            c.LastVerifiedUtc = o.GetString("lastVerifiedUtc", null);
            c.LastValidationMessage = o.GetString("lastValidationMessage", null);
            return c;
        }

        public override string ToString()
        {
            return string.Format(CultureInfo.InvariantCulture, "QAT {0} (KeyTip {1})", CommandId, NormalizeKeyTip(KeyTip));
        }
    }

    /// <summary>第三方 COM Automation 调用配置（2.0 规划 §4.5）。</summary>
    public sealed class ComCommandConfig
    {
        public ComCommandConfig()
        {
            Enabled = true;
            ArgumentsJson = string.Empty;
            Notes = string.Empty;
        }

        public string CommandId { get; set; }
        /// <summary>第三方加载项的 ProgID，例如 "MyAddin.Connect"。</summary>
        public string ProgId { get; set; }
        /// <summary>对外公开的方法名。</summary>
        public string MethodName { get; set; }
        /// <summary>方法参数，JSON 数组（例如 ["slide", 1]）。空表示无参数。</summary>
        public string ArgumentsJson { get; set; }
        public string DisplayName { get; set; }
        public string Notes { get; set; }
        public bool Enabled { get; set; }
        public string LastVerifiedUtc { get; set; }
        public string LastValidationMessage { get; set; }

        /// <summary>ExternalId 的稳定形态：ProgId.Method。</summary>
        public string BuildExternalId()
        {
            return (ProgId ?? string.Empty).Trim() + "." + (MethodName ?? string.Empty).Trim();
        }

        public bool Validate(out string reason)
        {
            reason = null;
            if (string.IsNullOrWhiteSpace(ProgId))
            {
                reason = "ProgID 不能为空。";
                return false;
            }
            if (string.IsNullOrWhiteSpace(MethodName))
            {
                reason = "方法名不能为空。";
                return false;
            }
            if (!string.IsNullOrWhiteSpace(ArgumentsJson))
            {
                JsonValue parsed;
                string err;
                if (!JsonParser.TryParse(ArgumentsJson, out parsed, out err))
                {
                    reason = "参数不是合法 JSON：" + err;
                    return false;
                }
                if (!(parsed is JsonArray))
                {
                    reason = "参数必须是 JSON 数组（例如 [\"slide\", 1]）；无参数时留空。";
                    return false;
                }
            }
            return true;
        }

        public CommandDefinition ToCommandDefinition()
        {
            CommandDefinition c = new CommandDefinition(CommandId);
            c.Name = string.IsNullOrWhiteSpace(DisplayName)
                ? ("COM " + (ProgId ?? string.Empty) + "." + (MethodName ?? string.Empty))
                : DisplayName;
            c.NameEn = string.Empty;
            c.Category = CommandCategories.ThirdPartyCom;
            c.ExecutionType = ExecutionType.Com;
            c.Source = CommandSource.ThirdParty;
            c.ProviderId = CommandProviders.Com;
            c.ExternalId = BuildExternalId();
            c.Availability = Availability.Conditional;
            c.AllowedContexts = ContextMask.Any;
            c.Description = string.IsNullOrWhiteSpace(Notes)
                ? "调用第三方加载项公开的 COM Automation Object。插件未公开对象时会明确报告，请改用 QAT 方式。"
                : Notes;
            c.Keywords = "第三方 COM Automation " + (ProgId ?? string.Empty) + " " + (MethodName ?? string.Empty);
            c.IsEnabled = Enabled;
            c.VerifiedOnDate = LastVerifiedUtc;
            c.FailureReason = LastValidationMessage;
            return c;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("commandId", CommandId);
            o.Set("progId", ProgId);
            o.Set("methodName", MethodName);
            if (!string.IsNullOrWhiteSpace(ArgumentsJson)) o.Set("arguments", ArgumentsJson);
            o.Set("displayName", DisplayName);
            if (!string.IsNullOrEmpty(Notes)) o.Set("notes", Notes);
            o.Set("enabled", Enabled);
            if (!string.IsNullOrEmpty(LastVerifiedUtc)) o.Set("lastVerifiedUtc", LastVerifiedUtc);
            if (!string.IsNullOrEmpty(LastValidationMessage)) o.Set("lastValidationMessage", LastValidationMessage);
            return o;
        }

        public static ComCommandConfig FromJson(JsonObject o)
        {
            if (o == null) return null;
            string id = o.GetString("commandId", null);
            if (string.IsNullOrWhiteSpace(id)) return null;
            ComCommandConfig c = new ComCommandConfig();
            c.CommandId = id;
            c.ProgId = o.GetString("progId", string.Empty);
            c.MethodName = o.GetString("methodName", string.Empty);
            c.ArgumentsJson = o.GetString("arguments", string.Empty);
            c.DisplayName = o.GetString("displayName", id);
            c.Notes = o.GetString("notes", string.Empty);
            c.Enabled = o.GetBool("enabled", true);
            c.LastVerifiedUtc = o.GetString("lastVerifiedUtc", null);
            c.LastValidationMessage = o.GetString("lastValidationMessage", null);
            return c;
        }
    }

    /// <summary>用户自定义组合命令（2.0 规划 §1 第 5、6 项）。</summary>
    public sealed class UserCompositeCommandConfig
    {
        public UserCompositeCommandConfig()
        {
            Enabled = true;
            Notes = string.Empty;
            Steps = new List<string>();
        }

        public string CommandId { get; set; }
        public string DisplayName { get; set; }
        public List<string> Steps { get; set; }
        public string Notes { get; set; }
        public bool Enabled { get; set; }

        public CommandDefinition ToCommandDefinition()
        {
            CommandDefinition c = new CommandDefinition(CommandId);
            c.Name = string.IsNullOrWhiteSpace(DisplayName) ? CommandId : DisplayName;
            c.NameEn = string.Empty;
            c.Category = CommandCategories.Custom;
            c.ExecutionType = ExecutionType.Composite;
            c.Source = CommandSource.UserDefined;
            c.ProviderId = CommandProviders.Composite;
            c.Availability = Availability.Verified;
            c.AllowedContexts = ContextMask.Any;
            c.Description = string.IsNullOrWhiteSpace(Notes)
                ? "用户自定义组合命令（按顺序执行）。"
                : Notes;
            c.Keywords = "自定义 组合 宏 " + string.Join(" ", Steps.ToArray());
            c.SubCommands = new List<string>(Steps);
            c.IsEnabled = Enabled;
            return c;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("commandId", CommandId);
            o.Set("displayName", DisplayName);
            JsonArray arr = new JsonArray();
            foreach (string s in Steps) if (!string.IsNullOrWhiteSpace(s)) arr.Add(s.Trim());
            o.Set("steps", arr);
            if (!string.IsNullOrEmpty(Notes)) o.Set("notes", Notes);
            o.Set("enabled", Enabled);
            return o;
        }

        public static UserCompositeCommandConfig FromJson(JsonObject o)
        {
            if (o == null) return null;
            string id = o.GetString("commandId", null);
            if (string.IsNullOrWhiteSpace(id)) return null;
            UserCompositeCommandConfig c = new UserCompositeCommandConfig();
            c.CommandId = id;
            c.DisplayName = o.GetString("displayName", id);
            c.Steps = o.GetStringList("steps");
            c.Notes = o.GetString("notes", string.Empty);
            c.Enabled = o.GetBool("enabled", true);
            return c;
        }
    }

    /// <summary>
    /// 第三方功能区按钮配置（2.0.1 新增）。
    ///
    /// 为什么需要它：第三方 Ribbon 的 <c>onAction</c> 是插件私有回调，Office 没有公开接口
    /// 能按命令 ID 调用它；QAT 方式又要求用户先把按钮加进 QAT 并知道 KeyTip。
    /// UI Automation 可以直接在当前功能区里找到按钮并点击，因此用「选项卡名 + 按钮名」
    /// 定位，就能覆盖绝大多数本机已安装插件的按钮。
    /// </summary>
    public sealed class UiaCommandConfig
    {
        public UiaCommandConfig()
        {
            Enabled = true;
            Notes = string.Empty;
            TabName = string.Empty;
            ButtonName = string.Empty;
            AutomationId = string.Empty;
            AnchorName = string.Empty;
            MenuPath = string.Empty;
            ClickPart = "button";
            Description = string.Empty;
        }

        public string CommandId { get; set; }
        public string DisplayName { get; set; }
        /// <summary>功能区选项卡名称，例如 "iSlide"、"LvyhTools(200523)"。</summary>
        public string TabName { get; set; }
        /// <summary>目标按钮/菜单项的 UIA Name（已去掉 Office 插入的零宽字符）。</summary>
        public string ButtonName { get; set; }
        /// <summary>可选：UIA AutomationId。为空时按 ButtonName 匹配。</summary>
        public string AutomationId { get; set; }
        /// <summary>
        /// 顶层锚点名称：SplitButton 的显示名，或普通菜单/按钮的名称。
        /// 普通按钮为空时等同于 ButtonName。
        /// </summary>
        public string AnchorName { get; set; }
        /// <summary>子菜单路径（用 / 分隔），为空表示顶层按钮。</summary>
        public string MenuPath { get; set; }
        /// <summary>
        /// 点击方式：button（普通按钮）、upper（SplitButton 上半默认动作）、
        /// lower（SplitButton 下半菜单）、menuItem（菜单项）。
        /// </summary>
        public string ClickPart { get; set; }
        /// <summary>功能简介，显示在命令管理器与命令属性中。</summary>
        public string Description { get; set; }
        public string Notes { get; set; }
        public bool Enabled { get; set; }
        public string LastVerifiedUtc { get; set; }
        public string LastValidationMessage { get; set; }

        public bool IsMenuItem
        {
            get { return string.Equals(ClickPart, "menuItem", StringComparison.OrdinalIgnoreCase); }
        }

        /// <summary>去重键：同一选项卡 + 锚点 + 菜单路径/按钮 + 点击方式视为同一条命令。</summary>
        public string BuildKey()
        {
            return (TabName ?? string.Empty).Trim() + "|" +
                   (AnchorName ?? string.Empty).Trim() + "|" +
                   (MenuPath ?? string.Empty).Trim() + "|" +
                   (ButtonName ?? string.Empty).Trim() + "|" +
                   (ClickPart ?? string.Empty).Trim() + "|" +
                   (AutomationId ?? string.Empty).Trim();
        }

        public string BuildExternalId()
        {
            string path = (TabName ?? string.Empty).Trim();
            if (!string.IsNullOrWhiteSpace(AnchorName) &&
                !string.Equals(AnchorName, ButtonName, StringComparison.OrdinalIgnoreCase))
                path += " / " + AnchorName.Trim();
            if (!string.IsNullOrWhiteSpace(MenuPath)) path += " / " + MenuPath.Trim();
            if (!string.IsNullOrWhiteSpace(ButtonName) &&
                !string.Equals(ButtonName, AnchorName, StringComparison.OrdinalIgnoreCase) &&
                !(MenuPath ?? string.Empty).EndsWith(ButtonName, StringComparison.OrdinalIgnoreCase))
                path += " / " + ButtonName.Trim();
            return path;
        }

        public bool Validate(out string reason)
        {
            reason = null;
            if (string.IsNullOrWhiteSpace(TabName))
            {
                reason = "选项卡名称不能为空。";
                return false;
            }
            if (IsMenuItem && string.IsNullOrWhiteSpace(AnchorName))
            {
                reason = "菜单项必须记录所属的顶层按钮（AnchorName）。";
                return false;
            }
            if (string.IsNullOrWhiteSpace(ButtonName) && string.IsNullOrWhiteSpace(AutomationId))
            {
                reason = "按钮名称与 AutomationId 不能同时为空。";
                return false;
            }
            return true;
        }

        public CommandDefinition ToCommandDefinition()
        {
            CommandDefinition c = new CommandDefinition(CommandId);
            c.Name = string.IsNullOrWhiteSpace(DisplayName)
                ? BuildExternalId()
                : DisplayName;
            c.NameEn = string.Empty;
            c.Category = CommandCategories.ThirdPartyUia;
            c.ExecutionType = ExecutionType.Uia;
            c.Source = CommandSource.ThirdParty;
            c.ProviderId = CommandProviders.Uia;
            c.ExternalId = BuildExternalId();
            c.Availability = Availability.Conditional;
            c.AllowedContexts = ContextMask.Any;
            c.Description = !string.IsNullOrWhiteSpace(Description) ? Description
                : (!string.IsNullOrWhiteSpace(Notes) ? Notes
                : "通过 UI Automation 点击功能区「" + TabName + "」选项卡中的「" + BuildExternalId() + "」。");
            c.Keywords = "第三方 功能区 UIA 按钮 " + (TabName ?? string.Empty) + " " +
                         (AnchorName ?? string.Empty) + " " + (MenuPath ?? string.Empty) + " " + (ButtonName ?? string.Empty);
            c.IsEnabled = Enabled;
            c.VerifiedOnDate = LastVerifiedUtc;
            c.FailureReason = LastValidationMessage;
            return c;
        }

        public JsonObject ToJson()
        {
            JsonObject o = new JsonObject();
            o.Set("commandId", CommandId);
            o.Set("displayName", DisplayName);
            o.Set("tabName", TabName);
            o.Set("buttonName", ButtonName);
            if (!string.IsNullOrEmpty(AutomationId)) o.Set("automationId", AutomationId);
            if (!string.IsNullOrEmpty(AnchorName)) o.Set("anchorName", AnchorName);
            if (!string.IsNullOrEmpty(MenuPath)) o.Set("menuPath", MenuPath);
            if (!string.IsNullOrEmpty(ClickPart)) o.Set("clickPart", ClickPart);
            if (!string.IsNullOrEmpty(Description)) o.Set("description", Description);
            if (!string.IsNullOrEmpty(Notes)) o.Set("notes", Notes);
            o.Set("enabled", Enabled);
            if (!string.IsNullOrEmpty(LastVerifiedUtc)) o.Set("lastVerifiedUtc", LastVerifiedUtc);
            if (!string.IsNullOrEmpty(LastValidationMessage)) o.Set("lastValidationMessage", LastValidationMessage);
            return o;
        }

        public static UiaCommandConfig FromJson(JsonObject o)
        {
            if (o == null) return null;
            string id = o.GetString("commandId", null);
            if (string.IsNullOrWhiteSpace(id)) return null;
            UiaCommandConfig c = new UiaCommandConfig();
            c.CommandId = id;
            c.DisplayName = o.GetString("displayName", id);
            c.TabName = o.GetString("tabName", string.Empty);
            c.ButtonName = o.GetString("buttonName", string.Empty);
            c.AutomationId = o.GetString("automationId", string.Empty);
            c.AnchorName = o.GetString("anchorName", string.Empty);
            c.MenuPath = o.GetString("menuPath", string.Empty);
            c.ClickPart = o.GetString("clickPart", "button");
            c.Description = o.GetString("description", string.Empty);
            c.Notes = o.GetString("notes", string.Empty);
            c.Enabled = o.GetBool("enabled", true);
            c.LastVerifiedUtc = o.GetString("lastVerifiedUtc", null);
            c.LastValidationMessage = o.GetString("lastValidationMessage", null);
            return c;
        }
    }
}
