# PPT Shortcut Master 2.0 架构升级方案

**文档版本：** V2.0  
**项目名称：** PPT Shortcut Master  
**升级目标：** PowerPoint 统一命令与快捷键管理平台

---

# 1. 项目升级目标

将现有 PPT Shortcut Master 从单一快捷键管理插件升级为统一命令管理平台。

2.0 需要支持：

1. PowerPoint 原生命令快捷键绑定。
2. PPT Shortcut Master 自有功能快捷键绑定。
3. 第三方插件 Ribbon 按钮快捷键绑定。
4. 第三方插件 COM Automation API 调用。
5. 用户自定义命令。
6. 多命令组合执行。
7. 快捷键冲突检测与覆盖。
8. 用户快捷键配置方案管理。

## 1.1 已确定的产品决策

| 项目 | 决策 |
|---|---|
| 第三方按钮执行方式 | QAT + COM API |
| 按钮发现方式 | 手动添加为主 |
| 产品支持范围 | Office 原生 + 第三方插件 + 自定义命令 |
| 架构升级方式 | 渐进式升级 |
| 兼容要求 | 保留现有命令和快捷键配置 |

# 2. 总体架构

保留现有三个项目：

- PPTShortcutMaster.AddIn
- PPTShortcutMaster.Core
- PPTShortcutMaster.Office

升级为五层逻辑架构：

## 2.1 用户交互层

负责：

- Ribbon 入口
- 命令管理器
- 快捷键编辑器
- 外部按钮管理
- 用户配置方案

## 2.2 快捷键引擎层

负责：

- KeyboardHookService
- ShortcutMatcher
- ShortcutDispatcher
- ConflictManager
- ContextManager
- InputGuard

## 2.3 统一命令中心

负责：

- CommandRegistry
- CommandCatalog
- CommandResolver
- CommandExecutor
- ProviderRegistry

## 2.4 命令执行层

包括：

| Provider | 职责 |
|---|---|
| OfficeCommandProvider | Office 原生命令 |
| InternalCommandProvider | 本插件内部功能 |
| QatCommandProvider | 第三方 QAT 按钮 |
| ComAutomationProvider | 第三方 COM 自动化接口 |

## 2.5 基础设施层

负责：

- UiThreadDispatcher
- ConfigStore
- ConfigMigrator
- DiagnosticLogger
- SyntheticInputGuard

# 3. 核心数据模型

## 3.1 CommandDefinition

统一命令定义。

```csharp
public sealed class CommandDefinition
{
    public string Id { get; set; }
    public string Name { get; set; }
    public string Description { get; set; }

    public CommandSource Source { get; set; }

    public string ProviderId { get; set; }
    public string ExternalId { get; set; }

    public string Category { get; set; }
    public string Icon { get; set; }

    public bool IsEnabled { get; set; }
    public bool RequiresSelection { get; set; }

    public CommandAvailability Availability { get; set; }
}
```

## 3.2 CommandSource

```csharp
public enum CommandSource
{
    BuiltIn,
    Office,
    ThirdParty,
    UserDefined
}
```

## 3.3 ShortcutBinding

快捷键与命令分离，一个命令可以拥有多个快捷键。

```csharp
public sealed class ShortcutBinding
{
    public string Id { get; set; }
    public string CommandId { get; set; }
    public string KeyChord { get; set; }
    public string Context { get; set; }
    public bool Enabled { get; set; }

    public ConflictPolicy ConflictPolicy { get; set; }
}
```

## 3.4 ConflictPolicy

```csharp
public enum ConflictPolicy
{
    PassThrough,
    Replace,
    Contextual
}
```

# 4. Provider 执行体系

## 4.1 统一接口

```csharp
public interface ICommandProvider
{
    string ProviderId { get; }

    string DisplayName { get; }

    bool CanHandle(CommandDefinition command);

    CommandValidationResult Validate(
        CommandDefinition command,
        CommandContext context);

    CommandExecutionResult Execute(
        CommandDefinition command,
        CommandContext context);
}
```

所有 Provider 统一执行规范。

COM 和 PowerPoint 对象模型操作必须通过正确的 UI/STA 线程执行。

## 4.2 OfficeCommandProvider

负责 PowerPoint 原生命令。

主要执行方式：

```csharp
application.CommandBars.ExecuteMso(idMso);
```

支持：

- 组合对象
- 取消组合
- 选择窗格
- 页面设置
- 插入相关命令
- 其他具有有效 idMso 的 Office 命令

## 4.3 InternalCommandProvider

负责 PPT Shortcut Master 自有功能。

包括：

- 对齐
- 分布
- 等宽等高
- 批量处理
- 图形操作
- 组合命令

尽量复用原有 CommandExecutor 中的 Interop、Custom 和 Composite 实现。

## 4.4 QatCommandProvider

负责通过快速访问工具栏执行第三方插件按钮。

执行流程：

1. 用户将第三方插件按钮添加到 QAT。
2. 用户在 PPTSM 中添加外部命令。
3. 输入对应 KeyTip。
4. 验证命令。
5. 测试执行。
6. 保存绑定。
7. 设置自定义快捷键。

QAT 配置：

```csharp
public sealed class QatCommandConfig
{
    public string CommandId { get; set; }
    public string DisplayName { get; set; }
    public string KeyTip { get; set; }
    public string ExpectedLabel { get; set; }
    public string SourceAddIn { get; set; }
    public string Notes { get; set; }
    public bool Enabled { get; set; }
}
```

注意：

- 不建议仅保存按钮位置。
- 优先保存实际 KeyTip。
- QAT 顺序发生变化后必须重新验证。
- 不允许在键盘钩子回调内直接调用 SendInput。
- 需要防止模拟按键重新进入快捷键匹配流程。

QAT 只是第三方插件的兼容性桥接机制，不能保证所有插件按钮都能使用。

## 4.5 ComAutomationProvider

负责调用第三方插件主动公开的 COM Automation Object。

配置模型：

```csharp
public sealed class ComCommandConfig
{
    public string CommandId { get; set; }
    public string ProgId { get; set; }
    public string MethodName { get; set; }
    public string ArgumentsJson { get; set; }
    public string DisplayName { get; set; }
}
```

调用前需要验证：

- 插件是否已加载。
- Automation Object 是否存在。
- 方法是否公开。
- 参数是否匹配。
- COM 调用是否成功。

不猜测第三方插件的私有接口。

# 5. 快捷键覆盖机制

建立独立 ConflictManager。

| 冲突类型 | 处理策略 |
|---|---|
| PPTSM 内部冲突 | 阻止重复绑定 |
| Office 原生冲突 | 允许用户确认覆盖 |
| 第三方插件冲突 | 尽可能检测并提示 |
| Windows 系统快捷键 | 默认警告或禁止 |

支持两种运行模式：

### 安全模式

只处理 PowerPoint 内部键盘消息。

### 增强模式

可选使用全局低级键盘钩子处理更多输入场景。

注意：WH_GETMESSAGE 无法保证拦截其他进程提前处理的全局快捷键。

# 6. 输入防递归机制

新增：

- QatInputSimulator
- SyntheticInputGuard
- QatExecutionState
- QatExecutionTimeout

执行流程：

1. 快捷键命中。
2. Dispatcher 创建命令执行任务。
3. 通过 UI 线程调度 QAT 操作。
4. InputGuard 进入模拟输入保护状态。
5. SendInput 发送 KeyTip 输入。
6. 识别并放行模拟输入。
7. QAT 操作结束。
8. 清除保护状态。

必须防止递归触发、输入状态残留和焦点变化。

# 7. 项目文件结构

## 7.1 PPTShortcutMaster.Core

```text
Commands/
    CommandDefinition.cs
    CommandRegistry.cs
    CommandCatalog.cs
    CommandResolver.cs
    CommandContext.cs
    CommandExecutionResult.cs

Providers/
    ICommandProvider.cs
    ProviderRegistry.cs
    ProviderResult.cs

Shortcuts/
    ShortcutBinding.cs
    ShortcutMatcher.cs
    KeyChord.cs
    ConflictDetector.cs
    ConflictPolicy.cs

External/
    ExternalCommandDefinition.cs
    QatCommandConfig.cs
    ComCommandConfig.cs

Configuration/
    ConfigStore.cs
    ConfigMigrator.cs
    ProfileManager.cs
    ConfigValidator.cs
```

## 7.2 PPTShortcutMaster.Office

```text
Execution/
    CommandExecutor.cs
    OfficeCommandProvider.cs
    InternalCommandProvider.cs
    QatCommandProvider.cs
    ComAutomationProvider.cs

External/
    QatInputSimulator.cs
    QatBindingValidator.cs
    ComAddInDiscovery.cs
    ComAutomationInvoker.cs

Context/
    ContextTracker.cs
    ContextProbe.cs
    ContextSnapshot.cs

Threading/
    UiThreadDispatcher.cs
    SyntheticInputGuard.cs
```

## 7.3 PPTShortcutMaster.AddIn

```text
Bootstrap.cs
Connect.cs
ShortcutDispatcher.cs
KeyboardHookService.cs

UI/
    CommandManagerForm.cs
    ExternalCommandForm.cs
    ShortcutEditorForm.cs
    QatBindingForm.cs

Ribbon/
    RibbonController.cs
    RibbonCallbacks.cs

Diagnostics/
    CommandDiagnostics.cs
    ShortcutDiagnostics.cs
```

以上是建议的逻辑结构，实际改造时优先复用现有类，不要求机械地新增所有文件。

# 8. 配置文件升级

建议配置目录：

```text
%AppData%\PPTShortcutMaster\
    config\
        settings.json
        commands.json
        shortcuts.json
        external-commands.json
        profiles.json

    logs\
        app.log

    backups\
        ...
```

配置文件加入版本号：

```json
{
  "schemaVersion": 2,
  "commands": [],
  "bindings": []
}
```

必须实现：

- 旧版配置自动迁移。
- 自动备份。
- 迁移失败回滚。
- 稳定命令 ID。
- 配置校验。

不能直接覆盖用户旧配置。

# 9. 外部命令管理器

新增统一管理界面。

支持四种命令来源：

1. PowerPoint 原生命令。
2. 第三方 QAT 按钮。
3. 第三方 COM 插件。
4. 用户自定义命令。

添加命令流程：

1. 选择命令来源。
2. 填写执行信息。
3. 验证命令。
4. 测试执行。
5. 录入快捷键。
6. 检测冲突。
7. 保存到统一命令库。

管理器应支持：

- 搜索。
- 分类。
- 收藏。
- 编辑。
- 禁用。
- 删除。
- 测试。
- 快捷键录入。

# 10. 开发计划

## 阶段一：统一命令模型

- 升级 CommandDefinition。
- 升级 CommandRegistry。
- 新增 ICommandProvider。
- 新增 ProviderRegistry。
- 保留原 ShortcutMatcher。

验收：原有快捷键正常运行。

## 阶段二：执行器改造

- OfficeCommandProvider。
- InternalCommandProvider。
- 迁移现有 Mso、Interop、Custom 逻辑。
- 保留 Composite。

验收：旧命令执行结果不变。

## 阶段三：QAT 适配

- QatCommandConfig。
- QatInputSimulator。
- SyntheticInputGuard。
- QatBindingValidator。
- QAT 手动绑定界面。

验收：成功给第三方 QAT 按钮绑定自定义快捷键。

## 阶段四：第三方 COM

- ComAddInDiscovery。
- ComAutomationInvoker。
- ComAutomationProvider。
- COM 异常隔离。

验收：成功调用提供公开 Automation Object 的第三方插件。

## 阶段五：命令管理器

- 命令搜索。
- 命令分类。
- 外部命令添加。
- 快捷键录入。
- 冲突检测。
- 测试执行。

验收：普通用户能够独立完成命令添加和绑定。

## 阶段六：配置与发布

- 旧配置迁移。
- 多配置方案。
- 自动备份。
- 跨电脑安装测试。
- Office 版本兼容测试。

验收：升级后不丢失原有配置。

# 11. 测试矩阵

| 测试项目 | 预期结果 |
|---|---|
| PowerPoint 原生命令 | 正常执行 |
| PPTSM 内部命令 | 正常执行 |
| 第三方 QAT 按钮 | 正常调用 |
| QAT 顺序变化 | 识别绑定失效 |
| 第三方插件未加载 | 明确报告 |
| COM API 不存在 | 提示并支持 QAT |
| 快捷键冲突 | 正确提示 |
| 文本编辑状态 | 不误触发 |
| 对话框状态 | 不误触发 |
| 连续快速按键 | 不重复执行 |
| 模拟按键回流 | 不递归 |
| PowerPoint 重启 | 配置恢复 |
| Office 更新 | 重新验证命令 |
| 安装包部署 | 无需开发环境 |

建议建立独立的模拟第三方插件项目，包含 Ribbon 按钮、QAT 按钮和公开 COM Automation Object。

# 12. 版本规划

## 2.0 核心版本

- 统一命令模型。
- Provider 执行架构。
- Office 原生命令。
- 内部命令。
- QAT 第三方按钮。
- 输入防递归。
- 快捷键冲突管理。

## 2.1 扩展版本

- 第三方 COM 自动化。
- 外部命令管理器。
- 用户快捷键方案。
- 命令收藏和分类。
- 配置导入导出。

## 3.0 生态版本

- 第三方插件适配器。
- 用户工作流。
- 多命令宏。
- 条件执行。
- 插件扩展接口。

# 13. 核心工程原则

1. 快捷键引擎不直接依赖第三方插件。
2. 命令执行统一通过 Provider。
3. COM 操作必须遵守 Office UI/STA 线程要求。
4. QAT 模拟输入必须有防重入机制。
5. 不猜测第三方插件私有接口。
6. 保留旧版命令 ID 和快捷键配置。
7. 所有配置迁移必须支持备份和回滚。
8. 每个开发阶段都必须通过原有功能回归测试。

# 14. 最终产品定位

PPT Shortcut Master 不再只是 PowerPoint 快捷键管理工具，而是：

**PowerPoint 全生态命令统一管理平台。**

让用户能够把 PowerPoint 原生命令、第三方插件按钮和自定义功能统一纳入快捷键体系。

核心竞争力：

- 统一管理。
- 自由绑定。
- 第三方扩展。
- 命令组合。
- 高效操作。
- 可持续扩展。

最终目标：新增一种命令来源时，只需要开发新的 Provider，而不需要重写快捷键引擎。
