# PPT SHORTCUT MASTER
## 产品规划、技术架构与开发规格书

**Windows 桌面版 PowerPoint 自定义快捷键与排版增强插件**  
**版本**：V1.0 | **目标平台**：Microsoft 365 / Office 2024 | **文档状态**：开发规划与技术验证规格

---

### 文档说明

本文档根据已确定的产品方向整理，作为 **PPT Shortcut Master** 第一版的产品需求、技术设计、开发计划和技术验证依据。

> **项目核心目标**：让用户能够自由地将键盘组合映射到 PowerPoint 原生命令及插件自定义排版命令，减少对功能区按钮和 `Alt` 数字快捷访问键的依赖。

| 决策项 | 最终选择 |
| :--- | :--- |
| **PowerPoint 版本** | Microsoft 365 / Office 2024 桌面版 |
| **命令范围** | PowerPoint 原生命令尽可能完整覆盖 |
| **监听范围** | 仅 PowerPoint 前台时处理自定义快捷键 |
| **第一版功能** | 快捷键映射 + 基础排版增强 |
| **目标系统** | Windows 10 / Windows 11 |
| **产品形态** | PowerPoint VSTO / COM 加载项 |

---

### 目录

1. [项目定位与产品目标](#1-项目定位与产品目标)
2. [技术选型与关键可行性](#2-技术选型与关键可行性)
3. [总体技术架构](#3-总体技术架构)
4. [产品功能需求规格（PRD）](#4-产品功能需求规格prd)
5. [原生命令库设计](#5-原生命令库设计)
6. [基础排版增强模块](#6-基础排版增强模块)
7. [快捷键引擎与输入安全](#7-快捷键引擎与输入安全)
8. [配置系统与数据结构](#8-配置系统与数据结构)
9. [第一阶段 PoC 技术验证](#9-第一阶段-poc-技术验证)
10. [正式 VSTO 项目结构](#10-正式-vsto-项目结构)
11. [开发阶段与工期](#11-开发阶段与工期)
12. [测试与验收标准](#12-测试与验收标准)
13. [技术风险与应对](#13-技术风险与应对)
14. [后续产品路线](#14-后续产品路线)
15. [最终实施建议](#15-最终实施建议)
- [附录 A：第一阶段 PoC 使用说明](#附录-a第一阶段-poc-源码包)
- [附录 B：官方技术资料](#附录-b官方技术资料)

---

### 1. 项目定位与产品目标

#### 1.1 产品定义
PPT Shortcut Master 是面向 PowerPoint 桌面端专业用户的快捷键重映射与排版效率增强插件。它不仅为插件自身功能分配快捷键，还要尽可能将用户自定义组合键绑定到 PowerPoint 内置 Ribbon 命令，并提供原生功能不便实现的排版增强操作。

#### 1.2 目标用户
* PPT 商务演示设计人员
* 平面设计师、视觉设计师
* 经常制作汇报材料、宣传方案、展览展示方案的用户
* 需要频繁处理文本、形状、图片和多对象排版的 PowerPoint 重度用户

#### 1.3 产品原则
* 快捷键由用户定义，不局限于开发者预设组合。
* 原生命令与插件自定义命令使用统一的映射入口。
* 配置本地保存，支持多套方案、导入和导出。
* 仅在 PowerPoint 前台处理已配置的快捷键。
* 优先保障正常输入、原生操作和 PowerPoint 稳定性。
* 快捷键引擎与命令执行、排版引擎分离，便于长期扩展。

---

### 2. 技术选型与关键可行性

#### 2.1 推荐技术栈

| 模块 | 技术选择 | 说明 |
| :--- | :--- | :--- |
| **插件框架** | VSTO / COM Add-in | Windows 桌面版 Office 加载项 |
| **开发语言** | C# | 适合 Office COM 自动化和 Windows API |
| **运行环境** | .NET Framework 4.8 | 与传统 VSTO 技术栈匹配 |
| **用户界面** | WPF | 快捷键管理、命令库和设置界面 |
| **PowerPoint 通信** | Office Interop / COM | 访问 PowerPoint 对象模型 |
| **原生命令执行** | `CommandBars.ExecuteMso` | 执行内置 Ribbon 控件命令 |
| **键盘监听** | `WH_KEYBOARD_LL` | 识别用户自定义键盘组合 |
| **配置存储** | JSON | 本地配置、命令库和预设方案 |
| **安装部署** | MSI / WiX | 安装、注册和卸载 |
| **开发工具** | Visual Studio 2022 | 建议安装 .NET Framework 4.8 Developer Pack |

#### 2.2 技术边界与关键事实
* Windows 低级键盘钩子属于系统级机制，并非 PowerPoint 专属钩子。产品通过判断当前前台窗口所属进程是否为 `POWERPNT`，决定是否处理自定义快捷键。切换到其他软件时，未匹配按键必须正常传递。
* `ExecuteMso` 可执行有效的内置 Ribbon 控件，但并非 PowerPoint 所有内部功能都有公开、稳定的 `idMso`。某些命令还依赖当前选择对象、编辑状态或功能可用性。因此命令库必须经过实际版本验证，不能仅凭命令名称推断可执行性。

> **技术选型结论**：采用 **VSTO/COM Add-in + Windows 键盘钩子 + PowerPoint Interop**。`ExecuteMso` 用于原生命令；COM 对象模型用于排版增强和 `ExecuteMso` 无法覆盖的功能。

#### 2.3 两类命令执行方式

| 执行方式 | 适用场景 | 优点与限制 |
| :--- | :--- | :--- |
| **ExecuteMso** | PowerPoint 内置 Ribbon 命令 | 尽量复用 Office 原生行为；依赖有效 `idMso` 和命令上下文 |
| **PowerPoint Interop** | 对象选择、形状位置、尺寸、对齐和分布 | 可实现精细排版；必须在正确的 Office COM 线程执行 |
| **Custom** | 插件自身独有功能 | 可自由实现，但需要自行维护行为和测试 |
| **Composite** | 多个命令串联 | 用于一键完成多步排版工作流 |

---

### 3. 总体技术架构

#### 3.1 架构分层

| 层级 | 模块 | 职责 |
| :--- | :--- | :--- |
| **用户界面层** | Ribbon、WPF 设置窗口 | 快捷键管理、命令搜索、预设和设置 |
| **快捷键层** | `KeyboardHookService`、`ShortcutParser`、`ShortcutMatcher` | 监听、解析、匹配、拦截和冲突检测 |
| **上下文层** | `PowerPointContext` | 判断前台窗口、选择状态、文本编辑和放映状态 |
| **命令层** | `CommandRegistry`、`CommandExecutor` | 注册、查询、校验和执行命令 |
| **执行适配层** | `MsoCommandExecutor`、`InteropCommandExecutor` | 分别处理 `ExecuteMso` 与 COM 操作 |
| **排版层** | Layout Commands | 对齐、分布、页面居中、等宽等高 |
| **配置层** | `ConfigManager`、`ProfileManager`、`BackupService` | JSON 配置、方案管理和备份 |
| **基础设施层** | `LogService`、`LifecycleManager` | 日志、异常处理、启动和退出清理 |

#### 3.2 线程与执行模型

```text
Windows 键盘事件
       |
       v
Keyboard Hook 专用消息线程
  - 识别按键
  - 检查 PowerPoint 前台状态
  - 匹配快捷键
  - 不执行 COM
       |
       v
命令消息队列
       |
       v
PowerPoint UI / STA 线程
  - 校验当前上下文
  - 调用 ExecuteMso 或 Interop
       |
       v
PowerPoint 执行命令
```

键盘钩子回调必须尽可能短，不应在回调中调用 PowerPoint COM、读取复杂状态或执行耗时逻辑。COM 命令应通过消息队列或 UI Dispatcher 调度到 PowerPoint 所属的 STA 线程。

#### 3.3 核心模块职责

| 模块 | 主要职责 |
| :--- | :--- |
| `KeyboardHookService` | 安装、维护和释放 Windows 键盘钩子 |
| `ShortcutParser` | 解析 `Ctrl`、`Alt`、`Shift`、`Win` 和按键码 |
| `ShortcutMatcher` | 将按键组合匹配到命令 ID |
| `ConflictDetector` | 检查内部重复、系统保留和已知冲突 |
| `CommandRegistry` | 维护命令元数据和注册表 |
| `CommandExecutor` | 统一执行入口和异常处理 |
| `PowerPointContext` | 维护当前 PowerPoint 操作上下文缓存 |
| `ConfigManager` | 加载、保存、迁移和备份 JSON |
| `ProfileManager` | 管理多套快捷键配置 |
| `LogService` | 记录命令执行、异常和诊断信息 |

---

### 4. 产品功能需求规格（PRD）

#### 4.1 用户能力
* 新增、修改、删除快捷键映射。
* 将快捷键绑定到原生命令或插件自定义命令。
* 按中文名称、英文命令 ID 和分类搜索命令。
* 启用、禁用单条快捷键或整体暂停监听。
* 创建、复制、切换和删除快捷键方案。
* 导入、导出 JSON 配置。
* 恢复默认配置并自动备份旧配置。

#### 4.2 功能需求清单

| 编号 | 功能 | 需求说明 | 优先级 |
| :--- | :--- | :--- | :--- |
| **FR-001** | 键盘监听 | 识别 `Ctrl`、`Alt`、`Shift`、`Win` 和普通按键 | P0 |
| **FR-002** | 快捷键拦截 | 命中映射时按策略阻止原按键继续传递 | P0 |
| **FR-003** | 前台判断 | 仅在 PowerPoint 前台处理 | P0 |
| **FR-004** | 快捷键绑定 | 允许用户配置支持范围内的组合键 | P0 |
| **FR-005** | 命令执行 | 支持 `ExecuteMso` 与 COM 命令 | P0 |
| **FR-006** | 快捷键编辑 | 新增、修改、删除和启停 | P0 |
| **FR-007** | 冲突检测 | 检测插件内部重复映射 | P0 |
| **FR-008** | 配置保存 | 自动保存并在重启后加载 | P0 |
| **FR-009** | 命令搜索 | 按名称、分类和 ID 搜索 | P1 |
| **FR-010** | 命令分类 | 按功能组织命令库 | P1 |
| **FR-011** | 多套方案 | 创建、切换和复制方案 | P1 |
| **FR-012** | 导入导出 | JSON 格式导入和导出 | P1 |
| **FR-013** | 排版增强 | 提供基础对象排版操作 | P1 |
| **FR-014** | 监听暂停 | 支持暂停和恢复 | P1 |
| **FR-015** | 运行日志 | 记录执行结果和错误 | P1 |
| **FR-016** | 配置备份 | 修改前备份和异常恢复 | P1 |

#### 4.3 主界面布局

| 区域 | 内容 |
| :--- | :--- |
| **左侧分类导航** | 全部命令、对齐与分布、对象管理、文本排版、图片处理、形状操作、幻灯片管理、自定义命令 |
| **中间映射列表** | 快捷键、命令名称、分类、状态、冲突提示 |
| **右侧属性面板** | 命令描述、命令类型、命令 ID、快捷键录入、启用状态和冲突详情 |
| **顶部工具区** | 新增映射、搜索、导入、导出、方案切换、暂停监听 |

#### 4.4 快捷键录入交互
1. 用户点击快捷键录入区域后，进入捕获状态。
2. 系统识别修饰键与主按键，显示标准化组合，例如 `Ctrl+Shift+L`。
3. 检查插件内部重复映射及已知系统保留组合。
4. 提示 PowerPoint 原生快捷键或第三方软件可能存在的冲突。
5. 用户确认后保存，配置即时生效。
6. 第一版仅支持单次组合键，不支持 `Ctrl+K` 后再按 `L` 这类多段式快捷键。

#### 4.5 冲突检测策略

| 冲突类型 | 处理策略 |
| :--- | :--- |
| **插件内部重复** | 默认禁止保存 |
| **PowerPoint 原生快捷键** | 显示风险提示，允许用户按策略确认覆盖 |
| **Windows 系统保留组合** | 默认禁止或要求高级确认 |
| **第三方软件快捷键** | 提示无法保证完整检测，由用户确认 |
| **未知冲突** | 标记为未验证，不宣称绝对无冲突 |

---

### 5. 原生命令库设计

#### 5.1 命令分类

| 分类 ID | 中文分类 | 命令范围 |
| :--- | :--- | :--- |
| `Alignment` | 对齐与分布 | 左右上下对齐、水平/垂直居中、横向/纵向分布 |
| `Arrange` | 对象层级 | 置顶、置底、前移、后移、选择窗格 |
| `Group` | 组合管理 | 组合、取消组合、重新组合 |
| `Shape` | 形状操作 | 填充、轮廓、效果、形状格式 |
| `Text` | 文本排版 | 字体、字号、粗体、段落、行距 |
| `Picture` | 图片处理 | 裁剪、替换、图片格式 |
| `Insert` | 插入操作 | 形状、图片、文本框、表格 |
| `Slide` | 幻灯片 | 新建、复制、删除、版式 |
| `View` | 视图管理 | 普通视图、母版、缩放 |
| `Review` | 审阅 | 批注、拼写检查等 |

#### 5.2 命令状态分级

| 状态 | 含义 | 是否默认允许绑定 |
| :--- | :--- | :--- |
| **Verified / 已验证** | 在目标 Office 版本中实际执行成功 | 是 |
| **Conditional / 条件可用** | 仅在特定选择或编辑上下文中可执行 | 提示条件后允许 |
| **Unverified / 未验证** | 仅收录，尚未完成执行验证 | 否 |
| **Unsupported / 不支持** | 无法通过已知公开接口稳定执行 | 否 |

#### 5.3 命令扫描与验证工具
1. 收集可获得的 Office Ribbon 控件 `idMso` 信息。
2. 按 PowerPoint 功能区和功能分类整理候选命令。
3. 建立中文名称、英文名称和命令 ID 的映射。
4. 在目标 Office 版本中逐条验证命令有效性。
5. 记录命令所需的选择状态和执行上下文。
6. 记录失败原因、Office 版本和验证日期。
7. 导出正式插件可读取的 `commands.json`。

> **覆盖率目标**：第一版建议建立 **300+ 个候选命令记录**，目标是收集、分类和验证有实际价值的候选命令；首批正式发布至少 **100 个已验证命令**。该数量是产品建设目标，不代表 PowerPoint 全部内部命令总数。

---

### 6. 基础排版增强模块

第一版建议实现以下 12 个基础排版命令。原生 `ShapeRange` API 能稳定实现的功能优先使用 Interop；页面定位、等宽等高等功能通过对象模型计算实现。

| 编号 | 命令 | 功能定义 | 实现建议 |
| :--- | :--- | :--- | :--- |
| **A01** | 左对齐 | 多个对象左边缘对齐 | `ShapeRange.Align` |
| **A02** | 右对齐 | 多个对象右边缘对齐 | `ShapeRange.Align` |
| **A03** | 顶端对齐 | 多个对象顶部对齐 | `ShapeRange.Align` |
| **A04** | 底端对齐 | 多个对象底部对齐 | `ShapeRange.Align` |
| **A05** | 水平居中 | 多个对象水平中心对齐 | `ShapeRange.Align` |
| **A06** | 垂直居中 | 多个对象垂直中心对齐 | `ShapeRange.Align` |
| **A07** | 横向分布 | 多个对象水平等间距 | `ShapeRange.Distribute` |
| **A08** | 纵向分布 | 多个对象垂直等间距 | `ShapeRange.Distribute` |
| **A09** | 页面水平居中 | 对象中心对齐幻灯片水平中心 | COM 几何计算 |
| **A10** | 页面垂直居中 | 对象中心对齐幻灯片垂直中心 | COM 几何计算 |
| **A11** | 等宽 | 统一选中对象宽度 | COM 尺寸计算 |
| **A12** | 等高 | 统一选中对象高度 | COM 尺寸计算 |

#### 6.1 排版行为规则
* 页面居中不得改变对象原有宽高。
* 等宽、等高默认以参考对象尺寸作为统一目标。
* 等宽、等高默认只修改尺寸，不改变对象位置。
* 参考对象策略应可配置；若无法可靠识别最后选中对象，第一版默认使用确定性规则，例如 `ShapeRange` 中首个对象，并在界面明确说明。
* 对象数量、选择类型和当前幻灯片状态必须经过校验。

---

### 7. 快捷键引擎与输入安全

#### 7.1 监听原则
* 仅在 PowerPoint 前台窗口属于 `POWERPNT` 进程时考虑处理映射。
* 其他应用中的按键必须正常传递。
* 钩子回调只做轻量级按键识别、状态读取和匹配。
* COM 命令不得在钩子回调线程执行。
* 命中并拦截按键时，需要正确处理对应 `key-up`，避免键盘状态异常。
* 忽略或谨慎处理注入事件，避免插件自身输入造成递归触发。
* PowerPoint 退出、插件关闭或异常时必须释放 Hook。

#### 7.2 上下文保护

| 上下文 | 默认策略 |
| :--- | :--- |
| **未选中对象** | 按命令定义决定是否可执行 |
| **选中单个对象** | 允许符合条件的对象命令 |
| **选中多个对象** | 允许对齐、分布、组合等命令 |
| **正在编辑文本** | 默认不拦截对象排版快捷键；避免破坏输入 |
| **幻灯片放映** | 默认禁用排版命令 |
| **模态对话框** | 默认放行按键，不执行自定义命令 |
| **选择窗格操作** | 根据具体命令判断 |

低级键盘钩子必须在按键传递前决定是否拦截，不能等待 COM 查询结果后再决定。因此正式版本应由 PowerPoint UI 线程维护上下文缓存，钩子线程只读取缓存；上下文不明确时优先放行。

#### 7.3 快捷键标准化
标准化组合示例：
* `Ctrl+Shift+L`
* `Alt+W`
* `Ctrl+Alt+G`
* `Shift+F2`
* `Ctrl+Alt+Shift+1`

需要处理左右修饰键、小键盘与主键盘差异、功能键、按键重复、长按、修饰键释放、注入事件和系统保留组合。第一版不实现多段式快捷键。

---

### 8. 配置系统与数据结构

#### 8.1 配置目录

```text
%AppData%\PPTShortcutMaster\
+-- Config\
|   +-- settings.json
|   +-- shortcuts.json
|   +-- profiles.json
+-- Database\
|   +-- commands.json
+-- Backup\
+-- Logs\
```

程序文件放在安装目录；用户配置放在 `%AppData%` 下，避免普通用户权限不足。

#### 8.2 快捷键配置示例

```json
{
  "version": 1,
  "activeProfile": "Designer",
  "shortcuts": [
    {
      "id": "s001",
      "key": "Ctrl+Shift+L",
      "commandId": "align_left",
      "enabled": true
    },
    {
      "id": "s002",
      "key": "Ctrl+Alt+G",
      "commandId": "group_objects",
      "enabled": true
    }
  ]
}
```

#### 8.3 命令数据示例

```json
{
  "id": "align_left",
  "name": "左对齐",
  "category": "Alignment",
  "executionType": "Interop",
  "commandId": null,
  "availability": "Verified",
  "contexts": ["ShapeSelected"]
}
```

#### 8.4 配置安全规则
* 保存前验证 JSON 完整性。
* 采用临时文件写入后替换，降低异常中断造成损坏的风险。
* 重大配置修改前自动备份。
* 程序升级不覆盖用户配置。
* 命令库升级时保留用户已有映射。
* 无法识别的命令 ID 保留配置，但标记为不可用。

---

### 9. 第一阶段 PoC 技术验证

#### 9.1 验证目标
PoC（Proof of Concept）不追求完整界面，而是验证产品最关键的端到端链路：**自定义组合键识别 → PowerPoint 前台过滤 → 按键拦截 → 命令调度 → PowerPoint 原生命令或 Interop 排版操作**。

#### 9.2 PoC 技术组成

| 文件 | 作用 |
| :--- | :--- |
| `Program.cs` | WinForms 程序入口 |
| `MainForm.cs` | 启动/停止监听、测试说明和日志 |
| `KeyboardHook.cs` | `WH_KEYBOARD_LL` 监听、前台进程过滤和按键拦截 |
| `PowerPointCommandService.cs` | 连接运行中的 PowerPoint，执行 `ExecuteMso` 与 `ShapeRange.Align` |
| `App.config` | .NET Framework 4.8 运行配置 |
| 项目文件（`csproj`/`sln`） | Visual Studio 解决方案和编译设置 |
| `README.md` | 编译、运行、限制和故障排查说明 |

#### 9.3 已设置的测试映射

| 快捷键 | 测试动作 | 验证目的 |
| :--- | :--- | :--- |
| `Ctrl+Shift+L` | 对当前选中的多个形状执行左对齐 | 验证 Interop 排版命令链路 |
| `Ctrl+Shift+C` | 执行 PowerPoint 内置 Copy 命令 | 验证 `ExecuteMso` 命令链路 |

> 注：`Ctrl+Shift+C` 仅为技术验证映射，不是最终产品建议配置。

#### 9.4 PoC 运行步骤
1. 准备 Windows 10/11、Microsoft 365 或 Office 2024 桌面版 PowerPoint。
2. 安装 Visual Studio 2022 的 .NET 桌面开发工作负载和 .NET Framework 4.8 Developer Pack。
3. 下载并解压 PoC 源码包。
4. 使用 Visual Studio 打开 `PPTShortcutMaster.PoC.sln`。
5. 选择 `Debug / Any CPU` 并编译。
6. 启动 PowerPoint，打开一个演示文稿。
7. 运行 PoC 程序并点击 `Start listening`。
8. 在 PowerPoint 中选中至少两个形状，按 `Ctrl+Shift+L` 测试左对齐。
9. 按 `Ctrl+Shift+C` 测试内置 Copy 命令。
10. 切换到浏览器测试相同按键，确认不会被 PoC 拦截。
11. 点击 `Stop listening`，确认按键恢复正常，然后关闭 PoC。

#### 9.5 PoC 验收清单

| 测试项 | 预期结果 | 记录 |
| :--- | :--- | :--- |
| Visual Studio 编译 | 成功生成可执行程序 | 待测试 |
| 启动监听 | PowerPoint 打开时可启动 Hook | 待测试 |
| `Ctrl+Shift+L` | 多个选中形状左对齐 | 待测试 |
| `Ctrl+Shift+C` | 调用内置 Copy 命令 | 待测试 |
| 切换到浏览器 | 快捷键不被拦截 | 待测试 |
| 停止监听 | 快捷键恢复正常 | 待测试 |
| 关闭 PoC | 键盘 Hook 完全释放 | 待测试 |
| 普通文本输入 | 无明显异常 | 待测试 |

> **PoC 状态说明**：本项目源码包已生成，但未在用户的 Office 环境中实际编译和运行，因此不能视为已通过运行验收。PoC 是技术验证程序，不是可直接发布的正式插件。

---

### 10. 正式 VSTO 项目结构

```text
PPTShortcutMaster/
+-- AddIn/
|   +-- ThisAddIn.cs
|   +-- RibbonController.cs
|   +-- LifecycleManager.cs
+-- Core/
|   +-- Keyboard/
|   |   +-- KeyboardHookService.cs
|   |   +-- ShortcutParser.cs
|   |   +-- ShortcutMatcher.cs
|   +-- Commands/
|   |   +-- IPptCommand.cs
|   |   +-- CommandRegistry.cs
|   |   +-- CommandExecutor.cs
|   |   +-- CompositeCommand.cs
|   +-- Context/
|   |   +-- PowerPointContext.cs
|   +-- Layout/
|       +-- AlignCommands.cs
|       +-- DistributeCommands.cs
|       +-- CenterCommands.cs
|       +-- SizeCommands.cs
+-- UI/
|   +-- MainWindow.xaml
|   +-- ShortcutEditor.xaml
|   +-- CommandLibrary.xaml
|   +-- ProfileManager.xaml
+-- Data/
|   +-- commands.json
|   +-- defaults.json
+-- Infrastructure/
|   +-- ConfigManager.cs
|   +-- LogService.cs
|   +-- BackupService.cs
+-- Tests/
+-- Installer/
```

#### 10.1 PoC 到正式插件的迁移

| PoC 模块 | 正式产品模块 |
| :--- | :--- |
| `MainForm` | VSTO Ribbon + WPF 设置窗口 |
| `KeyboardHook` | `KeyboardHookService` |
| `PowerPointCommandService` | `CommandExecutor` |
| `ShortcutEventArgs` | `ShortcutDispatcher` |
| 固定测试快捷键 | JSON 动态映射 |
| 固定前台判断 | `PowerPointContext` |
| 测试界面 | 完整命令库与快捷键管理器 |

正式版本应由 VSTO 加载项管理启动和退出生命周期，不再要求用户单独启动监听程序。

---

### 11. 开发阶段与工期

| 阶段 | 主要工作 | 估算工期 | 主要验收点 |
| :--- | :--- | :--- | :--- |
| **阶段一：PoC** | 键盘监听、拦截、前台过滤、原生命令和 COM 排版验证 | 3–5 个工作日 | 自定义快捷键能稳定触发 PowerPoint 命令 |
| **阶段二：命令引擎** | 命令注册、`ExecuteMso`、Interop、首批命令库 | 4–6 个工作日 | 建立可扩展命令执行体系 |
| **阶段三：快捷键界面** | 快捷键录入、编辑、搜索、冲突检测 | 5–7 个工作日 | 不改代码即可管理映射 |
| **阶段四：配置系统** | JSON、多方案、导入导出、备份 | 3–4 个工作日 | 重启后配置保留 |
| **阶段五：稳定性** | 多窗口、输入法、文本编辑、异常恢复 | 4–6 个工作日 | 不明显影响 PowerPoint 原有操作 |
| **阶段六：安装发布** | 安装包、注册、卸载、说明文档 | 2–3 个工作日 | 干净环境安装和卸载通过 |

按熟悉 C# 与 Office Interop 的开发者估算，PoC 之外的正式产品开发约 **4–6 周**；具体工期受命令库覆盖、上下文保护和兼容性测试影响。

#### 11.1 开发优先级

| 优先级 | 功能 |
| :--- | :--- |
| **P0** | 自定义快捷键监听、前台过滤、拦截、原生命令执行、增删改、基础冲突检测、配置保存 |
| **P1** | 命令搜索、分类、多套方案、JSON 导入导出、12 个排版命令、日志和备份 |
| **P2** | 组合命令录制、多段式快捷键、云同步、配置分享和命令市场 |

---

### 12. 测试与验收标准

#### 12.1 功能测试

| 场景 | 预期结果 |
| :--- | :--- |
| PowerPoint 正常编辑 | 已绑定快捷键可执行 |
| 选中单个形状 | 执行适用的单对象命令 |
| 选中多个形状 | 执行对齐、分布、组合等命令 |
| 编辑文本框内容 | 不误拦截普通文字输入 |
| 中文输入法开启 | 不破坏正常输入和组合输入 |
| 切换到浏览器或其他软件 | 不处理 PowerPoint 自定义映射 |
| 多个 PowerPoint 窗口 | 命令路由到正确前台实例 |
| 修改快捷键 | 即时生效 |
| 关闭并重启 PowerPoint | 配置完整保留 |
| 卸载插件 | 不影响 PowerPoint 正常运行 |

#### 12.2 正式版目标指标

| 指标 | 目标 |
| :--- | :--- |
| 首批已验证原生命令 | 不少于 100 个 |
| 候选命令数据库 | 目标 300+ 条候选记录 |
| 基础排版增强 | 12 个命令 |
| 快捷键配置 | 无需修改代码 |
| 配置生效 | 修改后即时生效 |
| 非 PowerPoint 前台 | 不拦截自定义快捷键 |
| 普通文本输入 | 不受未绑定快捷键影响 |
| 异常退出 | 不残留键盘 Hook |
| Office 兼容 | Microsoft 365 / Office 2024 |

---

### 13. 技术风险与应对

| 风险 | 严重程度 | 应对策略 |
| :--- | :--- | :--- |
| 某些原生命令没有公开 `idMso` | 高 | 建立命令验证数据库；必要时使用 COM 替代 |
| PowerPoint 原生快捷键冲突 | 高 | 冲突提示、用户确认和可恢复配置 |
| 中文输入法误触 | 高 | 上下文缓存、安全模式和真实输入测试 |
| Hook 超时或被移除 | 高 | 回调轻量化、健康检查和重建机制 |
| COM 跨线程调用 | 高 | 统一调度到 PowerPoint STA/UI 线程 |
| 多个 PowerPoint 实例 | 中 | 按前台窗口和进程建立实例路由 |
| Office 更新导致命令变化 | 中 | 版本检测、命令能力验证和日志 |
| 配置损坏或升级覆盖 | 中 | 原子保存、自动备份和版本迁移 |

#### 13.1 特别注意：按键拦截
命中自定义映射时，如果不拦截原按键，PowerPoint 可能同时执行原生快捷键和自定义命令。反之，如果过早拦截，可能吞掉文本输入或输入法组合键。必须通过上下文缓存、命令允许条件和 `key-down`/`key-up` 配对逻辑处理。上下文不明确时优先放行。

---

### 14. 后续产品路线

| 版本 | 定位 | 建议功能 |
| :--- | :--- | :--- |
| **Free** | 基础版 | 基础快捷键映射、基础命令库 |
| **Pro** | 专业版 | 完整命令库、多方案、自定义命令和排版增强 |
| **Suite** | 增强版 | 批量排版、对象管理、组合操作、工作流和方案分享 |

#### 14.1 可扩展方向
* 社区快捷键配置分享。
* 不同设计师的快捷键配置包。
* 面向 Photoshop / CorelDRAW 用户的习惯迁移方案。
* 自定义宏命令和多命令串联。
* 等距复制、指定距离移动、批量统一尺寸和格式。
* 命令包或插件功能市场。

---

### 15. 最终实施建议

1. 先运行 PoC，确认键盘监听、按键拦截、PowerPoint 前台判断和命令执行链路。
2. 优先解决文本编辑、输入法、Hook 生命周期和 COM 线程安全问题。
3. PoC 通过后创建正式 VSTO 项目，完成插件生命周期管理。
4. 并行建设原生命令候选库与验证工具。
5. 完成快捷键管理器、配置方案和基础排版增强。
6. 最后进行兼容性测试、安装部署和发布。

> **项目核心架构原则**：快捷键引擎、PowerPoint 原生命令引擎和排版增强引擎必须分离。以后新增命令不应要求修改底层键盘监听机制。

---

### 附录 A：第一阶段 PoC 源码包

* **PoC 源码包文件名**：`PPTShortcutMaster_Phase1_PoC.zip`
* **下载位置**：与本 Word 文档一并提供的独立 ZIP 文件。
* **PoC 当前映射**：`Ctrl+Shift+L` 执行 `ShapeRange` 左对齐；`Ctrl+Shift+C` 执行内置 Copy 命令。请先保存测试演示文稿，并在目标 Office 环境中自行编译和验证。

---

### 附录 B：官方技术资料

* **VSTO 文档与开发指南**：<https://learn.microsoft.com/visualstudio/vsto/>
* **Windows LowLevelKeyboardProc**：<https://learn.microsoft.com/windows/win32/winmsg/lowlevelkeyboardproc>
* **SetWindowsHookEx**：<https://learn.microsoft.com/windows/win32/api/winuser/nf-winuser-setwindowshookexw>
* **CommandBars.ExecuteMso**：<https://learn.microsoft.com/office/vba/api/office.commandbars.executemso>
* **PowerPoint ShapeRange.Align**：<https://learn.microsoft.com/office/vba/api/powerpoint.shaperange.align>
* **PowerPoint ShapeRange.Distribute**：<https://learn.microsoft.com/office/vba/api/powerpoint.shaperange.distribute>
* **PowerPoint Application 对象模型**：<https://learn.microsoft.com/office/vba/api/powerpoint.application>