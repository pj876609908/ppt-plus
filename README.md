# PPT Shortcut Master

**把 PowerPoint 和第三方插件的命令，统一成你自己的快捷键。**

做 PPT 时，最烦的往往不是排版，而是找按钮：
Office 原生命令散在一个个选项卡里，iSlide / LvyhTools 的功能又各有一套入口，
好不容易记住一个，换台电脑、换个插件版本，又没了。

PPT Shortcut Master 把这些命令收进一个命令库：
**搜索 → 绑定 → 按键执行**。原生功能、插件内置排版、第三方 QAT / COM / 功能区按钮，
都用同一套快捷键管理。

<p align="center">
  <a href="https://github.com/pj876609908/ppt-plus/releases/download/v2.0.3/PPTShortcutMaster-2.0.3.0-x64.msi"><strong>⬇ 下载 2.0.3 安装包</strong></a>
  &nbsp;·&nbsp;
  <a href="#30-秒上手">30 秒上手</a>
  &nbsp;·&nbsp;
  <a href="https://github.com/pj876609908/ppt-plus/issues/new?template=feature_request.yml">提需求 / 许愿</a>
</p>

![Release](https://img.shields.io/badge/Release-2.0.3-2ea44f?style=flat-square)
![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0078D6?style=flat-square)
![Office](https://img.shields.io/badge/Office-365%20%2F%202024-D83B01?style=flat-square)
![Tests](https://img.shields.io/badge/Tests-274%20passing-brightgreen?style=flat-square)
![Downloads](https://img.shields.io/github/downloads/pj876609908/ppt-plus/total?style=flat-square)

---

## 你是否也这样用 PowerPoint？

- **按钮永远找不到**：插入一个图示，要在「插入 → 图示 → 插件 → 库 → 分类」里点四五下。
- **好用的插件没快捷键**：iSlide、LvyhTools 里最常用的功能，只能鼠标点，键盘党很难受。
- **快捷键太碎**：Office 只允许少量自定义，剩下的只能记 `Alt+1`、`Alt+2` 这类访问键。
- **换台电脑就丢**：辛苦调好的快捷键，重装系统、换电脑后又要重来一遍。
- **冲突没人管**：自定义快捷键和插件、输入法、Office 默认键打架，只能自己试。

如果中了两条以上，这个工具就是给你做的。

**以前**：切选项卡 → 翻插件菜单 → 找按钮 → 点鼠标。  
**现在**：按下你自己设置的组合键。

---

## 它到底能解决什么？

| 你想要的 | PPT Shortcut Master 怎么做 |
| :--- | :--- |
| **一个键执行常用命令** | 原生 Office 命令、插件内置排版命令、第三方 QAT / COM / 功能区按钮，统一成同一套快捷键 |
| **不用记入口** | 命令管理器支持搜索、分类、收藏、启用/禁用；常用命令排在前面 |
| **第三方插件也能绑** | 切到插件选项卡 →「扫描当前选项卡」，把可见按钮变成可绑定命令；不需要按钮在 QAT，也不要求插件公开 COM |
| **先看清插件有什么** | 「插件 Ribbon 清单」直接读 DLL 里的 Ribbon XML：控件 ID、角色、功能说明、子菜单、SplitButton 上下半一次列出 |
| **冲突可控** | PassThrough / Replace / Contextual 三种策略；按当前上下文决定放行、替换还是只在特定状态生效 |
| **配置不丢** | schema 2 配置迁移、迁移前自动备份、失败回滚、JSON 完整性校验与冲突报告 |
| **出问题能查** | 结构化日志、命令验证、测试执行、`tools\verify.ps1` 分层自检 |

它不是“再记一套快捷键”，而是把 **PowerPoint 里常用、能定位的命令**，收进一个你能搜索、能改键、能带走的命令库。

---

## 30 秒上手

### 1. 安装

下载并双击 [`PPTShortcutMaster-2.0.3.0-x64.msi`](https://github.com/pj876609908/ppt-plus/releases/download/v2.0.3/PPTShortcutMaster-2.0.3.0-x64.msi)，
按提示安装（per-machine，需要管理员权限），然后**重启 PowerPoint**。

> 一个安装包同时覆盖 32 位与 64 位 Office；配置在 `%AppData%\PPTShortcutMaster`，升级不会删除。

### 2. 绑第一个快捷键

1. PowerPoint 功能区 →「**快捷键**」→「**命令管理器**」。
2. 搜索你常用的命令，例如“对齐”“导出”“字体”。
3. 选中命令 →「**录入快捷键**」→ 按下组合键 →「应用」。
4. 回到幻灯片，按键即可执行。

### 3. 把第三方插件按钮也绑上

1. 在 PowerPoint 里切到插件选项卡，例如 **iSlide**。
2. 打开「快捷键设置」→「**外部命令（2.0）**」。
3. 点「**扫描当前选项卡**」。
4. 选中扫描出的按钮 →「录入快捷键」→ 应用。

之后按键，工具会自动切到对应选项卡、找到按钮并点击，等价于你用鼠标点一下。

### 4. 想看插件的子菜单 / SplitButton？

打开「**插件 Ribbon 清单**」，它会直接读取本机加载项 DLL 里的 Ribbon XML，列出：

- 控件 ID、角色（按钮 / 菜单 / 菜单项 / Split 上半 / Split 下半）
- 显示名与功能说明
- 子菜单完整路径
- iSlide「设计工具」这类 SplitButton 的上下半分别做什么

本机实测 6 个加载项、250 条控件、0 错误。清单是**只读预览**：`onAction` 是插件私有回调，不能直接调用；要执行仍用 UIA 扫描 / QAT / COM。

---

## 为什么不是“又一个快捷键工具”？

- **统一命令模型**：`CommandDefinition` + `CommandSource` + `ProviderId`，原生命令、内置命令、第三方命令不再各走一套。
- **Provider 隔离**：Office / Internal / Composite / QAT / COM / UIA 六个执行器，单个插件异常不会拖垮整个键盘链路。
- **真实 PowerPoint 验证**：不是只跑单元测试；UIA 点击「iSlide / 关于」、QAT KeyTip、配置迁移都做过真机冒烟。
- **配置可恢复**：迁移前备份、失败回滚、校验只报告不删除；不会为了“修复”悄悄清空你的绑定。
- **边界写清楚**：哪些能自动做、哪些必须 manual，文档里直接说明，不画饼。

当前 **274 个自动化测试全部通过**，Release 构建 0 警告 0 错误。

---

## 适合谁？

- 每天都要做 PPT 的 **重度用户**：提案、汇报、课件、路演。
- 装了 **iSlide、LvyhTools、OKPlus** 等插件，但常用功能没有快捷键的人。
- 喜欢 **键盘流**，希望把手从鼠标上拿开的人。
- 需要 **稳定、可迁移、可排查** 的快捷键配置，而不是一次性脚本的人。

---

## 想要什么功能？直接提

这个工具就是按真实使用场景长出来的。你可以直接提：

- 某个插件按钮扫不到、点了没反应；
- 某个命令希望有快捷键；
- 想要新的冲突策略、导入导出、按方案切换；
- 界面、交互、文档建议；
- 或者只是“我希望一键完成 XX”。

👉 **[提交功能需求 / 许愿](https://github.com/pj876609908/ppt-plus/issues/new?template=feature_request.yml)**

写清楚 **使用场景 + 期望怎么操作** 就够，不需要懂技术实现。被采纳的需求会进入后续版本；也欢迎在 Issue 里补充场景、投票。

遇到 bug 请走 **[问题反馈](https://github.com/pj876609908/ppt-plus/issues/new?template=bug_report.yml)**，附上版本、PowerPoint 版本和日志末尾，定位会快很多。

如果这个工具帮你省下了时间，欢迎点一个 ⭐ **Star**，让更多做 PPT 的人看到。

---

## 完整能力清单（2.0.3）

2.0 把插件从「快捷键管理工具」升级为「统一命令管理平台」。原有 1.x 的三项目分层、命令库、快捷键方案与配置**全部保留**，在此基础上新增：

| 能力 | 入口 / 实现 |
| :--- | :--- |
| 统一命令模型 | `CommandDefinition` 新增 `Source / ProviderId / ExternalId / IsEnabled / RequiresSelection / IsFavorite`，旧配置按 `executionType` 自动推导，绑定不变 |
| Provider 执行体系 | `ICommandProvider` + `ProviderRegistry`；Office / Internal / Composite / QAT / COM / UIA 六个 Provider |
| PowerPoint 原生命令 | `OfficeCommandProvider`，仍走 `CommandBars.ExecuteMso` |
| 插件内置功能 | `InternalCommandProvider`，复用原 `LayoutEngine` 与处理器表 |
| 第三方 QAT 按钮 | `QatCommandProvider` + `QatInputSimulator` + `SyntheticInputGuard`，Alt + KeyTip 模拟输入、防递归、带超时 |
| 第三方 COM 自动化 | `ComAutomationProvider` + `ComAddInDiscovery` + `ComAutomationInvoker`，优先 `COMAddIn.Object`，异常完全隔离 |
| 第三方功能区按钮（UIA） | 命令管理器「扫描当前选项卡」→ `UiaCommandProvider` 通过 UI Automation 点击按钮；不需要按钮在 QAT，也不需要插件公开 COM 对象 |
| 插件 Ribbon 静态清单 | 命令管理器「插件 Ribbon 清单」→ `RibbonXmlScanner` 读取加载项 DLL 内嵌 `customUI` XML，列出控件 ID / 角色 / 显示名 / 功能说明 / onAction；子菜单、SplitButton 上下半都会拆开显示（只读预览，不执行） |
| 用户自定义组合 | 命令管理器里按行填写命令 ID，生成 `Composite` 命令 |
| 冲突策略 | `ConflictPolicy`（PassThrough / Replace / Contextual）+ `ConflictManager` |
| 命令管理器 | 功能区「命令管理器」或设置窗口「外部命令（2.0）」页：搜索、类型筛选、收藏、编辑、启用/禁用、验证、测试执行、删除、录入快捷键 |
| 配置迁移 | `schemaVersion` 2；迁移前备份到 `Backup\migration\migration-时间戳\`，失败自动回滚；迁移后执行 JSON 完整性校验 |
| 配置校验 | `ConfigValidator` 只报告不删除：无效快捷键、未知命令 ID、重复绑定、失效外部命令 |

> **QAT / COM / UIA 的边界（如实说明）**：Office 没有公开枚举 QAT 按钮及 KeyTip 的 API，QAT 只能做 best-effort 标签校验；第三方插件不公开 `COMAddIn.Object` 时 COM 方式不可用；UIA 只能操作当前可见的功能区按钮，菜单/溢出项需要先展开。插件不猜测任何第三方私有接口。

## 技术文档与实现依据

- [2.0 升级说明与实现映射](docs/2.0_UPGRADE.md)
- [2.0 冒烟 / 功能预览测试报告](docs/2.0_SMOKE_TEST.md)
- [第三方插件命令怎么读、怎么绑定](docs/THIRD_PARTY_COMMANDS.md)
- [架构决策与偏离说明](docs/IMPLEMENTATION_NOTES.md)
- [1.x 产品规划与技术规格书](ppt_shortcut_master.md)
- [2.0 架构升级方案](PPTShortcutMaster_2.0_Architecture_Plan.md)

---

## 1.x 当前状态（历史，保留备查）

> 下表记录的是 1.0.5 当时的状态，用于对照与回退。2.0 的编译/测试结论见 [`docs/2.0_UPGRADE.md`](docs/2.0_UPGRADE.md)。

| 项 | 状态 |
| :--- | :--- |
| 全量编译（Release） | ✅ 2.0.3 通过（0 警告 0 错误）；Debug 需先关闭 PowerPoint，否则 DLL 被 `POWERPNT.EXE` 锁定 |
| 单元测试 | ✅ 274 个全部通过（net48，2.0.3） |
| 命令库 | ✅ 302 条（23 条已实现并 Verified；279 条原生命令待扫描验证） |

1.x 的运行期验证记录（真实 PowerPoint 加载、`gate-selftest` 3/3、MSI 安装、Alt+Tab 前台闸门修复等）
保留在 [`docs/IMPLEMENTATION_NOTES.md`](docs/IMPLEMENTATION_NOTES.md)；2.0 没有改动那条已验证的
「钩子 → 匹配 → 投递 UI 线程 → 执行 → 刷新快照」链路，但 **QAT / COM 新增路径仍需在真实 PowerPoint 中实测**。

> 曾经长期卡在「插件在 PowerPoint 里完全不出现、日志无任何异常」。根因是自声明的
> COM 接口 GUID 抄错了（详见 [IMPLEMENTATION_NOTES §6.1](docs/IMPLEMENTATION_NOTES.md)），
> 已修复并由 `tools\verify.ps1` 与 `PiaContractTests` 双重锁死。
> 现在遇到「插件不见了」，先跑 `tools\verify.ps1`，它会直接告诉你卡在哪一层。

---

## 环境要求

- Windows 10 / Windows 11
- Microsoft 365 或 Office 2024 桌面版 PowerPoint（本项目在 16.0.20326 / 64 位上开发）
- .NET Framework 4.8 运行时（Windows 10 1903+ 已内置）
- .NET SDK 8.0 或更高（构建用，本机为 10.0.404）
- **不需要** Visual Studio，**不需要** VSTO Runtime，**不需要** Office PIA

## 构建

```powershell
powershell -ExecutionPolicy Bypass -File tools\build.ps1
```

该脚本会先用 `tools\commands.table.txt` 重新生成 `data\commands.json`，再构建整个解决方案。
产物在 `src\PPTShortcutMaster.AddIn\bin\Release\net48\`，三个 DLL 同目录（运行期靠内置的程序集解析器定位，见 IMPLEMENTATION_NOTES）。

只构建 / 只测试：

```powershell
dotnet build PPTShortcutMaster.sln -c Release
dotnet test  tests\PPTShortcutMaster.Core.Tests\PPTShortcutMaster.Core.Tests.csproj
```

## 打包 MSI 安装包

先装一次 WiX v5 的 .NET 全局工具：

```powershell
dotnet tool install --global wix --version 5.0.2
```

刻意用 v5 而不是 v7：v7 会先要求接受 OSMF（Open Source Maintenance Fee）收费维护协议，
那属于授权决定，不该由构建脚本替你接受。

然后：

```powershell
powershell -ExecutionPolicy Bypass -File installer\build-installer.ps1
```

脚本依次做：定位 wix.exe → 安装 Util/UI 扩展 → 构建解决方案 → **从实际编译出的 DLL 读取
程序集全名**（这样注册表里的 `Assembly` 值不可能和程序集身份漂移）→ 生成
`dist\PPTShortcutMaster-<版本>-x64.msi`。可选参数 `-Configuration Debug`、`-Version 1.2.3`、`-SkipBuild`。

只读地检查安装包内容（不需要安装、不需要管理员）：

```powershell
powershell -ExecutionPolicy Bypass -File installer\inspect-msi.ps1
```

它会 dump 出 File / Directory / Registry / LaunchCondition / Upgrade 等表。
注意 WindowsInstaller 的 COM 对象在 PowerShell 里有两个坑：`Record.FieldCount` 直接访问拿到空值，
而 `Record` 根本没有 `Close` 方法（调了会抛 `DISP_E_UNKNOWNNAME`）；MSI SQL 也没有 `SELECT *`，
且 `Key`、`Type`、`Table` 是保留字，需要反引号转义。脚本已处理好。

## 安装方式 A：MSI（每机器，需管理员）

```powershell
msiexec /i dist\PPTShortcutMaster-1.0.3.0-x64.msi
```

静默安装 `msiexec /i <msi> /qn`，卸载 `msiexec /x <msi>`。

装到 `C:\Program Files\PPTShortcutMaster\`，并写入 **HKLM**：

```text
HKLM\Software\Classes\PPTShortcutMaster.Connect\CLSID                      （ProgID 键，位数共享）
HKLM\Software\Classes\CLSID\{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}\InprocServer32
HKLM\Software\Classes\CLSID\{7C4E1A2B-...}\Implemented Categories\{62C8FE65-...}
HKLM\Software\Microsoft\Office\PowerPoint\Addins\PPTShortcutMaster.Connect   (LoadBehavior = 3)
```

其中 **CLSID 那两条**（`InprocServer32` 与 `Implemented Categories`）和**加载项登记**那一行，
在 32 位视图里各有一份副本（`Classes\WOW6432Node\CLSID\...` 与
`WOW6432Node\Microsoft\Office\PowerPoint\Addins\...`），由 `RegClsid32` / `RegAddin32`
两个 `Bitness="always32"` 组件写出——所以一个 x64 包同时覆盖 32 位和 64 位 Office。
ProgID 键本身位数共享，不重复写。为什么必须写两遍、以及为什么 ProgID 不用，见
[DISTRIBUTION_COMPAT.md §2](docs/DISTRIBUTION_COMPAT.md)（实测结论，不是文档转述）。

`InprocServer32` 里的 `Assembly` / `Class` / `RuntimeVersion` / `CodeBase` 与 `regasm /codebase`
的产物一致，`CodeBase` 用 `[INSTALLFOLDER]` 在安装时展开成绝对路径。

安装包的几个行为：

- 装之前检查 `.NET Framework 4.8`（读 `NDP\v4\Full\Release`，要求 ≥ 528040）。这里没用
  扩展提供的 `WIX_IS_NETFRAMEWORK_48_OR_LATER_INSTALLED`：条件里引用一个未定义的属性只会
  静默为假，那会让**所有**安装都被拦住，是最坏的一类错误，所以直接查注册表。
- `CloseApplication` 走 Restart Manager，只针对真正锁住待安装文件的进程，因此全新安装不会
  有任何提示；升级时若 PowerPoint 开着才会提示关闭。
- 同时支持 **32 位与 64 位 Office**（64 位 Windows 上）。CLSID 与加载项登记各写两个视图。
  32 位 **Windows** 仍需要一个 `-arch x86` 包——那是操作系统位数，与 Office 位数无关。
- 卸载会删掉程序目录和上述注册表键，但**保留** `%AppData%\PPTShortcutMaster`（配置与日志）。

## 安装方式 B：每用户注册（写 HKCU，无需管理员）

```powershell
powershell -ExecutionPolicy Bypass -File tools\register.ps1 -Configuration Release
```

写入的注册表项：

```text
HKCU\Software\Classes\PPTShortcutMaster.Connect\CLSID
HKCU\Software\Classes\CLSID\{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}\InprocServer32
HKCU\Software\Classes\WOW6432Node\CLSID\{...}\InprocServer32        ← 32 位 Office 用这份
HKCU\Software\Microsoft\Office\PowerPoint\Addins\PPTShortcutMaster.Connect   (LoadBehavior = 3)
```

卸载：

```powershell
powershell -ExecutionPolicy Bypass -File tools\unregister.ps1
# 加 -RemoveUserData 一并删除 %AppData%\PPTShortcutMaster
```

> 注册脚本必须在 **64 位** PowerShell 中运行，脚本会自行检查并报错。原因不是「32 位脚本会漏掉
> 64 位」那么简单：`...\Classes\CLSID` 是按位数分开的键，32 位脚本写出的
> `HKCU:\Software\Classes\CLSID\...` 实际落在 `WOW6432Node` 里，而脚本用来补 32 位视图的那条
> 字面路径又会再套一层，两边都错。

## 发到别的电脑上：兼容性清单

按「会不会真的咬人」排序。每条结论的实测过程、对照对象（iSlide / 口袋助手 / Adobe PDFMaker）
和后续发布策略，见 [docs/DISTRIBUTION_COMPAT.md](docs/DISTRIBUTION_COMPAT.md)；此表只做速查。

| 条件 | 现在怎样 | 备注 |
| :--- | :--- | :--- |
| **Office 位数** | ✅ 32 位与 64 位都行（1.0.3 起） | CLSID 与加载项登记各写两个注册表视图。此前只写 64 位视图，32 位 Office 要么看不见加载项、要么勾选后静默不加载。对拍工具 `tools\archview.ps1`，缘由见 [DISTRIBUTION_COMPAT §2](docs/DISTRIBUTION_COMPAT.md) |
| **32 位 Windows** | ⛔ 装不上 | 包只往 `Program Files` 装、组件是 64 位的。这是操作系统位数，与 Office 位数无关；需要时另出 `-arch x86` 包 |
| **Office 版本** | ✅ 2010 / 2013 / 2016 / 2019 / 2021 / 365 | 注册键用**与版本无关**的 `Software\Microsoft\Office\PowerPoint\Addins`，没有写死 `16.0`。但内置命令走 `CommandBars.ExecuteMso`，那是 2010+ 的 API；2007 只剩对象模型那几条 |
| **Office 的加载时机** | ✅ 已覆盖全部六种 `ext_ConnectMode` | 见 [IMPLEMENTATION_NOTES §6.4](docs/IMPLEMENTATION_NOTES.md)。装 MSI 时 PowerPoint 开着、曾被禁用后又勾选、临时启用——都不会再造成半加载 |
| **.NET Framework** | ⚠ 需要 4.8 | 缺失时安装被条件拦住并给中文提示。Win10 1903+ / Win11 自带。**已实测整个解决方案可以改打 `net462`**（编译 0 错误、216 测试全绿），那样 Win7 SP1 / 老 LTSC 也能用——要改的不止 `TargetFramework`，见 [DISTRIBUTION_COMPAT §4](docs/DISTRIBUTION_COMPAT.md) |
| **管理员权限** | ⚠ MSI 是每机器安装，需要提权 | 不想提权就用 `tools\register.ps1`（只写 HKCU，功能完全一致；iSlide 与口袋助手走的也是每用户这条路） |
| **代码签名** | ⛔ 没有 | 从别的电脑拷来的文件带「来自其他计算机」标记，首次可能被 SmartScreen 拦；文件属性里解除锁定即可 |
| **原生命令 idMso** | ⚠ 279 条未经确认 | idMso 是否存在随 Office 版本/构建变化。换机器后请在**那台机器**上跑一次 `tools\CommandScanner` |
| **Office 的黑名单** | ⚠ 装不上也没提示 | 加载崩过一次，Office 会写 `Resiliency\DisabledItems`，此后哪怕 `LoadBehavior=3` 也不再加载——此时插件根本没被加载，功能区里的自愈按钮救不了。清法：`tools\register.ps1 -ClearResiliency`。MSI 刻意不清（那是整个 PowerPoint 共享的列表，且提权时的 HKCU 未必是目标用户） |
| **注入键被忽略** | ⚠ 默认 `ignoreInjectedKeys=true` | 远程桌面、输入法上屏、AutoHotkey 之类送进来的键会被丢弃；用脚本注入按键做测试时也会。见日志里的 `[verdict=…]` 与那条提示 |
| **快捷键映射本身** | ⚠ **不在 MSI 里** | 映射存在 `%AppData%\PPTShortcutMaster\Config\`。想原样带过去就拷三个文件：`shortcuts.json`、`profiles.json`、`settings.json` |
| **WPS Office** | ⛔ 不支持 | 只针对桌面版 PowerPoint 的 `IDTExtensibility2` + Ribbon XML |

新机器装完，先确认这三件事（都在 5 秒内能看完）：

1. 功能区出现「快捷键」选项卡 → `OnConnection` 与 `GetCustomUI` 都通了。
2. 选项卡最右状态标签形如 `v1.0.2.0 | 监听中 | 方案 默认方案 | 启用 11/11`。
   若显示 `⚠ 未初始化（…）`，点一下同排任意按钮即可拉起引擎（这是刻意留的自愈路径），并把日志发回来。
3. 点「加载状态」，弹窗里「连接方式」「初始化」「PowerPoint」三行能直接定位断在哪一环。

命令行一次查完：

```powershell
powershell -ExecutionPolicy Bypass -File tools\doctor.ps1     # 只读，不开 PowerPoint
powershell -ExecutionPolicy Bypass -File tools\verify.ps1     # 真开 PowerPoint 等回调
```

## 插件到底加载了没有？——先跑这一条命令

**不需要 Visual Studio，不需要断点。** 排查「插件在 PowerPoint 里不出现」只用一条命令：

```powershell
powershell -ExecutionPolicy Bypass -File tools\verify.ps1 -Configuration Debug
```

它会**真的启动 PowerPoint**，盯着日志等 `OnConnection` 出现，然后明确回答 PASS / FAIL。
`-Configuration` 必须和 `register.ps1` 当时用的一致（注册表里的 `CodeBase` 指向哪个 DLL，
就验哪个）。只想做静态检查、不开 PowerPoint，加 `-SkipLaunch`。

它按「越往下越接近真实」的顺序查 5 层，失败时直接点名是哪一层，不用你自己猜：

| 层 | 查什么 | 失败说明 |
| :--- | :--- | :--- |
| `build` | DLL 与两个依赖是否都在 | 重新构建 |
| `com` | 接口 GUID 是否与**官方 PIA** 一致、是否 `InterfaceIsDual`、CCW 能否 `QueryInterface` | 改 `ComInterfaces.cs`，与注册表无关 |
| `registration` | `CodeBase` 指向的文件是否存在且就是被验的那个、`LoadBehavior` 是否为 3、有无 Resiliency 黑名单 | 重跑 `register.ps1`（脚本会顺手把 `LoadBehavior` 复位成 3 并清黑名单） |
| `load` | 启动 PowerPoint，等日志里出现 `AddIn - OnConnection` | 上面都对但 Office 仍不回调，看日志尾和 `doctor.ps1` |
| `ribbon` | 是否走到了 `GetCustomUI`（功能区是**另一个接口**，可以单独坏） | 快捷键能用但选项卡不出现 |

只读诊断（不改注册表、不启动 PowerPoint）用：

```powershell
powershell -ExecutionPolicy Bypass -File tools\doctor.ps1 -Configuration Debug
```

### 日志在哪

```text
%AppData%\PPTShortcutMaster\Logs\pptsm-YYYYMMDD.log
```

即 `C:\Users\<你>\AppData\Roaming\PPTShortcutMaster\Logs\`。按天分文件，超过 5 MB 自动滚动。
也可以在 PowerPoint 里点功能区「快捷键」→「打开配置目录」直接跳过去。

加载成功时，日志里会**依次**出现这几行（这就是判断标准）：

```text
[INFO] Bootstrap  - 插件引导完成，基目录：…，宿主进程：POWERPNT（PID 12345）
[INFO] AddIn      - Connect 实例已创建（COM 激活成功，等待 Office 回调）。
[INFO] AddIn      - OnConnection, mode=ext_cm_Startup
[INFO] AddIn      - OnStartupComplete，开始初始化。
[INFO] Core       - 命令库加载完成：共 302 条…
[INFO] Hook       - 键盘钩子已安装 (thread=…, hook=0x…)。
[INFO] AddIn      - 初始化完成。PowerPoint 16.0（build 20326）…
[INFO] AddIn      - GetCustomUI 返回 2855 字节功能区 XML。
[INFO] AddIn      - 功能区已加载，IRibbonUI 可用
```

> **`Bootstrap` 那一行不等于「PowerPoint 加载成功了」。** Connect 的静态构造函数在任何
> 创建这个 COM 对象的进程里都会跑——PowerShell 探测、单元测试、`verify.ps1` 自检都算。
> 所以这行日志会带上宿主进程名；只有写着 `宿主进程：POWERPNT` 的才算数，
> 其余的会明确标注「← 不是 PowerPoint」。真正的判据是后面的 `AddIn - OnConnection`
>
> **`LoadBehavior` 从 3 变成 2 是「Office 放弃加载」的信号**，不是正常状态。
> `register.ps1` / `verify.ps1` 写的是 3；只要看到 2，就说明上次加载失败了。

### PowerPoint 里的可见标志（不用看日志也能确认）

按显眼程度排序：

1. **首次加载成功时弹一个确认框**，里面直接写着插件版本、PowerPoint 版本、方案与映射条数、
   钩子状态、日志路径。只弹一次（由 `settings.json` 的 `startupNoticeShown` 记住）。
   这个弹窗是**投递到 UI 线程**后才弹的，不会卡住 `OnStartupComplete`——
   否则 PowerPoint 在回调返回前不会去建功能区，你会先看到弹窗、后看到选项卡。
2. **功能区出现「快捷键」选项卡**，最右边「状态」组有一行实时标签：
   `v1.0.0.0 | 监听中 | 方案 默认方案 | 启用 11/11`。带版本号，所以能看出加载的是哪次构建。
3. **「状态」组里的「加载状态」按钮**：随时重新弹出第 1 条那份报告，并写进日志。
4. **「工具」组里的「写入诊断日志」按钮**：连插件目录、进程 ID、调度器统计一起写日志并弹窗。

想再看一次首次确认框：把 `%AppData%\PPTShortcutMaster\Config\settings.json` 里的
`startupNoticeShown` 改成 `false`（或删掉该文件恢复全部出厂设置），重启 PowerPoint。
彻底关掉这个提示则把 `showStartupNotice` 改成 `false`。

### 快捷键按了没反应？——先看功能区，再看日志

按下快捷键后，功能区「快捷键」→「状态」组里的**「最近判定」**标签会立刻显示这一次按键的结果，
不用翻日志就能知道原因：

```text
最近判定：Ctrl+Alt+Left → 已放行：至少需要选中 2 个对象。　[上下文：选中单个对象，选中 1 个对象，快照龄 42ms，模态框=False]
最近判定：Ctrl+Alt+Left → 执行「左对齐」
最近判定：L → 已放行：正在编辑文本，已放行按键以避免破坏输入。
```

常见的"没反应"原因，按出现频率排：

| 判定里的原因 | 含义与解法 |
| :--- | :--- |
| `前台不是本 PowerPoint 窗口。[verdict=Foreign]` | 前台真的切到别的应用了。判定现在会把你按下去那一刻的**实际窗口**一起打出来（`hwnd=… pid=… class=…`），看那个 class 就知道是谁挡住了 |
| `前台是系统切换过程中的临时窗口，且已超过宽限期。[verdict=Transient]` | Alt+Tab 的切换器一类的系统窗口占着前台，而且超过了 `foregroundGraceMs`。刚切回来时偶发属正常，持续出现就把宽限期调大（诊断页有下拉框） |
| `插件设置窗口在前台…[verdict=OwnUi]` | 设置窗口属于 PowerPoint 进程但被特意排除（否则录快捷键时会当场触发命令）。关掉它再按 |
| `插件处于暂停状态…` | 功能区「暂停/恢复」按下去了，或 `settings.json` 里 `startPaused: true` |
| `至少需要选中 N 个对象` | 对齐/分布类命令要求先选中足够多的形状。默认方案里对齐要 ≥2 个、分布要 ≥3 个 |
| `正在编辑文本，已放行按键` | 光标在文本框/占位符里。这是**有意的**保护，否则排版命令会吃掉你的输入。想改行为见 `allowCommandsWhileEditingText` |
| `当前上下文（无打开的演示文稿）不允许` | PowerPoint 还停在开始屏幕，先打开或新建一个演示文稿 |
| `上下文信息不可用，已放行按键` | 上下文快照过期或探测失败。日志里会有 `Context - 上下文探测异常`；点功能区「写入诊断日志」看快照年龄 |
| `命令尚未经过验证（Unverified）` | 原生命令的 idMso 没在你的 Office 上验证过。跑 `tools\CommandScanner`，或勾选「允许执行未验证命令」 |
| 标签根本没变化 | 钩子没收到按键，或按键被更早的分支拦掉了。看下面的「一键跑一遍自动验证」 |

诊断页里的三个新选项（都写进 `settings.json`，勾完立即生效）：

- **前台宽限期** `foregroundGraceMs`（默认 1500ms）：切窗口时 Windows 会把前台临时交给
  explorer 的切换器 / `ForegroundStaging` / 任务栏 / 触摸键盘这类**系统窗口**，它们不属于 PowerPoint，
  但用户其实没离开。宽限期内仍按「前台是本窗口」处理。它**只**对这类系统窗口生效——
  你真正切到浏览器、文件夹窗口时不会宽容，所以不会在别的应用里吞键。设成「关闭（严格）」可回到旧行为做对照。
- **吞掉 Alt 组合键的 Alt 抬起** `swallowAltKeyUp`（默认**关**）：开着它可以在命中含 Alt 的组合后
  不让 PowerPoint 弹 KeyTip 字母提示，代价是 PowerPoint 与资源管理器都收不到这次 Alt 的释放、
  会认为 Alt 还按着，之后的 Alt+Tab 可能卡住。**这正是本次「只有第一次成功」的成因**，
  所以默认关掉；只有确实被 KeyTip 打扰时才开。
- **记录每一次按键的判定结果** `logAllKeyEvents`：排查用，关掉可避免日志暴涨。

### 一键跑一遍自动验证（不用手按键盘）

```powershell
powershell -ExecutionPolicy Bypass -File tools\gate-selftest.ps1
```

前提：PowerPoint 已经开着并且加载了插件（`tools\verify.ps1` 负责这一段）。
脚本会临时把 `ignoreInjectedKeys` 设为 `false`（注入的按键带「注入」标记，默认会被丢掉），
跑完自动还原。它用 `SendInput` 注入 `Ctrl+Alt+C` → 页面居中，然后**从插件自己的日志**读判决，
并核对形状的 `Left` 是否真的变成居中值：

| 场景 | 断言 |
| :--- | :--- |
| 1. PowerPoint 在前台 | 命中 → 执行成功 → 形状真的移动了 |
| 2. Alt+Tab 切走再切回来 | **仍然**命中并执行（这就是原来坏掉的那一条） |
| 3. 记事本在前台 | 原样放行，形状不动 —— 反向保证宽限期没有变成「默认当成 PowerPoint」 |

退出码 = 失败的场景数。只想知道「按键那一刻前台到底是谁」时，用
`tools\keyprobe.ps1`：它在插件外部单独装一个低级钩子，纯观察、一个键都不吞，
把每次按键瞬间的前台 `hwnd / pid / class` 和注入标记记到 `%TEMP%\pptsm-keyprobe.csv`。

需要更彻底的信息时，打开**逐键日志**：功能区「快捷键设置」→「诊断」页 →
勾选「记录每一次按键的判定结果」。之后每一次按键（包括没绑定的）都会写一条日志，
能区分「钩子没收到」/「收到了但没匹配上」/「匹配上了被上下文挡住」。
排查完记得取消勾选，否则日志增长很快。同一页还有「刷新上下文快照」和「写入日志」按钮。

被放行的按键现在一律记 **Info** 级日志（带节流：同一组合键+同一原因 3 秒内只记一次）。
以前只在 Debug 级记，而 Debug 默认关闭——结果就是"快捷键不起作用"却一条线索都没有。

### 单个按键做快捷键（C=居中、L=左对齐、R=右对齐）

默认**不允许**把命令绑到无修饰键的单键上，因为会和打字冲突。需要时显式开启：

功能区「快捷键设置」→「诊断」页 → 勾选**「允许绑定无修饰键的单键快捷键」**。

然后回到「命令库与映射」页，选命令 → 点录入框 → 按 `C` → 应用。

开启后的安全边界：

- **命令只在它自己声明的上下文里生效。** 对齐类命令声明的是 `MultipleShapes`（要求已选中 ≥2 个对象），
  所以在文本框里打字时按 `c` 会原样放行，照常打出字母 c。这条边界由
  `ShortcutMatcher.Match` 的 `CanRunIn` 检查保证，有测试锁死
  （`Match_SingleKeyBinding_FiresOnlyInDeclaredContext_NeverSwallowsTyping`）。
- **导航与编辑必需键永远不允许占用**，即使开了开关：方向键、Tab、Enter、Esc、空格、
  退格、Delete、Insert、Home/End/PageUp/PageDown。否则连移动选中对象、进入编辑、删除对象都做不了。
- **残余风险**：上下文快照默认 150ms 刷新一次。刚双击进入文本编辑的瞬间，
  快照可能还停在 `SingleShape`，此时敲下的第一个字母有被吞掉的可能。
  想更稳就把 `contextRefreshIntervalMs` 调小（下限 50），或给命令收窄触发上下文。

对应 `settings.json` 的 `allowSingleKeyShortcuts`。

### 深度排障：让插件把宿主里的异常也记下来

有些故障发生在**托管代码之外**（比如 Office 按虚表调我们的接口失败），既不写日志也不抛
托管异常。为此 Bootstrap 内置了首次机会异常跟踪，默认关闭，两种开法：

```powershell
# 方法一：建一个标记文件（verify.ps1 会自动建、跑完自动删）
New-Item "$env:APPDATA\PPTShortcutMaster\trace-exceptions" -ItemType File -Force

# 方法二：给 PowerPoint 传环境变量
$env:PPTSM_TRACE_EXCEPTIONS = 1
```

开启后日志里会多出 `[WARNING] FirstChance - <异常类型>: <消息>` 加完整托管栈。
只在 Office 宿主进程里生效，最多记 80 条，避免被宿主和其他加载项的噪音刷爆。
排查完记得删掉标记文件——常态开启会让日志里混进大量**已被别人捕获**的无害异常。

## 用 Visual Studio 调试（装了 VS 之后推荐走这条）

### 一次性准备

```powershell
# 1. 构建（会先用 tools\commands.table.txt 重新生成 data\commands.json）
#    两条命令的 -Configuration 必须一致，都用 Debug
powershell -ExecutionPolicy Bypass -File tools\build.ps1 -Configuration Debug

# 2. 注册加载项（只写 HKCU，不需要管理员）
powershell -ExecutionPolicy Bypass -File tools\register.ps1 -Configuration Debug
```

> **两处的 `-Configuration` 必须一致，也必须和 VS 当前构建的配置一致。**
> `register.ps1` 写进注册表的 `CodeBase` 指向某个具体 DLL 路径。如果它指向 Release 那份
> 而 VS 跑的是 Debug，PowerPoint 加载的就是 Release 的 DLL——断点永远绑不上，
> 而且日志里看不出任何异常，非常难查。（`build.ps1` 默认是 Release，所以这里要显式传 Debug。）

### 每次调试

1. 解决方案资源管理器 → 右键 **PPTShortcutMaster.AddIn** → 设为启动项目。
2. 下断点。按实际调用顺序，最有价值的几处：
   - `Connect.cs` 的**静态构造函数**（里面只有一句 `Bootstrap.Initialize()`）——
     这是加载项被 CLR 实例化后执行的第一行代码。**这里能命中，就说明 COM 注册、`CodeBase`
     路径、程序集解析全都是对的**；命中不了则问题在注册表或文件路径，和插件代码无关。
   - `Connect.cs` 的 `OnConnection` —— Office 把 Application 对象交进来。
   - `Connect.cs` 的 `OnStartupComplete` → `Initialize()` —— 命令库、键盘钩子、
     上下文刷新都在这里启动。整段包在 try/catch 里，失败会**弹 MessageBox** 并写日志，
     不会静默失败。
   - `Connect.cs` 的 `GetCustomUI` —— 确认功能区 XML 被读取。
   - `ShortcutDispatcher.cs` 的 `OnKey` —— 确认键盘钩子收到了按键。
3. 按 **F5**。VS 会启动 `POWERPNT.EXE`（路径已配在 `Properties\launchSettings.json`）
   并挂上托管调试器；PowerPoint 实例化加载项时断点命中。

如果 F5 报「无法直接启动带有"类库"输出类型的项目」，说明 `launchSettings.json` 没被识别。
改用：项目属性 → 调试 → 启动外部程序 →
`C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE`（VS 会存进 `.csproj.user`）。

> 键盘钩子跑在**独立的 STA 线程**上，不是 PowerPoint 的主线程。在 `OnKey` 里断住会冻结整个
> 系统的键盘输入（低级钩子是全局的），所以那里的断点要快进快出，别停在断点上干别的事。

### 改完代码怎么迭代

**先完全关掉 PowerPoint 再构建。** 否则 DLL 被 POWERPNT.EXE 锁定，构建直接失败——
这是整个开发流程里最常见的卡点。

DLL 是原地覆盖、`CodeBase` 路径不变的，所以日常改代码只需：重新构建 → 重启 PowerPoint，
**不用重跑 `register.ps1`**。只有这几种情况才需要重注册：

- 切换了 `Configuration`（Debug ↔ Release）
- 改了程序集版本号或加了强名称
- 换机器、或手动清过注册表

### 加载项不出现 / 被判为「已禁用」

PowerPoint 在加载项启动阶段抛异常时会把它写进 Resiliency 黑名单，之后**静默不加载**，
`文件 → 选项 → 加载项` 里可能连条目都看不到。清掉它：

```powershell
powershell -ExecutionPolicy Bypass -File tools\register.ps1 -Configuration Debug -ClearResiliency
```

然后重启 PowerPoint。这正是调试期建议用 `register.ps1` 而不是 MSI 的原因——MSI 没有这个开关，
每次都要重装才能恢复。

## 验收步骤

按顺序执行，每一步都可回退。

> **第一次验证请走「安装方式 B」（`register.ps1`），不要走 MSI。**
> 这几步要反复改代码、反复重载加载项：每用户注册不需要提权、卸载干净，
> 而且加载项崩过一次后 Office 会把它写进 Resiliency 黑名单，
> `register.ps1 -ClearResiliency` 一条命令就能恢复，MSI 没有对应开关。
> 两条路径写的注册表键是同构的（HKCU vs HKLM，同样的 `InprocServer32` 值），
> 所以 B 通了基本意味着 MSI 的注册部分也对，剩下只需单独确认 `CodeBase` 展开出的绝对路径
> 指向 `C:\Program Files\PPTShortcutMaster\`。
> 否则一旦失败，分不清问题在安装包还是在加载项代码里。

### 1. 确认加载项被 PowerPoint 接受

最省事的做法是直接跑 `tools\verify.ps1`（见上文「插件到底加载了没有」），它会替你把下面这些都查一遍。

手动确认：启动 PowerPoint → 首次加载成功会**弹一个确认框**，功能区出现名为「快捷键」的选项卡。
若没有出现：`文件 → 选项 → 加载项 → 管理: COM 加载项 → 转到`，确认 `PPT Shortcut Master` 已勾选。
若被标为「已禁用」，用 `tools\register.ps1 -ClearResiliency` 清除 Office 的禁用记录后重启 PowerPoint。

### 2. 看日志确认初始化成功

日志目录：`%AppData%\PPTShortcutMaster\Logs\pptsm-YYYYMMDD.log`
应能看到 `OnStartupComplete`、`命令库加载完成：共 302 条`、`键盘钩子已安装`、`上下文刷新已启动`。
如果看到 `未能找到类型或命名空间`／`FileNotFoundException`，说明程序集解析器没生效，见 IMPLEMENTATION_NOTES 的「依赖程序集解析」一节。

### 3. 验证排版快捷键（不依赖 idMso，最容易先通）

打开一个演示文稿，画 3 个位置杂乱的矩形并全部选中，然后：

| 快捷键 | 预期 |
| :--- | :--- |
| `Ctrl+Alt+←` | 左边缘对齐 |
| `Ctrl+Alt+H` | 水平中心对齐 |
| `Ctrl+Alt+Shift+←` | 水平等间距分布 |
| `Ctrl+Alt+C` | 居中到页面（宽高不变） |
| `Ctrl+Alt+W` | 以首个选中对象为基准统一宽度 |

### 4. 验证输入安全（关键，别跳过）

- 在文本框里正常打字：未绑定的键不应有任何异常，`Ctrl+Alt+←` 在编辑文本时默认放行、不执行排版命令。
- 中文输入法开启时打一段中文：组合键不应被吞。
- 切到浏览器按同样的组合键：不应被拦截。
- 打开任意模态对话框（如 `Ctrl+S` 另存为）再按绑定的组合键：应放行。

### 5. 验证原生命令链路

点功能区「快捷键」→「快捷键设置」→ 搜索 `复制` → 录入一个不冲突的组合（如 `Ctrl+Alt+F12`）→ 应用。
此时会提示该命令为 Unverified，需勾选「允许执行未验证命令」，**或**先做第 6 步。

### 6. 运行命令扫描工具（把 279 条原生命令变成可绑定）

```powershell
& ".\tools\CommandScanner\bin\Release\net48\PPTShortcutMaster.CommandScanner.exe" --launch --report tools\scan-report.md
```

它会逐条用 `CommandBars.GetEnabledMso` 探测每个候选 idMso 拼写（Office 没有公开枚举 idMso 的 API，
而 `GetEnabledMso` 对未知 ID 会抛异常，正好用作存在性判据），命中的写进
`%AppData%\PPTShortcutMaster\Database\verification.json`，插件启动时合并到命令库之上。

结果分级（对规划 §5.2 的严格区分，避免把「没测过」谎报成「已验证」）：

- `Conditional` — idMso 在本机 Office 上有效，但执行行为未逐条实测
- `Verified` — 仅当用 `--execute` 显式指定并真的执行成功
- `Unsupported` — 所有候选拼写都无效

```powershell
# 把指定命令提升为真正的 Verified（务必只列少量、且不弹对话框的命令）
& "...CommandScanner.exe" --execute Copy,Paste,Undo,Redo,Bold,Italic
```

> ⚠️ 不要批量 `--execute`。`FileSaveAs`、`TableInsertDialog`、`FormatBackground` 这类命令会弹模态对话框，
> 会把扫描工具和 PowerPoint 一起卡死。这也是默认只做只读探测的原因。

扫完后重启 PowerPoint，或点功能区「重载配置」。

### 7. 验证退出无残留

关闭 PowerPoint → 日志应出现 `键盘钩子已释放`、`卸载完成`。
任务管理器确认没有残留的 `POWERPNT.EXE`。

---

## 默认快捷键

出厂默认方案只绑定插件自己用对象模型实现的排版命令——这些不依赖任何未经实测的 idMso，因此可以直接标 Verified。
全部可在设置界面修改。

| 快捷键 | 命令 | 说明 |
| :--- | :--- | :--- |
| `Ctrl+Alt+←` / `→` / `↑` / `↓` | 左/右/上/下对齐 | 多个对象之间对齐，至少 2 个 |
| `Ctrl+Alt+H` | 水平居中 | 多个对象水平中心对齐 |
| `Ctrl+Alt+M` | 垂直居中 | 用 M 而非 V，因为 `Ctrl+Alt+V` 是 PowerPoint 的「选择性粘贴」 |
| `Ctrl+Alt+Shift+←` / `↑` | 横向/纵向分布 | 至少 3 个对象 |
| `Ctrl+Alt+C` | 页面居中 | 居中到幻灯片，不改变宽高 |
| `Ctrl+Alt+W` / `E` | 等宽 / 等高 | 以 `ShapeRange` 首个对象为基准，只改尺寸不改位置 |

排版命令之外还实现了（默认未绑定，自行在界面里绑）：
`equal_size` 等宽等高、`align_to_slide_left/right/top/bottom` 贴页面边缘、
`nudge_left/right/up/down` 微调（步长见 `settings.json` 的 `nudgeStepPoints`）、`select_all_shapes` 选中本页全部形状。

## 目录结构

```text
PPTShortcutMaster.sln
Directory.Build.props           共享构建设置（net48 + Roslyn，无需 VS）
src/
  PPTShortcutMaster.Core/       纯逻辑层，不依赖 Office/Win32，可单元测试
    Json/                       零依赖 JSON 解析/写出
    Keyboard/                   KeyChord、KeyNames、ShortcutMatcher
    Context/                    ContextState / ContextMask / HostContextSnapshot
    Commands/                   CommandDefinition / CommandRegistry / 分类
    Conflicts/                  ConflictDetector + 内置快捷键与系统保留组合表
    Config/                     AppPaths / AppSettings / Profile / ConfigStore
    Logging/                    LogService（异步落盘，钩子线程可安全调用）
    ApplicationCore.cs          门面：命令库 + 设置 + 方案 + 匹配器
  PPTShortcutMaster.Office/     PowerPoint 互操作层（全部 dynamic 晚期绑定）
    PowerPointSession.cs        COM 会话包装
    ContextProbe.cs             上下文快照 + 周期刷新器
    UiThreadDispatcher.cs       message-only 窗口，把命令调度回 UI/STA 线程
    CommandExecutor.cs          按 ExecutionType 分派
    Layout/LayoutEngine.cs      规划 §6 的排版命令实现
  PPTShortcutMaster.AddIn/      COM 加载项
    Connect.cs                  IDTExtensibility2 + IRibbonExtensibility 入口
    Bootstrap.cs                依赖程序集解析器（必须最先执行）
    Interop/                    自声明的 COM 接口与 Win32 P/Invoke
    Keyboard/                   KeyboardHookService、ForegroundWatcher
    ShortcutDispatcher.cs       钩子线程 ↔ UI 线程的胶水层
    Ribbon/Ribbon.xml           功能区定义
    UI/                         WPF 设置窗口 + 快捷键录入控件
tools/
  build.ps1                     一键构建
  register.ps1 / unregister.ps1 每用户 COM 注册与卸载
  verify.ps1                    端到端验证：查 5 层 + 真启动 PowerPoint 看回调（排障首选）
  gate-selftest.ps1             注入快捷键，验证「命中→执行」以及 Alt+Tab 之后仍然有效（3 场景）
  keyprobe.ps1                  插件外部的只读键盘/前台观察器，记录每次按键瞬间的前台窗口原始值
  doctor.ps1                    只读诊断，不改注册表、不开 PowerPoint
  commands.table.txt            命令库源表（改这里，不要直接改 JSON）
  gen-commands.ps1              生成 data/commands.json
  CommandScanner/               idMso 探测与验证工具（规划 §5.3）
installer/
  PPTShortcutMaster.wxs         WiX v5 安装源（per-machine，x64）
  build-installer.ps1           构建 MSI 到 dist/
  inspect-msi.ps1               只读 dump MSI 各张表，用于校验安装包
  README.txt                    装进安装目录的说明文件
tests/
  PPTShortcutMaster.Core.Tests/ 203 个单元/集成测试（含 COM 契约、PIA 对照、前台闸门分类）
data/
  commands.json                 命令库（内嵌进 Core 程序集）
  defaults.json                 出厂默认设置与默认方案
dist/                           MSI 产物（build-installer.ps1 生成）
PPTShortcutMaster.PoC/          第一阶段 PoC，见其目录内 README
```

## 已知限制

- **已在真实 PowerPoint（16.0.20326 x64）里完整加载运行过**：生命周期回调、命令库、
  键盘钩子、功能区 XML 全部走通，见上方「当前状态」。
  快捷键的**执行链路**也由 `tools\gate-selftest.ps1` 自动验证过一条（`Ctrl+Alt+C` 页面居中，
  含 Alt+Tab 往返之后仍然有效），但**对齐/分布那几条要求选中 ≥2/≥3 个对象**，
  仍需你在 PowerPoint 里按一遍，见「验收步骤」第 3、4 步。
- **前台判定是启发式的**。Windows 在切换窗口的瞬间会把前台临时交给系统自己的窗口，
  插件靠「不可见 / 无标题的壳层窗口 / 已知类名」识别这类情况并给一个宽限期。
  如果某个系统版本引入了新的临时前台窗口，可能表现为「切窗口后短暂不生效」——
  这时日志里的 `[verdict=...]` 与 `class=...` 就是要看的两个字段，把类名加进
  `ForegroundWatcher.TransientClasses` 即可。
- **MSI 已在本机提权安装并验证过一遍**（安装 → PowerPoint 从 `C:\Program Files\PPTShortcutMaster` 加载 →
  真实按键生效）。**卸载路径没有实测**，只校验过 `RemoveFile` / `RemoveRegistryValues` 表配置正确。
  但**没有代码签名**：拷到别的机器上首次运行会有 SmartScreen / 「来自其他计算机」的提示，
  需要在文件属性里解除锁定或点「仍要运行」。企业环境里可能被策略直接拦掉。
- 只有 **64 位 Office** 的包。32 位 Office 需要另出一个 x86 安装包（注册表落 `WOW6432Node`）。
- 无代码签名，SmartScreen / 企业策略可能拦截；MSI 与三个 DLL 均未强名称签名。
- 原生命令的 idMso 全部是候选拼写，**必须**用 CommandScanner 在你的 Office 版本上验证后才可靠。
- 第一版不支持 `Ctrl+K` 再按 `L` 这类多段式快捷键（规划 §4.4）。
- 非美式键盘布局上，符号键（`;` `/` `[` 等）的虚拟键码可能不同；
  德语/法语等用 AltGr 的布局请在 `settings.json` 里把 `treatCtrlAltAsAltGr` 设为 `true`。
- 远程桌面、触摸键盘、部分辅助输入工具产生的按键带「注入」标记，默认被忽略（`ignoreInjectedKeys`）。
  若这些场景下快捷键失效，把该选项设为 `false`。
- 第三方软件的快捷键占用无法探测，冲突检测只做提示（规划 §4.5）。
