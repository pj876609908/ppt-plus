# PPT Shortcut Master

Windows 桌面版 PowerPoint 自定义快捷键插件。把键盘组合映射到 PowerPoint 原生命令与插件自实现的排版命令，摆脱 `Alt+1` 这类快捷访问键。

实现依据：[`ppt_shortcut_master.md`](ppt_shortcut_master.md)（产品规划与技术规格书）。
架构决策与偏离说明：[`docs/IMPLEMENTATION_NOTES.md`](docs/IMPLEMENTATION_NOTES.md)。

---

## 当前状态（重要，请先读）

| 项 | 状态 |
| :--- | :--- |
| 全量编译（Release / Debug） | ✅ 通过 |
| 单元测试 | ✅ 125 个全部通过 |
| 命令库 | ✅ 302 条（23 条已实现并 Verified；279 条原生命令待扫描验证） |
| MSI 安装包 | ✅ 已构建（`dist\PPTShortcutMaster-1.0.0.0-x64.msi`，820 KB）；表结构与解包内容已校验 |
| **MSI 实际安装到系统** | ⛔ **未验证**（本环境无法提权写 HKLM） |
| **在 PowerPoint 中实际加载运行** | ⛔ **未验证** |
| **idMso 实测验证** | ⛔ **未执行** |

「未验证」的原因：开发环境的沙箱禁止读取 `HKCR` 下的 COM 注册值，`Type.GetTypeFromProgID("PowerPoint.Application")` 返回 null，
因此无法注册加载项、无法启动/附加 PowerPoint、无法运行命令扫描工具。
**代码已通过编译与全部单元测试，但尚未在真实 PowerPoint 进程里跑过一次。** 请按下面的「验收步骤」在本机完成验证。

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
msiexec /i dist\PPTShortcutMaster-1.0.0.0-x64.msi
```

静默安装 `msiexec /i <msi> /qn`，卸载 `msiexec /x <msi>`。

装到 `C:\Program Files\PPTShortcutMaster\`，并写入 **HKLM**（64 位视图）：

```text
HKLM\Software\Classes\PPTShortcutMaster.Connect\CLSID
HKLM\Software\Classes\CLSID\{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}\InprocServer32
HKLM\Software\Classes\CLSID\{7C4E1A2B-...}\Implemented Categories\{62C8FE65-...}
HKLM\Software\Microsoft\Office\PowerPoint\Addins\PPTShortcutMaster.Connect   (LoadBehavior = 3)
```

`InprocServer32` 里的 `Assembly` / `Class` / `RuntimeVersion` / `CodeBase` 与 `regasm /codebase`
的产物一致，`CodeBase` 用 `[INSTALLFOLDER]` 在安装时展开成绝对路径。

安装包的几个行为：

- 装之前检查 `.NET Framework 4.8`（读 `NDP\v4\Full\Release`，要求 ≥ 528040）。这里没用
  扩展提供的 `WIX_IS_NETFRAMEWORK_48_OR_LATER_INSTALLED`：条件里引用一个未定义的属性只会
  静默为假，那会让**所有**安装都被拦住，是最坏的一类错误，所以直接查注册表。
- `CloseApplication` 走 Restart Manager，只针对真正锁住待安装文件的进程，因此全新安装不会
  有任何提示；升级时若 PowerPoint 开着才会提示关闭。
- 只支持 **64 位 Office**。32 位 Office 需要另出一个 x86 包并写 `WOW6432Node`。
- 卸载会删掉程序目录和上述注册表键，但**保留** `%AppData%\PPTShortcutMaster`（配置与日志）。

## 安装方式 B：每用户注册（写 HKCU，无需管理员）

```powershell
powershell -ExecutionPolicy Bypass -File tools\register.ps1 -Configuration Release
```

写入的注册表项：

```text
HKCU\Software\Classes\PPTShortcutMaster.Connect\CLSID
HKCU\Software\Classes\CLSID\{7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}\InprocServer32
HKCU\Software\Microsoft\Office\PowerPoint\Addins\PPTShortcutMaster.Connect   (LoadBehavior = 3)
```

卸载：

```powershell
powershell -ExecutionPolicy Bypass -File tools\unregister.ps1
# 加 -RemoveUserData 一并删除 %AppData%\PPTShortcutMaster
```

> 注册脚本必须在 **64 位** PowerShell 中运行。32 位 PowerShell 会把 CLSID 写进 `Wow6432Node`，64 位 Office 读不到。脚本会自行检查并报错。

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

启动 PowerPoint → 应出现名为「快捷键」的选项卡。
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
  commands.table.txt            命令库源表（改这里，不要直接改 JSON）
  gen-commands.ps1              生成 data/commands.json
  CommandScanner/               idMso 探测与验证工具（规划 §5.3）
installer/
  PPTShortcutMaster.wxs         WiX v5 安装源（per-machine，x64）
  build-installer.ps1           构建 MSI 到 dist/
  inspect-msi.ps1               只读 dump MSI 各张表，用于校验安装包
  README.txt                    装进安装目录的说明文件
tests/
  PPTShortcutMaster.Core.Tests/ 125 个单元/集成测试
data/
  commands.json                 命令库（内嵌进 Core 程序集）
  defaults.json                 出厂默认设置与默认方案
dist/                           MSI 产物（build-installer.ps1 生成）
PPTShortcutMaster.PoC/          第一阶段 PoC，见其目录内 README
```

## 已知限制

- **未在任何真实 PowerPoint 进程里运行过**，见上方「当前状态」。
- **MSI 已构建并校验过表结构与解包内容，但没有在任何机器上真正装过**——本环境无法提权写 HKLM。
  首次安装请留意 PowerPoint 是否出现「快捷键」选项卡；没出现就看
  `%AppData%\PPTShortcutMaster\Logs\` 里的日志。
- 只有 **64 位 Office** 的包。32 位 Office 需要另出一个 x86 安装包（注册表落 `WOW6432Node`）。
- 无代码签名，SmartScreen / 企业策略可能拦截；MSI 与三个 DLL 均未强名称签名。
- 原生命令的 idMso 全部是候选拼写，**必须**用 CommandScanner 在你的 Office 版本上验证后才可靠。
- 第一版不支持 `Ctrl+K` 再按 `L` 这类多段式快捷键（规划 §4.4）。
- 非美式键盘布局上，符号键（`;` `/` `[` 等）的虚拟键码可能不同；
  德语/法语等用 AltGr 的布局请在 `settings.json` 里把 `treatCtrlAltAsAltGr` 设为 `true`。
- 远程桌面、触摸键盘、部分辅助输入工具产生的按键带「注入」标记，默认被忽略（`ignoreInjectedKeys`）。
  若这些场景下快捷键失效，把该选项设为 `false`。
- 第三方软件的快捷键占用无法探测，冲突检测只做提示（规划 §4.5）。
