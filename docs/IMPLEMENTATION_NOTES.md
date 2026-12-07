# 实施说明：架构决策与对规划的偏离

本文记录实际实现与 [`ppt_shortcut_master.md`](../ppt_shortcut_master.md) 的差异、每处差异的原因，
以及那些规划里没写但实现时必须解决的问题。读规划书之前请先读这份。

---

## 1. 开发环境实况

规划 §2.1 假设的开发工具链在本机并不存在：

| 规划假设 | 本机实况 |
| :--- | :--- |
| Visual Studio 2022 | 未安装（无 `vswhere`、无 MSBuild） |
| .NET Framework 4.8 Developer Pack | 未安装（无 Reference Assemblies） |
| Office PIA / Interop 程序集 | 未安装（仅在第三方 iSlide 目录里有一份 `Microsoft.Office.Interop.PowerPoint.dll`） |
| VSTO Runtime | ✅ 已安装（10.0.40303.0），但没有 VSTO **构建**工具 |
| .NET SDK | ✅ 10.0.404（自带 Roslyn） |
| .NET Framework 运行时 | ✅ 4.8.09037 |
| PowerPoint | ✅ 16.0.20326.20100，64 位，Microsoft 365 |
| NuGet | ✅ 可达 |

因此产生了下面三项偏离。

## 2. 偏离一：VSTO 加载项 → 手写 COM 加载项

**规划**：§决策表「产品形态：PowerPoint VSTO / COM 加载项」，§10「正式 VSTO 项目结构」。

**实际**：手写 COM 加载项（`IDTExtensibility2` + `IRibbonExtensibility`）。

**原因**：VSTO 项目必须依赖 Visual Studio 提供的 `Microsoft.VisualStudio.Tools.Office.targets`
才能生成 `.vsto` 与 `.dll.manifest` 部署清单并嵌入 VSTO 加载器。没有 VS 就无法产出这些清单，
手工伪造极其脆弱。VSTO Runtime 装了也没用——它是运行时，不是构建工具。

**代价与收益**：

- 收益：不依赖 VSTO Runtime（少一个安装前提）、不需要 VS、启动路径更短、部署就是复制 DLL + 写注册表。
- 代价：`ThisAddIn`、`CustomTaskPane`、Ribbon 设计器这些 VSTO 便利设施都没有，全部手写。
- 需要自己处理的两件事（VSTO 会自动做）：**依赖程序集解析**（见 §4）和 **ClassInterface 类型**（见 §6）。

规划本身写的是「VSTO / COM 加载项」，COM 加载项在允许范围内。

## 3. 偏离二：Office Interop PIA → `dynamic` 晚期绑定

**原因**：本机没有 PIA。唯一一份 `Microsoft.Office.Interop.PowerPoint.dll` 在
`C:\Program Files (x86)\iSlide Tools\` 下——依赖第三方安装目录里的程序集显然不可接受。

**做法**：所有 PowerPoint 对象模型访问走 `dynamic`（IDispatch 晚期绑定），
需要的 COM 接口（`IDTExtensibility2`、`IRibbonExtensibility`、`IRibbonUI`、`IRibbonControl`）
按类型库定义自行声明。COM 互操作按 GUID 匹配，不依赖程序集标识，
所以自声明与引用 PIA 在运行时等价。用到的枚举（`PpSelectionType`、`MsoAlignCmd`、`MsoDistributeCmd`、`MsoTriState`）
以常量形式写在 `Office/PptEnums.cs`。

**代价**：没有编译期检查。缓解措施是 `PowerPointSession` 把每个 COM 调用都包了异常处理并返回可读原因，
绝不让 COMException 穿透到键盘钩子或 PowerPoint 的消息循环。

**额外收益**：不绑定特定 Office 版本的 PIA，跨版本更稳。

## 4. 必须自己解决：依赖程序集解析

这是不用 VSTO 时最容易踩、且**静默失败**的坑。

插件 DLL 通过注册表 `CodeBase` 被 CLR 加载进 `POWERPNT.EXE`，
但 Fusion 的程序集探测基目录（AppBase）是 **PowerPoint 的安装目录**，不是插件目录。
于是 `PPTShortcutMaster.Core.dll`、`PPTShortcutMaster.Office.dll` 解析失败，
加载项直接不加载，而且 PowerPoint 只会在「加载项」列表里显示为已禁用，没有任何有用信息。

**解法**：`AddIn/Bootstrap.cs` 里的 `AssemblyResolver` 订阅 `AppDomain.CurrentDomain.AssemblyResolve`，
从插件自身所在目录探测。

**关键陷阱**：解析器必须早于任何对 Core/Office 类型的 JIT。而 JIT 是在**编译方法体时**解析类型标记的，
发生在方法第一条语句执行之前。所以：

```text
Connect 的静态构造函数
  └─ Bootstrap.Initialize()          ← 方法体只引用同程序集的 AssemblyResolver，JIT 安全
       ├─ AssemblyResolver.Install() ← 解析器就位
       └─ AfterResolverInstalled()   ← 独立方法 + NoInlining，它的 JIT 发生在解析器就位之后
            └─ 这里才可以碰 Core 类型
```

如果把 `LogService.Instance.Info(...)` 直接写在 `Initialize()` 里，
JIT `Initialize()` 时就会去解析 Core 程序集——那时解析器还没装上，直接失败。
`MethodImplOptions.NoInlining` 是必需的，否则 JIT 可能把两个方法合并优化。

## 5. 键盘捕获：沿用规划的 `WH_KEYBOARD_LL`，但改了前台判定

### 5.1 为什么用低级钩子而不是线程级钩子

考虑过 `WH_GETMESSAGE` 线程级钩子（只挂 PowerPoint UI 线程，作用域天然受限，
且能在 `TranslateAccelerator` 之前改消息）。最终仍按规划 §2.1 用 `WH_KEYBOARD_LL`，因为：

- 放映窗口（`SlideShowWindow`）和 Office 模态对话框是独立 HWND，线程级钩子覆盖它们需要额外处理；
- LL 钩子能拿到 `LLKHF_INJECTED` 标记，用于过滤注入事件（规划 §7.1 明确要求）；
- 拦截语义简单：回调返回 1 即吞掉，不需要改写 `MSG` 结构。

**LL 钩子的代价**：它是系统级的，全系统每一次按键都会进我们的回调。缓解措施：

1. 回调第一件事就是前台进程判定，不匹配立即 `CallNextHookEx` 返回——绝大多数按键走的是这条最短路径；
2. 回调里绝不做 COM 调用、IO、加锁；上下文一律读 volatile 快照；
3. `KeyboardHookService` 统计每次回调耗时，超过 50ms 记警告；
4. 30 秒一次的看门狗：慢回调次数增长 ≥3 就重装钩子
   （Windows 在回调超过 `LowLevelHooksTimeout`（默认约 300ms）后会**静默**摘除 LL 钩子且不通知进程，
   这是规划 §13「Hook 超时或被移除」的具体应对）。

钩子装在**专用线程**上并跑自己的消息循环——LL 钩子回调在安装它的线程上执行，
不能占用 PowerPoint UI 线程，否则每次按键都要和 PowerPoint 的消息处理互相排队。

### 5.2 前台判定改用进程 ID 而非进程名

规划 §2.2 与 PoC 都是「判断前台窗口所属进程名是否为 `POWERPNT`」。
插件本身就运行在 PowerPoint 进程内，所以直接比较「前台窗口是否属于**本进程**」，
更准确也更便宜（免去 `Process.GetProcessById` 的分配）。

顺带解决了规划 §13 的「多个 PowerPoint 实例」风险：
每个实例的钩子都只在自己的窗口前台时响应，天然完成实例路由，不需要额外的协调机制。

还要额外排除一种情况：插件自己的 WPF 设置窗口也属于 POWERPNT 进程。
用户在搜索框里打字时绝不能触发自定义快捷键，因此 `ForegroundWatcher.SetOwnUiWindow`
会登记设置窗口的 HWND，命中时按「前台不是宿主」处理。

### 5.3 key-down / key-up 配对，以及 Alt 的 KeyTip 副作用

规划 §7.1 提到「命中并拦截按键时需要正确处理对应 key-up」。实现上有一个规划没提到的细节：

吞掉 `Ctrl+Alt+L` 的 L-down/L-up 之后，如果让 Alt 的 key-up 正常传给 PowerPoint，
PowerPoint 会认为「Alt 被按下又松开且期间没有其他按键」，从而弹出 KeyTip（就是用户想摆脱的那个 `Alt+1` 提示）。
所以只要吞掉的组合里含 Alt，就同时把 `VK_MENU` 的 key-up 标记为待吞。

吞掉按键不影响 `GetAsyncKeyState` 的结果——它反映系统维护的物理按键状态，
LL 钩子返回非零只阻止消息投递给目标窗口。因此修饰键状态判定始终用 `GetAsyncKeyState`
而不是 `GetKeyState`（后者反映的是**钩子线程**的消息队列状态，在 LL 钩子里是错的）。

## 6. Ribbon：`ClassInterfaceType.AutoDual` 是必需的

功能区回调（`OnSettingsClick`、`GetPausePressed`、`GetStatusLabel`）是自定义 public 方法，
PowerPoint 通过 `IDispatch::GetIDsOfNames` 按名字查找它们。
如果用 `ClassInterface(ClassInterfaceType.None)`，这些方法对 IDispatch 不可见，回调会**静默失效**
——按钮显示正常，点了没反应，也没有错误。

因此 `Connect` 用 `ClassInterfaceType.AutoDual`，把所有 public 成员暴露给 IDispatch。
`IDTExtensibility2` / `IRibbonExtensibility` 仍由 PowerPoint 通过 `QueryInterface` 正常获取，不受影响。

### `IRibbonUI` 的 DispId 需要实测确认

Office 回传的 `IRibbonUI` 是我们**调用**的对象，走 IDispatch 后期绑定，DispId 必须与类型库一致。
自声明用的是 `Invalidate = 2`、`InvalidateControl = 3`。
如果编号不对，只会导致功能区状态标签不实时刷新，**不影响快捷键功能**。
`Connect.InvalidateRibbon()` 因此捕获异常、记日志、并把 `_ribbon` 置空不再重试。
首次真机运行时请确认日志里没有 `Invalidate 失败`；若有，需按实测调整 DispId。

## 7. 零第三方依赖（含 JSON 自己实现）

Core / Office / AddIn 三个程序集**不引用任何 NuGet 包**
（`Microsoft.NETFramework.ReferenceAssemblies` 只在构建期使用，`PrivateAssets=all`，不进输出）。

理由：插件 DLL 加载进 `POWERPNT.EXE`，与用户已安装的其他加载项（本机就有 iSlide）共享同一 AppDomain。
引入 `Newtonsoft.Json` 或 `System.Text.Json` 会带来版本冲突与程序集解析失败风险——
这是 Office 加载项最常见的崩溃原因之一，且 `System.Text.Json` 在 net48 上还要拖入 8 个以上 facade 程序集。

代价是要自己写 JSON（`Core/Json/SimpleJson.cs`，约 500 行）。
本项目配置结构简单，换来的是彻底消除这一类部署风险，值得。

## 8. 上下文模型：快照 + 「不明确就放行」

规划 §7.2 的核心约束是：LL 钩子必须在按键传递前决定是否拦截，**不能等待 COM 查询结果**。

实现：`ContextTracker` 在 PowerPoint UI 线程上用一个 WinForms Timer（默认 150ms）
调 `ContextProbe.Probe()`，产出不可变的 `HostContextSnapshot`，存进 volatile 字段；
钩子线程只读这个引用。

快照有最大有效期（`KeyContext.MaxSnapshotAge = 1500ms`）。过期即视为「上下文不可信」，
按规划要求**放行按键**，而不是猜一个状态去执行命令。

状态判定优先级：模态对话框 → 放映 → 无演示文稿 → 编辑文本 → 多选 → 单选 → 选中幻灯片 → 无选择。

模态对话框由 Win32 侧判定（前台窗口有 owner，或窗口类是 `#32770` / `bosa_sdm_*`），
因为它比 COM 更快也更可靠。

命令执行完毕后立即 `RefreshNow()`——像 `select_all_shapes` 这种命令会改变选择状态，
不刷新的话连续按第二次键会用到过期快照。

## 9. 命令库：候选拼写 + 扫描器验证

规划 §2.2 说得很明确：「命令库必须经过实际版本验证，不能仅凭命令名称推断可执行性」。
但 Office **没有**提供枚举 idMso 的公开 API，所以「收集候选 → 实测筛选」是唯一可行路径。

- `tools/commands.table.txt` 是源表（管道分隔，UTF-8），`tools/gen-commands.ps1` 生成 `data/commands.json`；
- 每条 Mso 命令带 `idMsoCandidates`（多个可能拼写）。单一拼写的命中率不高，多候选能显著提高；
- 出厂目录里所有 Mso 命令一律标 `Unverified`，`ShortcutMatcher` 默认拒绝执行；
- `tools/CommandScanner` 用 `CommandBars.GetEnabledMso` 逐个探测候选
  （**它对未知 idMso 会抛 COMException，这正好是可靠的存在性判据**），
  命中的拼写与结果写入 `%AppData%\PPTShortcutMaster\Database\verification.json`，
  启动时由 `CommandRegistry.MergeOverrides` 合并到内置目录之上。

### 对 §5.2 状态分级的严格区分

规划定义 `Verified` = 「在目标 Office 版本中实际执行成功」。扫描器**不会**把只探测过存在性的命令标成 Verified：

| 扫描结果 | 标记 | 含义 |
| :--- | :--- | :--- |
| 候选 idMso 有效，探测时可用 | `Conditional` | idMso 确实在本机 Office 上存在；执行行为未逐条实测 |
| 候选 idMso 有效，探测时不可用 | `Conditional` | 同上，且需要特定上下文 |
| 用 `--execute` 显式执行成功 | `Verified` | 真的跑通了 |
| 所有候选都无效 | `Unsupported` | 本机 Office 不认这些拼写 |

`--execute` 要求显式列出命令 ID，是因为很多原生命令会弹模态对话框
（`FileSaveAs`、`TableInsertDialog`、`FormatBackground`…），批量执行会把扫描器和 PowerPoint 一起卡死。

### 为什么默认方案只绑排版命令

`data/defaults.json` 里的 11 条默认绑定全部指向 `executionType = Interop/Composite` 的命令。
这些命令由 `LayoutEngine` 用对象模型实现，行为完全由本插件代码决定，不依赖任何 idMso，
因此出厂即可标 `Verified` 并直接可用——用户装完就能立刻验证插件是否正常工作，
不需要先跑扫描器。这也是「验收步骤 3」排在「步骤 6」前面的原因。

## 10. 排版命令的实现选择

规划 §6 建议 A01–A08 用 `ShapeRange.Align` / `Distribute`，A09–A12 用 COM 几何计算。实际：

- **A01–A08（对象间对齐/分布）**：照规划用 `Align(cmd, msoFalse)` / `Distribute(cmd, msoFalse)`，
  `msoFalse` = 对象之间对齐而非对齐到版式边界；
- **A09–A12（页面居中、等宽等高）**：用几何计算。原生 `Align` 的 `RelativeTo=True` 语义依赖版式边界，
  无法保证 §6.1「页面居中不得改变对象原有宽高」这类明确要求；
- **贴页面边缘（规划外新增）**：同样用几何计算，理由同上；
- **等宽等高**：按 §6.1 用确定性规则——`ShapeRange` 首个对象作参考基准，只改 `Width`/`Height` 不改 `Left`/`Top`
  （PowerPoint 改尺寸时以左上角为基准，所以位置天然不变）。界面里也写明了这一点。

已知偏差：对**已旋转**的形状，`Width`/`Height` 是外接框尺寸，等宽等高的效果可能与预期不符。第一版不处理。

## 11. 与规划的差异清单

| 规划条目 | 实现情况 |
| :--- | :--- |
| §2.1 VSTO / COM Add-in | 改为手写 COM 加载项（§2） |
| §2.1 Office Interop / COM | 改为 `dynamic` 晚期绑定（§3） |
| §2.1 安装部署 MSI / WiX | **已做**（WiX v5，per-machine x64，§13）。未在真机装过（§14） |
| §2.1 开发工具 VS2022 | 改为 .NET SDK + SDK 风格工程（§1） |
| §2.1 键盘监听 `WH_KEYBOARD_LL` | 照做，另加线程级隔离与健康检查（§5.1） |
| §2.2 前台判定按进程名 | 改为按进程 ID（§5.2） |
| §5.1 命令分类 10 类 | 扩到 21 类（补 表格/切换/动画/母版/设计/绘图/导出/安全） |
| §5.3 300+ 候选、100+ 已验证 | 候选 302 条 ✅；已验证 **23** 条 ⚠️（见下） |
| §6 12 个排版命令 | 全部实现，另加 10 个（贴边/微调/等宽等高/全选） |
| §8.1 目录布局 | 照做，另加 `user-commands.json` 与 `verification.json` |
| §4.4 多段式快捷键 | 按规划不实现 |
| §10 项目结构 | 按分层重排为 Core / Office / AddIn 三个程序集 |

### 关于「100+ 已验证命令」这个目标

规划 §12.2 要求「首批已验证原生命令不少于 100 个」。**当前是 23 条**（全部为插件自实现的排版命令），
原生命令一条都没实测过——因为开发环境无法启动 PowerPoint（沙箱禁止读 `HKCR` 下的 COM 注册值，
`Type.GetTypeFromProgID` 返回 null）。

这个目标只能在你的机器上由 `CommandScanner` 完成。按 §9 的分级，
一次只读探测预计能把其中大部分标成 `Conditional`（可绑定），
再对少量高频命令做 `--execute` 才能真正达到 `Verified`。
**在跑完扫描之前，不要认为原生命令是可用的。**

## 12. 测试覆盖了什么

`tests/PPTShortcutMaster.Core.Tests`，125 个测试，全部通过。

**覆盖到**：

- 快捷键解析与规范化：大小写/别名/空格分隔、修饰键顺序归一、`Ctrl+:` ≡ `Ctrl+Shift+;`、`Ctrl++` 不被误判为 Shift+等号、非法输入
- 匹配引擎：命中/未绑定/暂停/非前台/模态/快照过期/上下文不符/形状数量不足/Unverified/Unsupported/未知命令 ID/key-up 忽略
- 冲突检测：内部重复、等价拼写也算重复、编辑自身不算冲突、原生快捷键警告与确认后消失、Windows 保留组合、输入法组合、无修饰键拒绝
- JSON：解析/写出/往返、字段顺序稳定、中文不转义、控制字符转义、畸形输入报错、类型不符时容错回退
- 配置持久化：设置与方案往返、越界值钳制、损坏文件回退默认且不覆盖原文件、
  `profiles.json` 损坏时从 `shortcuts.json` 镜像恢复、非法绑定保留并标记、备份滚动清理、原子写不留 `.tmp`、导出导入（导入重新生成绑定 ID）
- 命令库一致性：候选数达标、无重复 ID、分类已登记、中英文名齐全、
  **Mso 命令出厂必须是 Unverified**（防止谎报验证状态）、Interop/Custom 必须是 Verified、
  每条 Mso 都有候选且首选 commandId 在候选中、执行器覆盖每个非 Mso 命令、§6 的 12 个命令齐全、
  默认方案每条绑定都指向存在的可绑定命令、默认方案无内部冲突、默认键位不撞已知原生快捷键
- 搜索：中文名/英文名/ID/关键词/分类/无匹配/空查询

**没覆盖到**（都需要真实 PowerPoint）：

- 任何 COM 调用：`ExecuteMso`、`GetEnabledMso`、`ShapeRange.Align`、几何计算的实际效果
- 键盘钩子的真实安装、拦截、key-up 配对
- 前台窗口/模态对话框判定的真实行为
- COM 加载项能否被 PowerPoint 加载、Ribbon 是否显示、回调是否触发
- WPF 窗口的运行时表现（XAML 编译期能查出控件名与事件处理器不匹配，查不出绑定路径拼错、样式资源缺失等）

## 13. 安装包：WiX v5，以及几个必须绕开的坑

`installer/PPTShortcutMaster.wxs` + `installer/build-installer.ps1`，产物
`dist/PPTShortcutMaster-1.0.0.0-x64.msi`。per-machine，需要 UAC 提升，只支持 64 位 Office。

### 用 WiX v5 而不是 v7

`dotnet tool install --global wix` 默认装 v7，但 v7 第一次运行就报
`error WIX7015: You must accept the Open Source Maintenance Fee (OSMF) EULA`。
接受一个收费维护协议是授权决定，不该由构建脚本替用户做，因此固定安装 **5.0.2**。
v5 用的是 `http://wixtoolset.org/schemas/v4/wxs` 命名空间，语法与 v3 差别很大。

### COM 注册用显式注册表键，不用 WiX 的 `<Class>`

`<Class>` 面向原生 COM，不会生成 .NET 加载必需的
`mscoree.dll` + `Assembly` / `Class` / `RuntimeVersion` / `CodeBase`。
这里的键与 `regasm /codebase` 的产物逐项对齐，包括 regasm 会额外打的
`Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}`（.NET 类别标记）。

`Assembly` 值不是写死的：`build-installer.ps1` 用
`[Reflection.AssemblyName]::GetAssemblyName($dll).FullName` 从**实际编译出的 DLL** 读，
所以注册表里的程序集身份不可能和产物漂移。

### v4/v5 schema 与 v3 的差异（都实际踩到了）

| 想当然的写法 | 实际情况 |
| :--- | :--- |
| `<Package Platform="x64">` | 属性不存在（WIX0004）。架构由 `wix build -arch x64` 决定 |
| `<RegistryKey KeyPath="yes">` | 属性不存在。KeyPath 只能标在**一个** `RegistryValue` 上，否则 WIX0042 |
| `<util:ProcessSearch>` | WiX 5.0.2 的 Util 扩展里**没有这个元素**（Package 和 Fragment 下都报 WIX0005）。可用的搜索只有 Component / Directory / File / Product / Registry / WindowsFeature |

第三点值得展开：原本想用进程搜索检测「PowerPoint 是否开着」，因为用 `FileSearch` 找
`POWERPNT.EXE` 是个陷阱——那个文件永远存在，会把安装永久拦死。
既然 `ProcessSearch` 不存在，改用 `util:CloseApplication`：它走 Restart Manager，
只针对**真正锁住了待安装文件**的进程，所以全新安装时完全静默，升级时 PowerPoint 开着才提示。
这比无条件的进程检测更准确。

### .NET 4.8 检测不用扩展属性

`WIX_IS_NETFRAMEWORK_48_OR_LATER_INSTALLED` 在 5.0.2 的 Util 扩展 DLL 里搜不到。
而 Launch Condition 引用一个未定义的属性只会**静默为假**——那会让所有安装都被拦住，
和上面的 `FileSearch` 陷阱是同一类错误。所以直接读官方文档给的注册表值：

```text
HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full  Release  >= 528040
```

实测该键在 64 位与 32 位视图中是共享的（本机两边同为 533325），
且 WiX 生成的 `RegLocator.Type = 18`（64 位 + raw），不受重定向影响。

### 校验方式：读 MSI 数据库 + 管理式安装

安装包**没有**在本机真正装过（提权写 HKLM 被沙箱拦）。所以用两种只读手段校验：

1. `installer/inspect-msi.ps1` dump 出各张表，逐项核对 File / Directory / Registry /
   LaunchCondition / Upgrade / RemoveFile / Wix4CloseApplication。
2. `msiexec /a <msi> /qn TARGETDIR=<临时目录>` 管理式安装——只解包，不写注册表、
   不进 Program Files。结果 exit 0，六个文件与目录结构都对，
   并且从解包目录直接跑 `CommandScanner.exe --help` 成功（退出码 0），
   顺带证明了程序集解析在安装布局下也成立。

校验中发现并修掉两个「编译通过但产物不对」的问题：

- `<RegistryKey Key="..." />` **不带任何 `RegistryValue` 时是空作用域元素，不会生成建键行**。
  加一个空字符串 `RegistryValue` 才真正出现在 Registry 表里。
- `<RemoveFolder>` 在 v5 里编译进的是 **`RemoveFile`** 表（`FileName` 留空即表示删目录，
  `InstallMode=2` 表示卸载时执行），由 `RemoveFiles` 动作处理。
  父目录非空就删不掉，所以两行放在同一组件里、`data` 在前。

顺便记录 WindowsInstaller COM 在 PowerShell 里的两个坑：`Record.FieldCount` 直接访问拿到空值
（要 `InvokeMember` + `GetProperty`），而 `Record` **没有** `Close` 方法（调了抛
`DISP_E_UNKNOWNNAME`）；MSI SQL 没有 `SELECT *`，且 `Key` / `Type` / `Table` 是保留字。

### 卸载行为

删程序目录与注册表键，**保留** `%AppData%\PPTShortcutMaster`。
配置和日志是用户数据，不该跟着卸载消失；需要清理让用户手动删。

## 14. 尚未完成的工作

对应规划阶段六「安装发布」，以及阶段五「稳定性」中必须真机才能做的部分：

1. **真机验收**：README「验收步骤」1–7 全部未执行。
2. **命令扫描**：279 条原生命令一条都没验证。
3. **MSI 未在真机装过**：包已构建并校验（§13），但提权写 HKLM 在本环境不可行，
   因此「装完之后 PowerPoint 里能不能加载」这条最关键的链路仍然未验证。
4. **32 位 Office 包**：未做。需要另出一份 x86 的 `.wxs`，注册表落 `WOW6432Node`，
   `CodeBase` 指向 32 位安装目录，且 `Package` 不能声明 64 位组件。
5. **代码签名**：未做。未签名的加载项会触发 SmartScreen，也无法通过企业组策略的加载项白名单。
6. **自动更新**：未做。`MajorUpgrade` 已就位，换新版 MSI 直接覆盖即可，但没有下载/提示机制。
7. **兼容性矩阵**（规划 §12）：只在 16.0.20326 / 64 位 / Windows 10 上开发，
   Office 2016/2019/2021、32 位 Office、Windows 11 全部未测。
8. **输入法实测**（规划 §13 高风险项）：中文输入法的组合输入未做真实测试，
   目前只有「快照过期即放行」「编辑文本即放行」两道静态防护。
9. **命令图标**：`PowerPointSession.TryGetImageMso` 已实现但界面未使用，
   Ribbon 上的 `imageMso` 也未经实测（无效的 imageMso 只会显示空白，不影响功能）。

## 15. 给后续实现的建议

按风险从低到高，也按「最能证明插件活着」的顺序：

1. 先跑通排版快捷键（README 步骤 3）。这条链路完全不依赖 idMso，
   如果它不通，问题一定在加载/钩子/线程调度，而不是命令库。
2. 再做输入安全测试（步骤 4）。这是规划 §13 里三个「高」风险中的两个（原生快捷键冲突、输入法误触）。
3. 然后跑扫描器（步骤 6），拿到本机真实的 idMso 命中情况，再决定命令库要不要调整候选拼写。
4. 确认 `IRibbonUI` 的 DispId（§6）。
5. 最后才做签名与 32 位包。

### 第一次真机验证建议走 `register.ps1`，不要走 MSI

上面 1–4 步要反复改代码、反复重载加载项。每用户注册（`tools\register.ps1`）不需要提权、
卸载干净、改完直接重注册，迭代成本远低于 MSI；而且加载项在 PowerPoint 里崩过一次之后，
Office 会把它写进 Resiliency 黑名单，`register.ps1 -ClearResiliency` 一条命令就能恢复，
MSI 没有对应的开关。

**先确认 `register.ps1` 这条链路能加载、能拦键、能执行排版命令，再去装 MSI。**
否则一旦失败，你分不清问题在安装包的注册表键上，还是在加载项代码里。
两条路径写的键是同构的（HKCU vs HKLM、同样的 `InprocServer32` 值），
所以 `register.ps1` 通过基本意味着 MSI 的注册部分也正确，剩下要单独确认的只有
`CodeBase` 展开成的绝对路径是否指向 `C:\Program Files\PPTShortcutMaster\`。
