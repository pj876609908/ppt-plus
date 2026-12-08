# 实施说明：架构决策与对规划的偏离

> **2.0 升级说明见 [`2.0_UPGRADE.md`](2.0_UPGRADE.md)。** 本文主体记录 1.x 的实现决策与踩坑，
> 2.0 保留这些结论（键盘链路、前台闸门、COM 契约、配置原子写均未改），只在该文里补充
> 统一命令模型、Provider、QAT/COM 与配置迁移。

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

**但「前台窗口属于本进程」这一条单独不够**，这是实际踩到的故障，详见 §6.3。
现在的实现是「分类 + 宽限」而不是二选一：`Classify()` 把一次前台查询分成
Host / BlockedByOwnUi / Transient / Foreign 四种判决，其中 Transient
（空句柄、不可见窗口、explorer 的切换器一类无标题壳层窗口、已知易失类名）
在「上一次确认前台确实是本窗口」的宽限期内仍按 Host 处理。
宽限期由 `foregroundGraceMs` 控制（默认 1500ms，设 0 可退回旧行为做对照），
并且**只对 Transient 生效**——真正切到别的应用（有标题的可见窗口）绝不宽容，
否则就会在别的应用里吞掉按键。这条边界有测试锁死（`ForegroundGateTests`）。

### 5.3 key-down / key-up 配对，以及 Alt 的 KeyTip 副作用

规划 §7.1 提到「命中并拦截按键时需要正确处理对应 key-up」。实现上有一个规划没提到的细节：

吞掉 `Ctrl+Alt+L` 的 L-down/L-up 之后，如果让 Alt 的 key-up 正常传给 PowerPoint，
PowerPoint 会认为「Alt 被按下又松开且期间没有其他按键」，从而弹出 KeyTip（就是用户想摆脱的那个 `Alt+1` 提示）。

**最初的实现因此无条件把 `VK_MENU` 的 key-up 也标记为待吞——这是错的**，
原因和替代方案见 §6.3。现在：

- 默认**不吞** Alt 的 key-up（`swallowAltKeyUp` 默认 `false`）。宁可偶尔闪一下 KeyTip，
  也不能让 PowerPoint 与资源管理器收不到 Alt 的释放。
- 即使打开它，待吞标记也是**带时刻、会过期**的（`_swallowKeyUpAt[vk]`，窗口 3 秒），
  而不是无限期挂着。无限期的 bool 标记会把**下一次毫不相干的** Alt 抬起吞掉。
- 过期与否的判断抽成纯函数 `KeyboardHookService.ShouldConsumePendingUp()`，有单测。
- 重新启动钩子时清空全部待吞标记（`Start()`），否则停用期间丢失的 key-up
  会在重启后误吞一次无辜的抬起事件。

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

### `IRibbonUI` 的 DispId 已按官方 PIA 确认

Office 回传的 `IRibbonUI` 是我们**调用**的对象。早期自声明时写的是 `Invalidate = 2`、
`InvalidateControl = 3`，**这是错的**——按官方 PIA（`Office.dll` 里的
`Microsoft.Office.Core.IRibbonUI`）应为 `Invalidate = 1`、`InvalidateControl = 2`，
后面还有本项目用不到的 `InvalidateControlMso = 3`、`ActivateTab = 4` 等。
整体错了一位，和下面 §6.1 的 GUID 错误是同一次抄录事故的产物。

编号错了只会导致功能区状态标签不实时刷新，**不影响快捷键功能**。
`Connect.InvalidateRibbon()` 因此捕获异常、记日志、并把 `_ribbon` 置空不再重试。
现已由 `PiaContractTests.RibbonInterfaces_MatchOfficialOfficePia` 对照 PIA 锁死。

### 6.1 手写 COM 接口的 IID 抄错，会让加载项**完全静默**地不加载

这是本项目排查成本最高的一个 bug，值得单独记下来。

`src/PPTShortcutMaster.AddIn/Interop/ComInterfaces.cs` 自己声明了 Office 的几个 COM 接口。
早期版本里的 GUID 是：

| 接口 | 曾写成 | 官方 PIA 实际值 |
| :--- | :--- | :--- |
| `IDTExtensibility2` | `000C0396-0000-0000-C000-000000000046` | **`B65AD801-ABAF-11D0-BB8B-00A0C90F2744`** |
| `IRibbonExtensibility` | `000C03A7-0000-0000-C000-000000000046` | **`000C0396-0000-0000-C000-000000000046`** |
| `IRibbonUI` | `000C03A9-0000-0000-C000-000000000046` | **`000C03A7-0000-0000-C000-000000000046`** |
| `IRibbonControl` | `000C0395-0000-0000-C000-000000000046` | `000C0395-0000-0000-C000-000000000046` ✓ |

看起来像是整条链被平移了一格。关键的认知错误是：**`IDTExtensibility2` 不属于 Office 类型库**。
它来自 Visual Studio 的 **Extensibility** 类型库，所以 GUID 形态是 `B65AD801-…-11D0-…`，
和 Office 那批 `000C03xx-0000-0000-C000-000000000046` 完全不是一家。
按「Office 接口都是 000C03xx」的直觉去猜，必然猜错。

**症状（全部同时成立，且没有任何错误信息）：**

- `CoCreateInstance` 成功，Connect 的静态构造函数和实例构造函数都跑完，日志一切正常
- PowerPoint **一个回调都不发**：没有 `OnConnection`，没有 `GetCustomUI`
- 不抛托管异常，`FirstChanceException` 也抓不到（`QueryInterface` 返回 `E_NOINTERFACE`
  不是异常）
- Windows 事件日志里没有相关条目
- Office 悄悄把 `LoadBehavior` 从 3 改写成 2，然后放弃
- 功能区没有选项卡，用户只能看到「插件不见了」

**为什么 152 个单元测试全绿：** 当时的 `ComVisibilityTests` 断言的 GUID 常量，和被测代码里的
GUID 常量，是从同一个错误来源抄来的同一批错值。测试变成了一个自证的同义反复。
同理，任何「对自己声明的那个 GUID 做 QueryInterface」的自检脚本也会返回 `S_OK`，
看起来「COM 契约完全正常」——这类探测在本 bug 面前毫无价值。

**唯一可靠的对照物是官方 PIA。** 本机上就有：

```text
Extensibility.IDTExtensibility2 / ext_ConnectMode / ext_DisconnectMode
  <- C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\
     PublicAssemblies\extensibility.dll
Microsoft.Office.Core.IRibbonExtensibility / IRibbonUI / IRibbonControl
  <- ...\Shared\Visual Studio Tools for Office\PIA\Office15\Office.dll
```

（当时还用第三方 NetOffice 的 `OfficeApi.dll` / `NetOffice.dll` 交叉验证过，两者一致。）

**现在有三道防线，改这个文件前请先读懂它们：**

1. `tests\...\PiaContractTests.cs` —— 在装了 VS 的机器上直接读官方 PIA，
   逐项比对 GUID、DispId、以及参数封送方式。**这是唯一非同义反复的检查。**
   没有 PIA 时会跳过并打印说明，所以改完 `ComInterfaces.cs` 务必在有 VS 的机器上跑一次。
2. `tools\verify.ps1` 第 2 层 —— 同样会去找本机 PIA 做比对，找不到才退回脚本内置常量。
3. `tools\verify.ps1` 第 4 层 —— 真的启动 PowerPoint，等日志里出现 `AddIn - OnConnection`。
   这是最终的、无法自欺的判据。

### 6.2 另外两个同类的静默失败点

修 GUID 的过程中还发现两处，都已改正并由测试锁死。它们的共同点同样是
「进程内自检全绿，只有 Office 真去调一次才暴露」：

- **`InterfaceType` 必须是 `InterfaceIsDual`。** PIA 的 `TypeLibType` 是 `4160`
  （`FDual | FOleAutomation`）。PowerPoint 是按类型库编译的原生代码，拿到接口指针后走
  **虚表**调用；声明成 `InterfaceIsIDispatch` 时，CCW 交回的指针只有 IDispatch 那 7 个槽、
  没有方法槽，`QueryInterface` 照样 `S_OK`，但一次都调不通。
- **参数封送必须与 PIA 一致。** `OnConnection` 的 `Application` / `AddInInst` 在类型库里是
  `IDispatch*`（8 字节裸指针）；裸写 `object` 会被当成 `VARIANT`（24 字节结构体）封送，
  二进制布局不同。CCW 的虚表桩是原生代码，拆箱失败会直接返回错误 HRESULT，
  **托管方法体一行都不执行**，因此既不写日志也不抛托管异常。

**结论：不要凭记忆或直觉填任何 COM 元数据。逐项抄 PIA，并让测试去读 PIA。**

### 6.3 前台闸门：加载成功之后，快捷键为什么仍然「只有第一次管用」

加载链路通了（`OnConnection` → 命令库 → 钩子已安装 → 功能区已加载）之后，
用户报的现象是：**每次启动只有第一次快捷键成功，之后全部无效；切走再切回 PowerPoint，
功能区一直提示「不是前台窗口」。**

日志证据（2026-12-07，进程 35044）：

```text
17:41:09.583  按键 Ctrl+Alt+L：命中，已拦截并投递执行 align_left  →  成功
17:41:09.780  按键 Ctrl+Alt+L：命中，已拦截并投递执行 align_left  →  成功
17:42:03 ~ 17:42:41   按键未进入匹配：前台不是本 PowerPoint 窗口。   （6 条，节流后）
17:42:56 诊断块  监听：运行中 / 设置窗口：未打开 / keydown 137，已拦截 2，慢回调 0，最大回调耗时 4ms
17:42:56 诊断块  前台窗口：hwnd=0x5D0F52 pid=35044 class=PPTFrameClass ownHost=True
```

这一组数字一度和「钩子死了」无法区分，但它其实**自相矛盾**：同一个进程、同一个静态函数，
UI 线程算出 `ownHost=True`，钩子线程却在 130 多次按键里次次算出 false。
排查过程里最值得记的是三个坑：

1. **自己的仪表 biased。** `DescribeForeground()` 只在点功能区「写入诊断日志 / 加载状态」时才跑，
   而**点按钮这个动作本身就会把 PowerPoint 激活**。于是每次采样都发生在「前台肯定是自己」的瞬间，
   和按键瞬间根本不是同一时刻。看起来矛盾，其实是我的取样时间有偏。
   → 教训：诊断采样必须发生在**故障发生的那条路径上**，不能事后再问一次。
2. **闸门拒绝时没有记录任何原始事实。** 日志只有「前台不是本 PowerPoint 窗口」，
   于是「闸门判错了」和「前台真的不是 PowerPoint」在日志里长得一模一样，
   光读日志永远分不开。现在拒绝路径会带上 `hwnd / pid / class / 宽限剩余 / 上次确认时刻`
   和英文的 `verdict=` 标记。
3. **`keydown` 计数器跨线程读会少算。** `KeyDownCount` 等字段原来不是 `volatile`，
   两次命中却只读到 3 次按键，一度把我引向「钩子漏事件」。现在全部 `volatile`，
   并且额外分桶（`ModifierDownCount` / `InjectedDownCount`）——否则「按了没反应 + 日志一片空白」
   依旧无法归因，因为修饰键和注入键的早退路径**以前一条日志都不写**。

根因是两件事叠加：

- **吞掉 Alt 的 key-up。** `Ctrl+Alt+X` 命中时把 L-down/L-up 拦掉是对的，但旧代码为了抑制
  KeyTip 还顺手把 `VK_MENU` 的 key-up 也拦掉。问题在于 Alt 的 **key-down 是正常放行的**，
  只拦 key-up 意味着 **PowerPoint 和资源管理器都收不到这次 Alt 的释放**，两者都认为 Alt 还按着。
  用户随后 Alt+Tab 时，切换器因此收不到完整的按键序列，
  于是 explorer 的窗口留在前台。
- **「前台窗口属于本进程」被当成唯一判据。** 用独立进程的外部钩子实测确认，切窗口期间
  `GetForegroundWindow()` 返回的是 explorer（PID 4164）的 `MultitaskingViewFrame` /
  `ForegroundStaging`。这类窗口不是任何应用，却实实在在是「前台」。
  而 LL 钩子的回调发生在系统把按键投递给目标窗口**之前**，正好落在这些窗口的存活时间里。

于是形成完整链条：**第一次成功 → 吞掉 Alt 释放 → 下次 Alt+Tab 切换器卡住前台 →
闸门永久判 false → 之后每次按键都被放行 → 直到用鼠标点一下 PowerPoint 才恢复。**

修复分三层：

| 层 | 改动 | 为什么 |
| :--- | :--- | :--- |
| 判据 | `Classify()` 把前台分成 Host / OwnUi / Transient / Foreign，Transient 走宽限期 | 切换过程中的系统窗口不该被当成「用户切走了」 |
| 按键 | `swallowAltKeyUp` 默认改为 **false**，且待吞标记带时刻、3 秒过期、重启清空 | 不再制造「Alt 永远按着」的状态；即使开启也不会误吞下一次无关的 Alt 抬起 |
| 可观测 | 拒绝时记录原始窗口事实 + `verdict=`；早退路径分桶计数并首次记日志；计数器 `volatile` | 下一轮排查不需要再猜 |

`IsRunning` 只检查句柄非空，因此**钩子线程卡死时它仍然返回 true**。
新增的存活探针（UI 线程定期向钩子线程 `PostThreadMessage(WM_NULL)`，下一轮看它有没有被处理）
正是为了覆盖这一格：原来的看门狗只在「慢回调增长」时重建，而线程彻底卡死时连慢回调都不增长。

**判据不能只往一个方向放宽。** `ForegroundGateTests` 里同时锁着两条相反的断言：
`RealOtherApp_IsForeign_MustNotBeTolerated`（切到 Notepad/Chrome 时必须拒绝，
否则会在别的应用里吞键）和 `ShellWindowsWithoutTitle_AreTransient`（切换器必须放行）。
区分点选的是「有没有标题」而不是「属不属于 explorer」——
资源管理器的文件夹窗口和 Alt+Tab 切换器同属 explorer 进程，只有前者有标题。

端到端验证脚本是 `tools/gate-selftest.ps1`：它自己注入 Ctrl+Alt+C（必须带**扫描码**，
只给 VK 的话 `SendInput` 会返回成功但 `GetAsyncKeyState` 不认修饰键，测试会假绿），
再从插件自己的日志里读判决，并核对形状坐标是否真的移动。
三个场景：前台是 PowerPoint 时命中并执行、**Alt+Tab 走了再回来之后仍然命中并执行**、
前台是 Notepad 时原样放行。

### 6.4 「装好了、选项卡在、快捷键一个都不响应」：初始化只挂在 OnStartupComplete 上

MSI 发到另一台机器（家庭电脑，Office 同为 16.0 C2R x64）安装后，日志停在这里：

```text
22:05:00.976 Bootstrap - 基目录：C:\Program Files\PPTShortcutMaster，宿主进程：POWERPNT（PID 22380）
22:05:00.980 AddIn   - OnConnection, mode=ext_cm_AfterStartup      ← 不是 ext_cm_Startup
22:05:00.981 AddIn   - GetCustomUI 返回 3095 字节功能区 XML
22:05:00.991 AddIn   - 功能区已加载，IRibbonUI 可用
（之后再无 Core - 命令库加载完成 / Hook - 键盘钩子已安装 / Dispatch - 快捷键引擎已启动）
22:05:41 诊断信息：PowerPoint：未连接 / 调度器未启动
```

同一份 DLL 在开发机上却是完整的 `OnConnection, mode=ext_cm_Startup` → `OnStartupComplete` →
命令库 → 钩子 → 引擎。**差别不在安装包，在 Office 用哪种方式连接了加载项。**

规格与旧实现都假设「Office 一定会在 OnConnection 之后调 OnStartupComplete」。这个假设只对
`ext_cm_Startup`（随 PowerPoint 启动而加载）成立。Office 在启动完成之后才连接加载项时——
常见触发条件：安装 MSI 时 PowerPoint 正开着、加载项曾被 Resiliency 禁用后又被手动勾选、
通过 `COMAddIns.Item(...).Connect = true` 或加载项对话框临时启用、C2R 的延迟加载优化——
回调序列是 `OnConnection(ext_cm_AfterStartup)` 然后**没有** `OnStartupComplete`。

于是形成一个特别难查的状态：`OnConnection` 成功、`GetCustomUI` 成功、选项卡正常显示，
但命令库、键盘钩子、UI 线程调度器一个都没建。插件界面是活的，功能是死的，
**日志里没有任何一条错误**——和本章 §6.1 那次 GUID 事故属于同一类"静默半成功"。

修法是让初始化不依赖某一条回调：

- `Connect.NeedsSelfInitialize(mode)`：除 `ext_cm_Startup` 外全部返回 true，
  `OnConnection` 里直接初始化（该判据由 `ConnectLifecycleTests` 对六种枚举值逐一锁死）。
- `EnsureInitialized(trigger)` 幂等，`OnConnection` / `OnStartupComplete` / `OnAddInsUpdate`
  / 功能区每个按钮都会调它。**功能区点击因此成为自愈路径**：万一所有自动触发都没命中，
  用户点一下按钮引擎就起来了。
- 加载报告与诊断里新增「连接方式」和「初始化」两行；状态标签在 `_core == null` 时显示
  `⚠ 未初始化（ext_cm_AfterStartup）— 点一下本选项卡的按钮即可修复`，
  不再是一句没有指向的「未初始化」。
- `ext_cm_Startup` 仍然等 `OnStartupComplete`：启动期 Application 对象模型尚未就绪，
  提前建 COM 会话反而不稳。

本机复现方法（值得记下来，这是唯一能主动制造该条件的办法）：把 `LoadBehavior` 设成 8
（按需加载），启动 PowerPoint——此时插件完全不加载，日志零行；再从外部把加载项挂上去：

```powershell
powershell -ExecutionPolicy Bypass -File tools\rotconnect.ps1 -Connect
```

**不要**照抄网上一行式的 `$app = [Activator]::CreateInstance(...)` /
`[Marshal]::GetActiveObject('PowerPoint.Application')`——在本机这两条都跑不通，而且
失败原因跟插件无关：

- `HKLM\Software\Classes\PowerPoint.Application\CLSID` 的 ACL 拒绝了读取
  （`Requested registry access is not allowed`），.NET 在查 ROT **之前**就要先把 ProgID
  换成 CLSID，于是 `CO_E_CLASSSTRING`；按 CLSID 直接 `CreateInstance` 也是
  `REGDB_E_CLASSNOTREG`（同样要读被挡的那一侧）。
- `ole32!GetActiveObject` 在 Win10 19045 上**不按名字导出**（只导出
  `GetActiveObjectExt`），P/Invoke 会报找不到入口点；解析导出表可知 78 号是
  `CoDeactivateObject`，所以「GetActiveObject = 序数 78」这个流传的说法在这里也是错的。

`tools\rotconnect.ps1` 走 `GetRunningObjectTable`（按名字导出，226 号）+ mscorlib 自带的
`ComTypes.IRunningObjectTable / IEnumMoniker / IMoniker`，完全不碰注册表，再用
`COMAddIns` 与 `Presentations` 两个成员同时可得来认定那是 PowerPoint——不依赖
moniker 显示名，也不依赖任何从记忆里抄的 GUID。

日志随即出现 `OnConnection, mode=ext_cm_AfterStartup` → `初始化开始，触发点：OnConnection/ext_cm_AfterStartup`
→ 命令库 302 条 → 键盘钩子已安装 → 快捷键引擎已启动。修复前正是断在 `OnConnection` 那一行。
在该状态下再跑 `tools\gate-selftest.ps1`，三个场景 3/3 PASS（见 §6.3），说明晚加载不只是
「界面活下来」，功能链也是完整的。

顺带一条与发布相关的实测结论：`LoadBehavior=8` **不等于**「延迟加载」，而是「不主动加载」。
安装包必须写 3，`register.ps1` / MSI 都写 3；排查时看到 8 说明有人手动改过或装的时候 PowerPoint 在跑。

### 6.5 只写 64 位注册表视图：32 位 Office 上「装了但根本看不见」

排查「怎么让别人在任何电脑、任何 PowerPoint 版本都能装」时，用 `System32` 与 `SysWOW64`
两个 PowerShell 分别读同一批键（`tools\archview.ps1`，它自己会再拉一个 32 位子进程，
避免两次手工结果不一致），量出来的分工是这样的：

| 键 | 位数之间 | 只写一侧的后果 |
| :--- | :--- | :--- |
| `Software\Classes\<ProgID>` | 共享 | 无影响，写一遍即可 |
| `Software\Classes\CLSID\{guid}` | **分开**（32 位读 `Classes\WOW6432Node\CLSID`） | 32 位 Office 解析得到 CLSID 却查不到实现 → `CO_E_CLASSSTRING`；对话框里看得见、勾上了、不加载 |
| `HKLM\...\Office\PowerPoint\Addins\<ProgId>` | **分开** | 32 位 Office 的加载项列表里**连这一项都不出现** |
| `HKCU\...\Office\PowerPoint\Addins\<ProgId>` | 共享 | 每用户注册不需要第二份 |

注意第三行和第四行的区别：**hive 不同，行为就不同**。所以「用 HKCU 就自动跨位数」是错的，
「用 HKLM 就一定要写两遍」才是对的；而 CLSID 那一行无论 HKCU 还是 HKLM 都必须写两遍。

先前 1.0.0–1.0.2 的 MSI 与 `register.ps1` 只写原生视图，因此整个包实际上只能服务 64 位
Office——这一点当时只写在注释里（「若要支持 32 位 Office，需要另出一个 x86 包并写
WOW6432Node」），既不准确也不是必须的：**同一个 x64 包补两条 32 位视图记录就够了**，
不需要第二个下载文件。对照本机已装的其他插件可以确认这就是业界做法：iSlide
（`HKCU\...\Classes\CLSID\{2B92539D-…}` 与 `…\WOW6432Node\CLSID\{2B92539D-…}` 各一份）、
口袋助手（HKLM 同样两份）、Adobe PDFMaker（`Office\PowerPoint\Addins\PDFMaker.OfficeAddin`
在两个视图里各一份）。它们的 `InprocServer32` 都写裸 `mscoree.dll`；我们写
`%Windir%\System32\mscoree.dll` 绝对路径，靠 WOW64 文件系统重定向在 32 位进程里落到
`SysWOW64\mscoree.dll`，两种位数同样成立。

实现上刻意**不**在 64 位组件里手写 `WOW6432Node` 字面路径——安装引擎会对 Classes 路径做
二次处理，那种写法不可靠。改用一个 `Bitness="always32"` 的组件（`RegClsid32`、
`RegAddin32`），路径照写 `Software\Classes\CLSID\...` 与
`Software\Microsoft\Office\PowerPoint\Addins\...`，由引擎负责落到 32 位视图。
校验办法很直接：`installer\inspect-msi.ps1` 里看这两个组件的 `Component` 属性——
带 0x100（`msicomponentAttribute64BitDllRegistration`，即 256/260）的走 64 位视图，
值是 4 的走 32 位视图。

`unregister.ps1` 与 MSI 卸载都要把 32 位视图那份一起删掉：残留的话，32 位 Office 仍能把
ProgID 解析成一个指向已消失 DLL 的 CLSID，症状从「干净地没有」变成「加载失败」，更难查。

顺带修掉一处同类事故：`msiexec /x {GUID}` 在 PowerShell 里会被解析成**脚本块**，命令静默不
执行却返回 0。当时以为卸载测过了，实际旧产品还在，两套同名组件互相引用计数，键一个都没删
干净。必须写成 `msiexec /x "{GUID}"`。这条正是 §6.2 那一类「看起来显然、实际静默失效」。

### 6.6 脚本里的中文字面量在断言里静默失效（两个已发布的工具都中招）

`tools\*.ps1` 必须纯 ASCII——PowerShell 5.1 读无 BOM 脚本用的是系统 ANSI 代码页，
zh-CN 上是 GBK。UTF-8 写下的中文字面量被按 GBK 解码成一串乱码，于是**匹配不到**用 UTF-8
写的日志。这条规则项目早就写在脚本头里，但 12 月 7 日复查时仍有两个脚本在**断言用的正则**里
写了中文：

- `tools\doctor.ps1`：`'keyboard|Keyboard|钩子'`。日志里的钩子行是
  `[INFO] Hook - 键盘钩子已安装`，一个 ASCII 候选都对不上，所以 `hook lines` 恒为 0，
  这一节从来没有输出过。改成 `'\]\s*Hook\s+-|Keyboard|\[verdict='` 之后同一份日志报出 62 行。
- `tools\verify.ps1`：`'GetCustomUI|功能区已加载'` 与 `'初始化完成|OnStartupComplete'`。
  前者侥幸还有 ASCII 候选撑着；后者在 1.0.2 的生命周期修复之后**真的坏了**——晚加载的
  插件是从 `OnConnection/ext_cm_AfterStartup` 初始化的，日志里根本不会出现
  `OnStartupComplete`，于是这一项静默跳过（原来那行连 `else` 都没有，缺证据也报成功）。

两个教训叠在一起：

1. 断言里的匹配串**只能用 ASCII**，或者用日志里刻意留的 ASCII 标记（`[verdict=Foreign]`
   就是为这个才加的）。
2. 检查项缺证据时必须显式 `Fail`。`foreach ($l in $started) { Ok ... }` 这种「有就报、
   没有就沉默」的写法，等于把一个断言伪装成一条日志。

现在 `verify.ps1` 用 `OnStartupComplete|\(thread=\d+,\s*hook=0x` 作为「引擎真的起来了」的
判据（钩子安装是真正在意的结果），匹配不到就 `Fail`。仓库里有一条现成的复查命令：

```powershell
Get-ChildItem -Recurse -Filter *.ps1 tools, installer |
  ForEach-Object { $n = @([IO.File]::ReadAllBytes($_.FullName) | Where-Object { $_ -gt 127 }).Count
                   if ($n) { "$($_.Name): $n 个非 ASCII 字节" } }
```

（`.wxs` 与 `.props` 不在此列：它们由 WiX 工具链和 MSBuild 按 UTF-8 读，中文注释是安全的。）

### 6.7 「装了、开着、一个按键都收不到」：钩子回调里的一次跨线程 SendMessage

家庭电脑（另一台机器，PowerPoint 16.0 build 20625 与 4588 两套 Office）装上 1.0.3 之后的现象：

```text
键盘钩子已安装 (thread=23928, hook=0x20DA0BFF)
按键统计：keydown 0（修饰键 0、注入被忽略 0），已拦截 0，慢回调 0，最大回调耗时 0ms
钩子线程：最后泵消息 29547ms 前，最近探针发出于 29547ms 前
前台闸门：本宿主 1，易失窗口 0，其他程序 0，设置窗口 10，空句柄 0
```

先说这两行数字放在一起意味着什么。**同一份诊断里，静态计数与实例计数对不上**：
`ForegroundWatcher._ownUiCount` 是静态字段，只在 `Check()` 的 `BlockedByOwnUi` 分支自增，
而 `Check()` 只有一个调用点——`ShortcutDispatcher.OnKey`，即钩子回调；
`KeyboardHookService.KeyDownCount` 是实例字段，在 `ProcessKey` 里对**每一次** key-down
自增，位置在闸门之前。同一次回调必然让两者一起加。所以
「设置窗口 10 / keydown 0」在这一个实例里**不可能同时成立**，它说明那个进程里存在
**第二个 `Connect` 实例**（→ 第二个 `ShortcutDispatcher` → 第二个钩子），
而诊断面板显示的是没有收到按键的那一个。1.0.3 没有任何日志能看出这件事，
因此 1.0.4 把实例数直接打出来（`Connect 实例已创建…本进程第 N 个`、
`本进程第 N 次初始化`、诊断里的「实例：x / y」，正常恒为 1 / 1）。

#### 静默摘钩：为什么本机好、别的机器全哑

关键嫌疑是 1.0.2 修前台闸门时**自己引进**的一次阻塞调用。§6.3 为了让
「explorer 的临时窗口」和「用户真的切到资源管理器」可区分，在闸门里加了读标题：

```csharp
NativeMethods.GetWindowTextLength(hwnd) > 0        // 旧代码，ForegroundWatcher.SafeHasTitle
```

`GetWindowTextLength` 对**属于别的线程/进程**的窗口是同步 `SendMessage(WM_GETTEXTLENGTH)`，
会一直等到那个线程处理完。而它跑在 `WH_KEYBOARD_LL` 回调里。低级钩子的回调有
`LowLevelHooksTimeout`（默认约 300ms，新版 Windows 已不提供可配项，本机注册表里查不到该值），
**超时 Windows 直接摘掉这个钩子，且不通知进程**。摘掉之后：

- `_hook` 仍是非空旧句柄 → `IsRunning` 继续回答「运行中」；
- 钩子线程照常泵消息 → 存活探针照常应答，`ProbeLiveness()` 看不出问题；
- `慢回调` / `最大回调耗时` 只在回调**返回**后才记账，被摘那一次往往没返回，所以是 0。

三条健康信号全绿、`keydown` 恒为 0——正是现场那份诊断。开发机上同一行代码没事，
是因为本机 explorer 空闲、`WM_GETTEXTLENGTH` 几微秒就回来；家庭电脑上有输入法、
安全软件、壳层扩展，explorer 的 UI 线程在切窗口那一刻经常是忙的，一次超时就永久哑掉。
这也是「只有本台电脑正常」最典型的一种成因：**不是功能差异，是回调里对第三方线程的
隐式等待，赌的是那台机器上那个线程够快。**

#### 改了什么

1. **钩子回调里不许有无限等待。** 换成带超时的发送，并把「读不到」与「没有标题」区分开：
   `NativeMethods.SendMessageTimeout(hwnd, WM_GETTEXTLENGTH, …, SMTO_ABORTIFHUNG, 20ms, out res)`，
   返回三态 `TitleKnown`（1/0/-1）。`Classify` 只在 `== 0` 时按易失窗口宽容；
   `-1` 落到类名清单那条判据上（类名判据不需要问任何别的线程）。
   顺手把 `GetWindowTextLength` 从 `NativeMethods` **删掉**，并由
   `HookPathDoesNotUseTheBlockingWindowTextLengthApi` 锁住——防止以后有人觉得
   「用现成的更短」而把坑填回来。预算 20ms 由 `TitleProbeBudget_IsFarBelowTheSystemHookTimeout`
   钉住（必须远小于 300ms）。
2. **让静默摘钩变得可检测、可自愈。** 在**同一个钩子线程**上再装一个哨兵钩子，
   回调只有一次 `Interlocked++` 和一次 `CallNextHookEx`，永远不会超时，因此它代表
   「这台机器此刻能不能把按键交给本进程的低级钩子」。两者一比即分三种情况：
   `主 << 哨兵` → 主钩子被摘，`ProbeLiveness()` 返回 false，看门狗自动重挂并在日志里写明原因；
   两者同步增长 → 正常；两者都为 0 → 按键根本没进到这个进程（别的程序在链路更前面吞掉了），
   这句话说进诊断，不再让人误以为是插件判定出错。
   **刻意没有用「注入一个测试键」来自检**：那会在用户正在输入的窗口里凭空产生一次按键，
   而哨兵只要用户按一下键就能给出同样确定的结论。
3. 诊断面板新增「按键交付」一行，把上面三种情况直接写成人话；健康检查日志按
   「线程卡死」与「主钩子被摘」分别措辞。

> 前提里能本地验证的部分已经验了：同一个线程上先后装两个 `WH_KEYBOARD_LL` 钩子，注入一次
> F16（`sizeof(INPUT)` = 40，`SendInput` 返回 2），**两个回调各被调用 2 次**——链确实会走到
> 每一个钩子，哨兵不会因为主钩子在同一线程上而被顺带跳过。
> 仍然只能交给现场验证的是另一半：「主钩子超时被摘除时，哨兵是否继续被调用」。
> 这需要一次真的超过 `LowLevelHooksTimeout` 的回调，本机 explorer 太快，造不出来。
> 1.0.4 的诊断「按键交付」行会把答案打出来：若出现「主 0 / 哨兵 N」，前提成立且已自动重挂；
> 若两者同时归零，说明摘除是按线程/进程粒度发生的，那时判据要改成「重装整个钩子线程」而不是
> 「重装一个钩子」——这句话写在这里，是为了现场看到结果时不用重新推一遍。

### 6.8 诊断面板会骗自己：两处只在现场暴露的观测缺陷

本机 1.0.4 的日志把 §6.7 的前提**推翻**了一半——按键是收到的：

```text
按键统计：keydown 402（其中修饰键 284、注入被忽略 0），已拦截 0，最大回调耗时 5ms
按键交付：正常：主钩子 402 / 哨兵 402
前台闸门：本宿主 1，易失窗口 0，其他程序 118，设置窗口 1，空句柄 0
```

主钩子与哨兵**逐次相等**，说明这台机器上根本没有发生静默摘钩；118 次非修饰键全部判
`Foreign`，每次点名的都是真实存在的前台窗口（VS Code 的 `Chrome_WidgetWin_1`、`EVERYTHING`、
Excel 的 `XLMAIN`、`Qt51514QWindowIcon`、锁屏的 `Windows.UI.Core.CoreWindow`）。
也就是说：插件在本机工作正常，是**按键那一刻焦点不在 PowerPoint**。

但这个结论差一点被我自己的观测工具带偏，两个坑都记下来：

**一、诊断按钮会给自己的计数加一。** `DescribeForeground()` 调的是 `Check()`，而 `Check()`
除了给 `_hostCount` / `_foreignCount` 记账，还会把 `_lastHostTick` 拨到当下。于是：

- 那份日志里的「本宿主 1」**不是按键**，就是「点了一下诊断」——把它当成
  「至少有一次按键命中了 PowerPoint」会直接导出相反结论；
- 更实的功能性后果：点完诊断的 1.5 秒宽限期内，切到别处的按键会被误认为仍在
  PowerPoint 里而放行。

修法：把采样+分类抽成不计账的 `Sample()`，`Check()` 在它上面记账，
`DescribeForeground()` 走 `PeekVerdict()`（`ownHost` 由同样的宽限规则就地算出）。
原则：**观测接口不得改变被观测的计数**，否则面板上没有一个数字可信。

**二、哨兵计数被单方面清零，会让哨兵在最需要它的第二轮失效。**
`Start()` 里我重置了 `SentinelKeyDownCount`，却没重置单调累计的 `KeyDownCount`。
一旦看门狗因慢回调或探针无应答而重挂钩子，主计数就凭空领先重挂之前收到的按键数，
而判据是 `主 + 余量 < 哨兵`——**之后再真的被摘除，永远测不出来**。
修法：两个计数同口径、都单调，不在 `Start()` 里清任何一个。

顺带一条读数常识（省得下次误判频率）：`按键未进入匹配` 走 `NoteIgnoredKey`，
**同一原因 5 秒只写一行**（`ShortcutDispatcher.cs`），且去重键不含窗口细节。
所以日志里那种整齐的五秒间隔是限流，不是按键节奏；真实次数只看 `keydown`。

> 版本账：`dist\PPTShortcutMaster-1.0.4.0-x64.msi` 是**这两处修复之前**构建的。
> 带修复的构建是 1.0.5，需要重跑 `installer\build-installer.ps1 -Version 1.0.5`
> 才能出包（本仓库当时正被 auto mode 的分类器故障挡住，未能编译验证）。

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

`tests/PPTShortcutMaster.Core.Tests`，203 个测试，全部通过（Debug 与 Release 各跑一遍）。

**覆盖到**：

- 快捷键解析与规范化：大小写/别名/空格分隔、修饰键顺序归一、`Ctrl+:` ≡ `Ctrl+Shift+;`、`Ctrl++` 不被误判为 Shift+等号、非法输入
- 匹配引擎：命中/未绑定/暂停/非前台/模态/快照过期/上下文不符/形状数量不足/Unverified/Unsupported/未知命令 ID/key-up 忽略
- 冲突检测：内部重复、等价拼写也算重复、编辑自身不算冲突、原生快捷键警告与确认后消失、Windows 保留组合、输入法组合、无修饰键拒绝、`allowSingleKeyShortcuts` 开/关
- **前台闸门分类**（`ForegroundGateTests`，见 §6.3）：本进程 / 设置窗口优先 / 空句柄 / 不可见窗口 /
  explorer 切换器（按类名与按「壳层进程 + 无标题」两条独立判据）/ 真实外部应用必须判 Foreign /
  未知与空类名不得变成易失；宽限期的 0 值、从未确认、边界内与边界外、`TickCount` 回绕；
  配对吞键的未挂起、新鲜、过期、回绕
- JSON：解析/写出/往返、字段顺序稳定、中文不转义、控制字符转义、畸形输入报错、类型不符时容错回退
- 配置持久化：设置与方案往返、越界值钳制、损坏文件回退默认且不覆盖原文件、
  `profiles.json` 损坏时从 `shortcuts.json` 镜像恢复、非法绑定保留并标记、备份滚动清理、原子写不留 `.tmp`、导出导入（导入重新生成绑定 ID）
- 命令库一致性：候选数达标、无重复 ID、分类已登记、中英文名齐全、
  **Mso 命令出厂必须是 Unverified**（防止谎报验证状态）、Interop/Custom 必须是 Verified、
  每条 Mso 都有候选且首选 commandId 在候选中、执行器覆盖每个非 Mso 命令、§6 的 12 个命令齐全、
  默认方案每条绑定都指向存在的可绑定命令、默认方案无内部冲突、默认键位不撞已知原生快捷键
- COM 契约：接口 GUID / `InterfaceIsDual` / DispId / 参数封送**逐项对照本机官方 PIA**（§6.1、§6.2）、
  真造一个 CCW 出来 `QueryInterface`、Ribbon.xml 每个回调名都能在 `Connect` 上找到
- 搜索：中文名/英文名/ID/关键词/分类/无匹配/空查询

**没覆盖到**（都需要真实 PowerPoint）：

- 任何 COM 调用：`ExecuteMso`、`GetEnabledMso`、`ShapeRange.Align`、几何计算的实际效果
  → 部分由 `tools/gate-selftest.ps1` 顶上：它注入 `Ctrl+Alt+C` 并核对形状 `Left` 真的变成居中值，
  所以「钩子 → 匹配 → 投递 UI 线程 → 执行 → 几何生效」这一条链是自动验证过的
- 键盘钩子的真实安装与拦截（同上，由 gate-selftest 覆盖到「能收到、能拦下、能执行」这一层）
- 前台窗口/模态对话框判定的**真实 Win32 行为**：单测锁的是分类逻辑，
  「Windows 在这些时刻实际把前台交给哪个窗口」靠 `tools/keyprobe.ps1` 的外部钩子实测
- COM 加载项能否被 PowerPoint 加载、Ribbon 是否显示、回调是否触发（`tools/verify.ps1`）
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
