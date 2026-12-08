# 发布兼容性方案：怎么让它在别人的电脑、别的 PowerPoint 版本上也能用

日期：2026-12-07。起因是家里那台电脑装完只出现选项卡、快捷键一条都不响应。
本文的每条断言都标了它是**实测**还是**推断**——这个项目吃过太多次「看起来显然、
实际静默失效」的亏，所以能验证的都在这里验证过。

---

## 1. 家里那台的「半加载」：根因、修复、复现

### 1.1 症状与断点

家里的启动日志停在这里：

```text
OnConnection, mode=ext_cm_AfterStartup
GetCustomUI 返回 3095 字节功能区 XML
功能区已加载，IRibbonUI 可用
（之后再无 命令库加载完成 / 键盘钩子已安装 / 快捷键引擎已启动）
```

选项卡在、日志干净、快捷键全灭。因为 `Initialize()` 只挂在 `OnStartupComplete` 上，
而 **Office 只在 `ext_cm_Startup` 时才调 `OnStartupComplete`**（官方语义，微软文档写的
就是 "only called if the add-in was loaded at startup"）。`ext_cm_AfterStartup` 之后
`OnStartupComplete` 永远不会来。

为什么会走到 `AfterStartup`：MSI 装完时 PowerPoint 已经开着、用户在「COM 加载项」里
手动勾上、或者曾被 Office 降级后又启用——都算「启动之后才连接」。这是**换台电脑才出现**
的典型条件，本机当时恰好每次都是启动期加载，所以一直看不出来。

### 1.2 修复

`Connect.cs` 不再依赖单一回调，改成三个入口 + 一次上锁的初始化：

| 成员 | 作用 |
| :--- | :--- |
| `NeedsSelfInitialize(mode)` | `mode != ext_cm_Startup` 为真——这五种 Office 都不会再调 `OnStartupComplete` |
| `EnsureInitialized(trigger)` | `_started` 快路径 + `lock` 双检；`_application` 还没就绪就推迟并记日志；`_tornDown` 之后不再复活 |
| `EnsureReady(what)` | 功能区按钮的兜底：即使所有回调都错过，点一下按钮就把引擎拉起来 |

调用点：`OnConnection`（非启动期）、`OnStartupComplete`、`OnAddInsUpdate`（非启动期）、
以及六个功能区按钮。

**踩过的坑**：第一版把 `OnAddInsUpdate` 无条件接上，结果实测回调顺序是
`OnConnection → OnAddInsUpdate → OnStartupComplete`，启动期从 `OnAddInsUpdate` 抢跑初始化，
PowerPoint 的对象模型还没就绪，风险是 Office 侧异常→静默禁用。所以 `OnAddInsUpdate` 里
必须用 `_connectModeValue` 再判一次，启动期老老实实等 `OnStartupComplete`。

### 1.3 复现与验证（本机实测）

两条路径都在最终代码上跑通，日志为证：

```text
A. 正常启动（LoadBehavior=3）
   OnConnection, mode=ext_cm_Startup
   初始化开始，触发点：OnStartupComplete，connect mode=ext_cm_Startup
   命令库加载完成：共 302 条 → 键盘钩子已安装 → 初始化完成
   「初始化开始」出现 1 次（不是从 OnAddInsUpdate 抢跑）

B. 启动之后再连接（LoadBehavior=8 + COMAddIns.Connect=$true）
   OnConnection, mode=ext_cm_AfterStartup
   初始化开始，触发点：OnConnection/ext_cm_AfterStartup
   命令库加载完成 → 键盘钩子已安装 → 快捷键引擎已启动 → 功能区已加载
   （全程没有 OnStartupComplete —— 这正是修复前断掉的那一环）

C. 断开再连上（OnDisconnection/ext_dm_UserClosed → 重新激活）
   钩子释放 → 引擎停止 → 卸载完成 → 新实例 → 完整初始化链
```

B/C 状态下跑 `tools\gate-selftest.ps1`：**3/3 PASS**，前台闸门与命令执行都正常，
包括 Alt+Tab 离开再回来之后仍然响应。

单元测试：`ConnectLifecycleTests.cs` 锁住六种 `ext_ConnectMode` 的判定、枚举数值
（判据是 `!= ext_cm_Startup`，数值抄错会整体反向失效）以及 `ext_ConnectMode` 的
`ComVisible`，共 216 条测试全绿。

### 1.4 `tools\rotconnect.ps1` 为什么存在

要在本机把加载项「启动之后再连上」，得能从外部拿到 `PowerPoint.Application`。这台机器上有两道墙：

1. `Marshal::GetActiveObject('PowerPoint.Application')` → `CO_E_CLASSSTRING`。
   .NET 先查注册表把 ProgID 换成 CLSID，而本机 `HKLM\Software\Classes\PowerPoint.Application\CLSID`
   被 ACL 挡了（`Requested registry access is not allowed`）。查询在碰到 ROT 之前就死了。
2. 直接 P/Invoke `ole32!GetActiveObject` → 找不到入口点。Win10 19045 的 ole32 **不按名字导出**
   `GetActiveObject`（只导出 `GetActiveObjectExt`）。顺手否掉一个流传很广的说法：它不是 78 号
   序数——解析导出表后 78 是 `CoDeactivateObject`。

可行做法是 `GetRunningObjectTable`（按名字导出，226 号）+ mscorlib 自带的
`System.Runtime.InteropServices.ComTypes.IRunningObjectTable / IEnumMoniker / IMoniker`
（用 BCL 的声明，不从记忆里抄 GUID），再用 `COMAddIns` + `Presentations` 双重鸭子类型
认定那是 PowerPoint。

> 顺带一条踩坑记录：.NET 反射在 `System.__ComObject` 上**看不见** IDispatch 成员，
> `GetProperty('COMAddIns')` 恒为 null。筛选必须在 PowerShell 侧做。

---

## 2. 位与视图：32 位 Office 此前根本装不上（本次发现并修掉）

这是「其他电脑不能用」最大的一个原因，而且**完全静默**。

### 2.1 三条规则，都是实测的

| 键 | 是否按位数分开 | 后果 |
| :--- | :--- | :--- |
| `...\Classes\<ProgID>` | **共享**，两个位数读同一份 | 写一遍就够 |
| `...\Classes\CLSID\{guid}` | **分开**（32 位读 `Classes\WOW6432Node\CLSID`） | 只写 64 位 → 32 位 Office 解析得到 CLSID 却查不到实现，`CO_E_CLASSSTRING`；对话框里**看得见、勾上了、不加载** |
| `HKLM\...\Office\PowerPoint\Addins\<ProgId>` | **分开** | 只写 64 位 → 32 位 Office 的加载项列表里**根本不出现这一项** |
| `HKCU\...\Office\PowerPoint\Addins\<ProgId>` | 共享 | 每用户注册不需要写第二份 |

对拍方法：同一段探测脚本，分别用 `System32` 和 `SysWOW64` 的 PowerShell 跑
（`tools\archview.ps1`，它自己会再拉一个 32 位子进程，避免手抄两次结果）。

对照对象（本机已装的其他插件）：

* iSlide：`HKCU\Software\Classes\iSlideTools.Public` 一份；`HKCU\...\Classes\CLSID\{2B92539D-…}`
  与 `HKCU\...\Classes\WOW6432Node\CLSID\{2B92539D-…}` **两份**；`InprocServer32` 写的是裸 `mscoree.dll`。
* 口袋助手（LvyhTools）：`HKLM\...\Classes\CLSID\{A8589603-…}` 两份，同样是裸 `mscoree.dll`。
* Adobe PDFMaker（原生、每机器）：`HKLM\...\Office\PowerPoint\Addins\PDFMaker.OfficeAddin`
  在原生视图和 `WOW6432Node` 下**各有一份**——证明加载项键需要写两遍不是可选项。

### 2.2 改了什么

* `installer\PPTShortcutMaster.wxs`：新增两个 `Bitness="always32"` 组件
  （`RegClsid32`、`RegAddin32`），路径照写不带 `WOW6432Node` 的原样，交给安装引擎落到 32 位视图。
  （在 64 位组件里手写 `WOW6432Node` 字面路径会被引擎二次处理，所以不用那种写法。）
* `tools\register.ps1`：`HKCU\Software\Classes\CLSID\{guid}` 与
  `HKCU\Software\Classes\WOW6432Node\CLSID\{guid}` 都写。HKCU 的加载项键不用写两遍。
* `tools\unregister.ps1`：连带删掉 `WOW6432Node` 那份，否则卸载后 32 位 Office 仍解析得到
  CLSID，只是指向一个已经不存在的 DLL——变成加载失败而不是干净消失。
* `tools\doctor.ps1`：新增两项检查——32 位 CLSID 视图在不在、两个视图里的 `Assembly`
  版本是否一致；以及 HKLM 存在加载项键时 `WOW6432Node` 下有没有对应项。
* `tools\archview.ps1`：新增，专做位数视图对拍，带一个 iSlide 的阳性对照（对照失败就
  不信任本次输出）。

### 2.3 1.0.3 装机实测（本机，64 位 Windows + 64 位 Office）

```text
HKLM WOW6432Node\Classes\CLSID\{...}\InprocServer32 = C:\WINDOWS\system32\mscoree.dll
HKLM WOW6432Node\Office\PowerPoint\Addins\...       LoadBehavior = 3

32 位进程视角：HKLM ProgID->CLSID VISIBLE / HKLM WOW6432Node\CLSID VISIBLE / HKLM add-in key VISIBLE
64 位进程视角：同上三条全部 VISIBLE
（iSlide 阳性对照也 VISIBLE，说明探测本身可信）
```

启动 PowerPoint 后加载的是包内文件，且触发点正确：

```text
Bootstrap - 插件引导完成，基目录：c:\Program Files\PPTShortcutMaster，宿主进程：POWERPNT
OnConnection, mode=ext_cm_Startup
初始化开始，触发点：OnStartupComplete，connect mode=ext_cm_Startup
命令库加载完成：共 302 条 → 键盘钩子已安装 → 快捷键引擎已启动 → 功能区已加载
```

`msiexec /x` / `msiexec /i` 的清理结果**不能凭退出码判断**：见下面 §2.4，本机就出现过
退出码 0 而键原封不动的情况。每用户一侧 `tools\unregister.ps1` 删 `WOW6432Node` 那份
已实测（输出里有 `Removed HKCU:\Software\Classes\WOW6432Node\CLSID\{...}`）；
MSI 侧两个 32 位视图组件的卸载清理，要在确认「旧产品真的被删掉」之后复测。

### 2.4 一个会骗人的测试方法：`msiexec /x {GUID}` 在 PowerShell 里是脚本块

```powershell
Start-Process powershell -Verb RunAs -ArgumentList '-Command',
    'msiexec /x {80434BD6-...} /qn; msiexec /i new.msi /qn'   # ← 大括号那段被当成 script block
```

PowerShell 把 `{...}` 解析成脚本块字面量，`/x` 根本没拿到产品码；后续 `; msiexec /i` 照常
执行，于是**旧产品还在、新产品又装了一份**：卸载列表里出现两条同名同版本 1.0.3.0，
两套组件 GUID 相同的产品互相引用计数，`/x <msi 路径>` 删掉其中一个之后另外那套的键
一个不少。我在这台机器上就是这么把「卸载已验证」写成假结论的，退出码全程是 0。

正确写法是把产品码作为**数组里的独立字符串元素**交给 `Start-Process`，中间那层
`powershell -Command '...'` 必须去掉（嵌套再解析会第二次踩同一个坑）：

```powershell
Start-Process msiexec -Verb RunAs -Wait -ArgumentList @(
    '/x','{80434BD6-...}','/qn','/l*v','unA.log')
```

判断卸载是否真的发生，只看两件事：`HKLM\Software\Microsoft\Windows\CurrentVersion\Uninstall`
里产品码还在不在，以及 `Program Files\PPTShortcutMaster` 与四处注册表键（两个视图 ×
CLSID / 加载项）是不是都没了。退出码不算证据。

按上面的写法删掉旧产品实测有效（`unA.log` 里出现「成功地完成了删除」，卸载列表只剩新
ProductCode），而且引用计数行为是对的：两个产品的同名组件（`RegProgId` / `RegClsid` /
`RegAddin` / `RegClsid32`）被删除后，仍拥有它们的新产品把那四处键**全部留住**
（`Classes\CLSID` 与 `WOW6432Node\CLSID` 都在，两个视图的 `LoadBehavior` 都是 3），
Program Files 也还在。随后启动 PowerPoint 依旧从包内加载。

> 遗留的一条没测：把**唯一**装着的产品卸干净时，`WOW6432Node` 两处会不会一起消失。
> 逻辑上 `RegClsid32` / `RegAddin32` 各自负责自己的键，风险低，但「卸载干净」这句话
> 在实测之前不该写。

---

## 3. 当前安装包的真实边界

下面是从 1.0.3 的 MSI 数据库里读出来的（`installer\inspect-msi.ps1`），不是推测：

| 项 | 值 | 含义 |
| :--- | :--- | :--- |
| `ALLUSERS` | `1`，`Scope=perMachine` | 必须提权 |
| `Directory` | `ProgramFiles64Folder` | 32 位 Windows 装不上（与 Office 位数无关） |
| `Component` 属性 | 文件类 256、64 位注册类 260、`RegClsid32`/`RegAddin32` 为 4 | 256=`msicomponentAttribute64BitDllRegistration`，4 无此位 → 落 32 位视图 |
| `LaunchCondition` | `NETFX48_RELEASE >= #528040` | 没装 .NET 4.8 直接拦住 |
| `Assembly` | `Version=1.0.3.0`（钉死） | 换 DLL 不重登记 → `REGDB_E_CLASSNOTREG` 静默失败 |
| `Wix4CloseApplication` | `POWERPNT.EXE` | 升级时经 Restart Manager 提示关闭 |
| 加载项键 | `Software\Microsoft\Office\PowerPoint\Addins`（无 `16.0`） | 与版本无关，2010–365 共用一把 |

---

## 4. 还会咬人的因素（按影响面排序）

1. **.NET Framework 4.8 硬条件**。Win10 1903+/Win11 自带；Win7、Win8.1、老 LTSC 没有。
   **已实测可以放宽**：把 `Directory.Build.props` 的 `TargetFramework` 改成 `net462`，
   整个解决方案编译通过（0 警告 0 错误），产物确实带
   `TargetFrameworkAttribute = .NETFramework,Version=v4.6.2`，216 条测试在 net462 下全绿。
   代码没有用到 4.7+ 才有的 API。切换还需要连带改三处写死的 `net48` 输出路径：
   `tools\register.ps1`、`installer\build-installer.ps1`、`tools\doctor.ps1`
   （都按 `bin\<配置>\net48\` 定位 DLL，漏改就会「注册了一个不存在的文件」）。
   收益是 Win7 SP1 + Office 2010/2013 这类机器也能装；代价是包里的 `Launch` 条件
   阈值要跟着降（4.6.2 对应 `Release >= 394802`，现值 528040 是 4.8 的下限——
   这两个数都取自微软的 .NET 版本检测 Release 表，不要凭印象改）。
   **默认仍是 net48**，要不要切等你定。
2. **Office 版本**。加载项登记与 Ribbon XML 走的是与版本无关的路径，2010–365 一把覆盖。
   真正的差异在**命令**：`CommandBars.ExecuteMso` 是 2010+ 才有的 API，2007 只能走对象模型
   那条路；`idMso` 是否存在也随版本/构建变化（命令库里 279 条标着 Unverified）。
   → 换机器后在**那台机器**上跑一次 CommandScanner，比照着拷数据库准。
3. **Office 的 Resiliency 黑名单**。加载崩过一次，Office 会写
   `HKCU\Software\Microsoft\Office\<ver>\PowerPoint\Resiliency\DisabledItems`，此后即使
   `LoadBehavior=3` 也不再加载。本机 iSlide 就停在 `LoadBehavior=2`（被降级过的痕迹）。
   被拉黑时插件**根本没被加载**，所以功能区里的自愈按钮救不了，只能外部清：
   `tools\register.ps1 -ClearResiliency`。安装包目前不清它（`DisabledItems` 是整个 PowerPoint
   共享的列表，删它会影响别的加载项；而且每机器安装提权时的 HKCU 未必是目标用户的）。
   → 写进装机说明，而不是塞进 MSI。
4. **`Assembly` 值钉死了程序集版本**。手工替换 DLL 而不重新登记，就会静默加载失败。
   所以任何「拷文件更新」的做法都必须跟着跑一次 `register.ps1`。
5. **没有代码签名**。从别处拷来的文件带 MOTW（「来自其他计算机」），首次运行可能撞
   SmartScreen。要么买证书，要么在说明里写清「属性→解除锁定」。
6. **配置不在包里**。映射存在 `%AppData%\PPTShortcutMaster\Config\`。想把设置带过去，
   拷 `shortcuts.json`、`profiles.json`、`settings.json` 三个文件。
7. **`ignoreInjectedKeys=true` 是默认值**。远程桌面/输入法/按键映射工具送进来的键会被忽略；
   反过来测试脚本注入的键也会被忽略。换机器排查前先确认这一项。
8. **低级钩子在别的机器上会被静默摘除**（这才是 1.0.3 到家里那台「一个按键都收不到」的主嫌）。
   闸门为了区分 explorer 的临时窗口和真的资源管理器窗口，会读一次窗口标题，而
   `GetWindowTextLength` 对别的线程的窗口是同步 `SendMessage`——它跑在 `WH_KEYBOARD_LL`
   回调里，一旦对方线程当时正忙（输入法、安全软件、壳层扩展都会让 explorer 变慢），
   超过 `LowLevelHooksTimeout`（约 300ms，新版 Windows 已不可配）Windows 就把钩子摘了，
   且**不通知进程**：句柄还在、线程还在泵消息、探针照常应答，`keydown` 永远是 0。
   本机 explorer 快，所以同一行代码在这台机器上永远不会出事——这就是「只有本台电脑正常」
   最典型的形状。1.0.4 的对策（带 20ms 超时的探测 + 哨兵钩子自动重挂 + 诊断里的
   「按键交付」行）见 [IMPLEMENTATION_NOTES §6.7](IMPLEMENTATION_NOTES.md)。
9. **同进程多实例**。诊断面板里静态计数（闸门）与实例计数（按键）对不上，说明
   PowerPoint 进程里加载了不止一份本插件，每份都有自己的钩子，看到的数字来自不同实例。
   1.0.4 起实例数会被直接打出来（正常恒为 1 / 1）。

---

## 5. 建议的发布形态

**主力：每用户（HKCU）安装包。** 这是 iSlide、口袋助手的选择。真正的收益只有一条：
**不弹 UAC**——家里、公司电脑上最容易卡住的一步就没了；装到 `%LOCALAPPDATA%`，
不需要管理员账号也能装给自己。

它**不会**自动解决位数问题：`HKCU\Software\Classes\CLSID` 和 HKLM 一样是按位数分开的
（实测见 §2.1），每用户包同样要写两份 CLSID。唯一省事的是加载项登记键——
`HKCU\...\Office\PowerPoint\Addins` 实测两个位数读同一份，不用写两遍。

**次要：每机器（HKLM）安装包**，用于机房、共用账号、需要「装了就是全员可用」的场景。
两个视图都得写：CLSID 与加载项登记各一份（1.0.3 已做，实测见 §2.3）。

**兜底：`tools\register.ps1`**。开发机、以及任何「不想装 MSI」的用户。功能与 MSI 完全一致，
只写 HKCU，现在也写两份 CLSID。

两种包都用同一个 `UpgradeCode`、同一套组件 GUID，靠 `ProductVersion` 递增来保证升级路径干净
（1.0.2 已经发到家里那台，所以这一版必须 ≥1.0.3，否则 `MajorUpgrade` 认不出来，会出现
两份并存的孤儿登记）。

---

## 6. 新机器验收清单

装完按顺序看，每一步都在 5 秒内能判断：

1. `powershell -ExecutionPolicy Bypass -File tools\doctor.ps1` —— 只读，不开 PowerPoint。
   现在会把「32 位视图」和「两个视图版本是否一致」一起报出来。
2. 功能区出现「快捷键」选项卡 → `OnConnection` + `GetCustomUI` 通了。
3. 状态标签是 `v1.0.3.0 | 监听中 | 方案 … | 启用 n/n`。若显示
   `⚠ 未初始化（…）`，点同排任意按钮即可自愈，并把日志发回来。
4. 日志里必须出现 `命令库加载完成` + `键盘钩子已安装` + `快捷键引擎已启动` 三行，
   少一行就是半加载。`初始化开始，触发点：…` 会直接说明是哪条路径。
5. 快捷键没反应时，**先看诊断里的「按键交付」行**（1.0.4 起）：
   * 「正常：主钩子 N / 哨兵 N」→ 按键进来了，问题在闸门或匹配，再看 `[verdict=…]`：
     `Foreign` 是真有别的程序在前台，`Transient` 是切窗瞬间的过渡窗口，`OwnUi` 是自家设置窗在挡。
   * 「主钩子已被系统静默摘除」→ 会被看门狗自动重挂；若反复出现，日志会告诉你重挂了几次。
   * 「主钩子 0 / 哨兵 0」且你确实按过键 → 按键根本没进到 PowerPoint 进程，
     是别的程序在钩子链路更前面吞掉了，与插件判定无关，重装也没用。
6. 诊断里的「实例」一行应为 `创建 1 个、完成初始化 1 个`。大于 1 说明同进程有多份钩子。
7. 命令报「未知命令 / 执行失败」→ 在**这台机器**上跑 CommandScanner，别信拷来的数据库。
