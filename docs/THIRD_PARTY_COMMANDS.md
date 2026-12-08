# 第三方插件命令怎么读、怎么绑定（2.0.1）

这是 2.0 最重要的问题：**本机安装的第三方插件，每个按钮对应的“命令参数”到底是什么，PPTSM 能不能直接读出来？**

结论先说：

> 第三方 Ribbon 按钮的 `onAction` 是插件私有回调，Office **没有公开 API** 能让另一个加载项按命令 ID 调用它。
> 但按钮的**控件 ID、显示名、所在选项卡**是可以读到的；执行时可以用 **UI Automation 点击按钮**，等价于用户用鼠标点一下。
> 2.0.1 新增的「扫描当前选项卡」就是做这件事。

---

## 1. 哪些东西读得到，哪些读不到

| 信息 | 能否读取 | 方式 |
| :--- | :--- | :--- |
| 插件 ProgID / FriendlyName / LoadBehavior | ✅ | 注册表 `Office\PowerPoint\Addins` |
| 插件 DLL / CodeBase 路径 | ✅ | CLSID `InprocServer32` |
| Ribbon 控件 `id`、`label`、`onAction` 名称 | ✅ | DLL 内嵌 `customUI` XML（iSlide、LvyhTools 都有） |
| 按钮在运行时的实际显示名 | ✅ | UI Automation（Office 会插入零宽字符，需要清理） |
| 按钮是否可见 / 是否可用 | ✅ | UI Automation |
| **按钮真正的业务参数 / 内部方法** | ❌ | 在插件私有代码里；XML 里通常只有一个通用 `onAction="OnActionExtra"`，真正参数由插件根据控件 ID 自己查表 |
| 按控件 ID 直接调用 `onAction` | ❌ | 不是 Office 命令，没有 `idMso`，`CommandBars.ExecuteMso` 不认 |

本机实测（2026-12-08）：

```text
iSlideTools.dll    10.08 MB   <customUI> 51 处   onAction 224 处
LvyhTools.DLL       1.01 MB   <customUI>  1 处   onAction 114 处
```

例如 iSlide 的 Ribbon XML：

```xml
<button id="RibbonButtonAbout"
        getLabel="GetLabelExtra"
        onAction="OnActionExtra" ... />
```

`RibbonButtonAbout` 是控件 ID，但 `OnActionExtra` 是所有按钮共用的回调；真正的“关于”逻辑在插件内部根据 `control.Id` 分支。**所以不能拿 `OnActionExtra` 去执行“关于”。**

---

## 2. PPTSM 2.0 支持的三条执行路径

| 路径 | 适用条件 | 入口 |
| :--- | :--- | :--- |
| **QAT KeyTip** | 按钮已加入 PowerPoint 快速访问工具栏，且知道 KeyTip | 命令管理器 → 添加 QAT 按钮 |
| **COM Automation** | 插件公开了 `COMAddIn.Object`，且方法可调用 | 命令管理器 → 添加 COM 命令 |
| **UI Automation（2.0.1 新增）** | 按钮显示在功能区里，当前可见 | 命令管理器 → 扫描当前选项卡 |

### 推荐顺序

1. 插件有公开 COM 对象 → 用 COM（最稳定，不依赖按钮显示）。
2. 按钮已经在 QAT → 用 QAT KeyTip。
3. 按钮只在功能区里 → 用 **UI Automation 扫描**。

---

## 3. UI Automation 扫描怎么用

1. 在 PowerPoint 里切到目标插件的选项卡，例如 **iSlide**、**LvyhTools(200523)**。
2. 打开「快捷键设置」→「外部命令（2.0）」。
3. 点 **「扫描当前选项卡」**。
4. 扫描结果会为每个可见按钮生成一条 `UIA 按钮` 命令，名称形如：
   ```text
   iSlide / 关于
   iSlide / 设置
   iSlide / 生成PPT
   ```
5. 选中命令 →「录入快捷键」→ 在「命令库与映射」页录入组合键 → 应用。
6. 之后按快捷键，PPTSM 会：
   - 选中对应选项卡；
   - 用 UI Automation 找到按钮；
   - 调用 `InvokePattern.Invoke()`，等价于鼠标点击。

### 实测结果

本机 iSlide 选项卡扫描到 **29 个可见按钮**；绑定 `Ctrl+Alt+F12` 到 `iSlide / 关于` 后，按键成功点击并打开“关于”对话框：

```text
Dispatch - 按键 Ctrl+Alt+F12：命中，已拦截并投递执行 uia.islide-22
UiaRibbon - 已通过 UIA 点击「iSlide / 关于」
Provider - 命令 uia.islide-22 由 uia 执行成功（865ms）
Dispatch - Ctrl+Alt+F12 → iSlide / 关于 : 成功（uia）
```

扫描时如果 PowerPoint 窗口太窄，后面的按钮会进溢出菜单；扫描会自动最大化窗口再读取，执行时找不到按钮也会先最大化重试。

### 静态 Ribbon 清单（查看隐藏控件/菜单项）

如果想知道插件 DLL 里到底定义了多少控件、控件 ID 是什么，用「插件 Ribbon 清单」：

1. 外部命令页 →「插件 Ribbon 清单」。
2. 工具会枚举本机 PowerPoint 加载项，读取 DLL 内嵌的 `customUI` XML。
3. 列表显示：插件、选项卡、组、控件 ID、类型、角色、显示名、功能说明、onAction、路径。
4. 可「导出 JSON」保存。

本机实测：

```text
插件 6 个 / 控件 250 条 / 错误 0 条
按钮 68、菜单 29、菜单项 136、Split 上半/下半各 4
iSlide Tools       86 条（含 SplitButton 拆分与子菜单）
LvyhTools         138 条（含菜单项）
Acrobat PDFMaker   16 条
PPT Shortcut Master 10 条
```

### SplitButton 上下半怎么显示

以 iSlide「设计工具」为例，Ribbon XML 里是一个 `RibbonSplitButtonDesignTools`；清单会拆成：

```text
RibbonSplitButtonDesignTools         Split 按钮   本体
RibbonSplitButtonDesignTools.upper   Split 上半   执行默认动作
RibbonSplitButtonDesignTools.lower   Split 下半   打开下拉菜单
  └ RibbonButtonDesignToolsSettings  菜单项      设置
```

这样就能看清“上半点击做什么、下半点击做什么、下半菜单里有哪些项”。菜单项用完整路径表示，例如：

```text
RibbonTabiSlide / RibbonGroupDesign / RibbonSplitButtonDesignTools / menu / RibbonButtonDesignToolsSettings
```

注意：这是**只读预览**。XML 里的 `onAction` 不能直接调用；要执行仍用 UIA 扫描（顶层可见按钮）/ QAT / COM。静态清单的价值是发现“被折叠在菜单里、UIA 当前扫不到”的控件 ID、SplitButton 结构、子菜单路径和功能说明。

---

## 4. 能力边界（必须知道）

- **UIA 扫描只生成当前可见顶层按钮的命令**。下拉菜单、gallery、SplitButton 下半菜单项，目前请在「插件 Ribbon 清单」里查看结构和控件 ID；不要把它们当成可绑定命令。
- **按钮名可能变**：插件升级、换语言、换 Office 版本后名称可能变；失效时重新扫描即可。
- **同名按钮**：扫描和执行都限定在「下层功能区」容器内，会排除 QAT、任务窗格里的同名按钮；但同一选项卡里若有两个完全同名按钮，会取第一个可见的。
- **UIA 点击会触发插件自己的回调**，如果按钮会弹模态框，PowerPoint 会被该对话框占用——这跟用户手点完全一样。
- **不读私有参数**：PPTSM 不会破解插件内部命令表，也不猜测私有 COM 接口。

---

## 5. 为什么不做“直接读 Ribbon XML 后按 onAction 调用”

可以做 XML 提取（技术上是可行的），但提取出来也只能得到：

- 控件 ID / 显示名 / onAction 名称；
- 大量按钮共用一个 `onAction`，真正参数不在 XML 里；
- 没有公开的“按控件 ID 执行”的 Office API。

所以 XML 扫描适合做**按钮清单预览**，不适合作为执行路径。执行统一走 UIA 点击，才不需要知道插件内部参数。

后续如果要做“隐藏按钮/菜单项也能扫描”，可以再加一个 **Ribbon XML 解析器**作为发现辅助；执行仍然建议走 UIA 或 COM。

---

## 6. 相关文件

- `src/PPTShortcutMaster.Office/External/UiaRibbonAutomation.cs`：扫描、选项卡切换、按钮查找、Invoke、最大化回退
- `src/PPTShortcutMaster.Office/Execution/ExternalProviders.cs`：`UiaCommandProvider`
- `src/PPTShortcutMaster.Core/External/ExternalCommandConfigs.cs`：`UiaCommandConfig`
- `src/PPTShortcutMaster.AddIn/UI/MainWindow.xaml.cs`：`BtnScanUia_Click`
- `docs/2.0_SMOKE_TEST.md`：本次真实 PowerPoint 冒烟记录
