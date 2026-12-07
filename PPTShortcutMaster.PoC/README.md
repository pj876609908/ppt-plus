# 第一阶段 PoC — 技术验证程序

对应规划 §9。这是**独立进程**的技术验证程序，不是插件本身。
正式实现见仓库根目录的 `src/`（COM 加载项）。

## 验证目标

规划 §9.1 的端到端链路：

1. 安装 Windows 低级键盘钩子（`WH_KEYBOARD_LL`）
2. 仅在前台窗口属于 PowerPoint 进程时处理组合键
3. 命中时吞掉配对的 key-down / key-up，阻止 PowerPoint 同时执行原生行为
4. 钩子回调不做 COM 调用，通过 `BeginInvoke` 投递到 UI 线程
5. 用 `Marshal.GetActiveObject("PowerPoint.Application")` 附加到运行中的 PowerPoint
6. 执行 `CommandBars.ExecuteMso("Copy")` 与 `ShapeRange.Align(msoAlignLefts, msoFalse)`

## 与正式实现的关系

| PoC | 正式插件 | 差异 |
| :--- | :--- | :--- |
| `MainForm` | Ribbon + WPF 设置窗口 | PoC 要手动点「Start listening」，插件随 PowerPoint 启停 |
| `KeyboardHook` | `KeyboardHookService` | 插件版跑在专用线程上，带耗时统计与健康检查 |
| 前台进程名判定 `POWERPNT` | `ForegroundWatcher` 按进程 ID 判定 | 插件在 PowerPoint 进程内，按 PID 更准且天然解决多实例路由 |
| 固定两个测试快捷键 | JSON 动态映射 | — |
| `PowerPointCommandService` | `PowerPointSession` + `CommandExecutor` | 插件版按 `ExecutionType` 分派，支持组合命令 |
| 无上下文保护 | `ContextProbe` / `ContextTracker` | PoC 在编辑文本、放映、模态对话框时同样会触发 |

PoC 缺少的安全机制（编辑文本保护、模态对话框放行、快照过期放行、注入事件过滤、Alt KeyTip 抑制）
都只在正式插件里有。**不要把 PoC 当日常工具用。**

## 构建

原为 VS 传统格式工程，已改为 SDK 风格以便用 .NET SDK 构建（本机没有 Visual Studio）：

```powershell
dotnet build PPTShortcutMaster.PoC\PPTShortcutMaster.PoC.csproj -c Release
```

产物：`PPTShortcutMaster.PoC\bin\Release\net48\PPTShortcutMaster.PoC.exe`

也可以用根目录的 `tools\build.ps1` 一起构建，或在 `PPTShortcutMaster.sln` 里构建。

## 运行步骤

对应规划 §9.4：

1. 启动 PowerPoint，打开一个演示文稿（**先保存**，测试会真的修改文档）
2. 运行 `PPTShortcutMaster.PoC.exe`
3. 点 **Start listening**
4. 在 PowerPoint 中选中至少两个形状，按 `Ctrl+Shift+L` → 应左对齐
5. 按 `Ctrl+Shift+C` → 应执行内置 Copy
6. 切到浏览器按同样组合键 → **不应**被拦截
7. 回 PowerPoint 点 **Stop listening** → 按键恢复正常
8. 关闭 PoC

## 测试映射

| 快捷键 | 动作 | 验证目的 |
| :--- | :--- | :--- |
| `Ctrl+Shift+L` | 选中形状左对齐 | Interop 排版链路 |
| `Ctrl+Shift+C` | 内置 Copy | `ExecuteMso` 链路 |

> `Ctrl+Shift+C` 在 PowerPoint 里是「复制格式」。规划 §9.3 已注明这只是技术验证映射，不是建议配置。
> 因为 PoC 会吞掉按键，测试期间 PowerPoint 的复制格式功能不可用。

## 验收清单

规划 §9.5。**下表状态为「未执行」——开发环境的沙箱禁止读取 `HKCR` 下的 COM 注册值，
无法附加或启动 PowerPoint，因此 PoC 只做到了「编译通过」。**

| 测试项 | 预期结果 | 状态 |
| :--- | :--- | :--- |
| 编译 | 成功生成可执行程序 | ✅ 已通过（`dotnet build`） |
| 启动监听 | PowerPoint 打开时可启动 Hook | ⛔ 未执行 |
| `Ctrl+Shift+L` | 多个选中形状左对齐 | ⛔ 未执行 |
| `Ctrl+Shift+C` | 调用内置 Copy | ⛔ 未执行 |
| 切换到浏览器 | 快捷键不被拦截 | ⛔ 未执行 |
| 停止监听 | 快捷键恢复正常 | ⛔ 未执行 |
| 关闭 PoC | Hook 完全释放 | ⛔ 未执行 |
| 普通文本输入 | 无明显异常 | ⛔ 未执行 |

## 故障排查

**"PowerPoint is not running"**
先启动桌面版 PowerPoint 并打开一个演示文稿。`Marshal.GetActiveObject` 需要 PowerPoint 已注册到 ROT。

**快捷键没反应**

- 确认已点 Start listening（状态栏显示绿色 listening）
- 确认 PowerPoint 是前台窗口
- 安全软件可能拦截低级键盘钩子
- `Ctrl+Shift+L` 需要选中至少 2 个形状

**按键被吞但命令没执行**
看 PoC 日志框里的 `Command failed`。常见原因是当前选择状态不适合该命令
（例如在编辑文本时 `Selection.ShapeRange` 会抛异常）——这正是正式插件加上下文保护的原因。
