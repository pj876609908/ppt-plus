PPT Shortcut Master
===================

PowerPoint 统一命令与快捷键管理平台（2.0）。
把键盘组合映射到 PowerPoint 原生命令、插件自带的排版增强命令，
以及第三方插件的 QAT 按钮 / 公开 COM Automation 接口。

2.0 新增
--------
  功能区「命令管理器」（或「快捷键设置」→「外部命令（2.0）」）：
    - 第三方 QAT 按钮：填 KeyTip，模拟 Alt+KeyTip 执行
    - 第三方 COM 自动化：填 ProgID / 方法名 / JSON 参数
    - 用户自定义组合命令：按行填写已有命令 ID
  外部命令保存在 Database\external-commands.json；
  配置迁移前会自动备份到 Backup\migration\。

安装目录
--------
  PPTShortcutMaster.AddIn.dll            PowerPoint COM 加载项入口
  PPTShortcutMaster.Core.dll             快捷键引擎、命令库、配置、日志
  PPTShortcutMaster.Office.dll           PowerPoint 互操作与排版实现
  PPTShortcutMaster.CommandScanner.exe   idMso 探测与验证工具（重要，见下）
  data\commands.json                     命令库（302 条）

确认插件已加载
--------------
1. 启动 PowerPoint。
2. 功能区应出现名为「快捷键」的选项卡。
3. 若没有出现：文件 → 选项 → 加载项 → 管理: COM 加载项 → 转到，
   确认 "PPT Shortcut Master" 已勾选。

用户数据位置
------------
  %AppData%\PPTShortcutMaster\
    Config\settings.json     全局设置
    Config\profiles.json     全部方案（唯一的映射真相来源）
    Config\shortcuts.json    当前生效方案的只读镜像（用于查看与灾难恢复）
    Database\commands.json   内置命令库副本（仅供参考，改动请写 user-commands.json）
    Database\verification.json  命令扫描工具的验证结果，启动时合并生效
    Database\external-commands.json  2.0 外部命令库（QAT / COM / 组合）
    Backup\                  自动备份；Backup\migration\ 为配置迁移备份
    Logs\                    日志 pptsm-YYYYMMDD.log

开箱即用的默认快捷键
--------------------
先在幻灯片上画 3 个位置杂乱的矩形，全部选中，然后：

  Ctrl+Alt+ ← / → / ↑ / ↓      左 / 右 / 上 / 下对齐
  Ctrl+Alt+H                   水平居中对齐
  Ctrl+Alt+M                   垂直居中对齐
                               （用 M 而非 V：Ctrl+Alt+V 是 PowerPoint 的「选择性粘贴」）
  Ctrl+Alt+Shift+← / ↑         横向 / 纵向等间距分布（至少 3 个对象）
  Ctrl+Alt+C                   居中到页面（不改变宽高）
  Ctrl+Alt+W / Ctrl+Alt+E      等宽 / 等高（以首个选中对象为基准，只改尺寸不改位置）

所有组合键都可以在「快捷键」选项卡 →「快捷键设置」里修改。

重要：原生命令需要先扫描验证
----------------------------
出厂时，插件自带的排版命令（上面那些）已经可用，因为它们由插件自己实现，
不依赖任何未经实测的 Office 命令 ID。

但 279 条 PowerPoint 原生命令（复制、粘贴、加粗、对齐网格、插入表格……）
默认标记为「未验证」，不能直接绑定。原因是 Office 没有提供枚举 idMso
（内置命令标识符）的公开 API，命令库里存的是若干候选拼写，必须在你的
Office 版本上实测才能确定哪个拼写有效。

请运行一次命令扫描工具（PowerShell）：

  & "C:\Program Files\PPTShortcutMaster\PPTShortcutMaster.CommandScanner.exe" --launch

它会逐条探测并把结果写入 %AppData%\PPTShortcutMaster\Database\verification.json。
扫完重启 PowerPoint，或点功能区「快捷键」→「重载配置」，这些命令即可绑定。

结果分级的含义：
  Conditional   idMso 在你的 Office 上确认有效；执行行为未逐条实测
  Verified      idMso 有效，且实际执行成功过
  Unsupported   所有候选拼写都无效，本机 Office 不认

要把某几条命令提升为真正的 Verified，显式指定它们：

  & "...CommandScanner.exe" --execute Copy,Paste,Undo,Redo,Bold,Italic

不要批量 --execute。FileSaveAs、TableInsertDialog、FormatBackground 这类命令
会弹出模态对话框，把扫描工具和 PowerPoint 一起卡死。

常见问题
--------
快捷键没反应
  · 看功能区状态栏是否显示「已暂停」，或点一下「暂停监听」取消暂停。
  · 打开 Logs 里当天的日志，搜 "键盘钩子已安装" 确认钩子起来了。
  · 安全软件可能拦截低级键盘钩子。
  · 当前上下文不允许执行时会主动放行按键（例如正在编辑文本时不执行排版命令、
    有模态对话框时不执行任何命令）。日志级别设为 Debug 可以看到放行原因：
    把 Config\settings.json 里的 "logLevel" 改成 "Debug"。

远程桌面 / 触摸键盘下快捷键失效
  这类输入带有「注入」标记，默认被忽略（防止递归触发）。
  把 Config\settings.json 里的 "ignoreInjectedKeys" 改成 false。

德语 / 法语等布局下 Ctrl+Alt+字母 打不出字符
  那是 AltGr。把 "treatCtrlAltAsAltGr" 改成 true。

卸载
----
控制面板 → 程序和功能 → PPT Shortcut Master → 卸载。
卸载不会删除 %AppData%\PPTShortcutMaster 下的配置与日志，需要的话手动删除。
