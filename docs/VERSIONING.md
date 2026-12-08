# 版本回退说明（照着抄就行）

## 现在有什么

| 东西 | 位置 | 说明 |
| :--- | :--- | :--- |
| **能用的版本** | 标签 `v1.0.5` | 快捷键在 PowerPoint 里稳定生效的那一版 |
| 工作分支 | `release-1.0.5` | 平时改代码就在这里改 |
|  master 分支 | `master` | 还是项目最初的样子，没动过 |
| 安装包 | `dist\PPTShortcutMaster-1.0.x.0-x64.msi` | 每个版本一个，都存进版本库了 |

> **只有 1.0.5 是验证过能用的。** 1.0.1～1.0.4 是排查过程中留下的，都有已知问题，
> 留着只是为了万一要对照，不要拿它们当"旧的好版本"。

---

## 一、插件装坏了，想回到能用的版本

这是最常用的。两步：

1. 控制面板卸载现在的 PPT Shortcut Master（或者运行 `msiexec /x dist\PPTShortcutMaster-1.0.5.0-x64.msi`）
2. 双击安装 `dist\PPTShortcutMaster-1.0.5.0-x64.msi`

**你的快捷键映射不会丢**——它存在
`%AppData%\PPTShortcutMaster\Config\`，卸载和重装都不动它。

---

## 二、代码改坏了，想回到能用的版本

在项目目录里打开 PowerShell：

```powershell
# 看看有哪些版本点
git tag

# 回到"能用"的那一版（只读地看一眼）
git checkout v1.0.5

# 看完想回到最新开发状态
git checkout release-1.0.5
```

如果改坏了、还没提交，想直接丢掉改动回到上次保存的样子：

```powershell
git checkout -- .      # 注意：会丢掉所有没提交的改动
```

---

## 三、以后每次改好，存一个新的版本点

**改完、测过、能用了**，再做这一步：

```powershell
git add -A
git commit -m "这次改了什么"
git tag v1.0.6          # 版本号自己往上加
```

同时记得把 `Directory.Build.props` 里的三行版本号也改成 1.0.6，
再跑 `installer\build-installer.ps1 -Version 1.0.6` 出安装包。
版本号不一致会导致装上去不加载（注册表里记的是程序集版本）。

---

## 四、几个容易踩的点

- **配置不在版本库里。** 快捷键映射、方案、设置都在 `%AppData%\PPTShortcutMaster\Config\`。
  `git checkout` 不会动它们，所以回退代码之后，映射还是你现在这套。
  想连映射一起回到旧状态，得自己备份那三个 json。
- **回退代码之后要重新编译 + 重新注册**，否则 PowerPoint 里跑的还是旧 DLL：
  ```powershell
  dotnet build -c Debug
  powershell -ExecutionPolicy Bypass -File tools\register.ps1 -Configuration Debug
  ```
  然后**完全关掉 PowerPoint 再打开**（加载项只在进程启动时加载）。
- **别在 PowerPoint 开着的时候编译**，DLL 被占用会编译失败。先关 PowerPoint。
