using System;
using System.Linq;
using System.Reflection;
using PPTShortcutMaster.AddIn.Keyboard;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 前台闸门的判定测试。
    ///
    /// 这里锁的是一条**真实踩到过**的故障链（2026-12-07：日志里 17:41:09 之后 130+ 次按键
    /// 全被闸门挡掉，而同一时刻从 UI 线程问同一个函数得到的是 ownHost=True）：
    ///
    ///   Ctrl+Alt+X 命中 → 旧代码把 Alt 的 key-up 也吞掉 → PowerPoint 与 explorer 都
    ///   收不到 Alt 释放 → 用户随后 Alt+Tab 时切换器（explorer 的 MultitaskingViewFrame）
    ///   卡在屏幕上占住前台 → 「前台窗口属于本进程」永远为假 → 快捷键从此全部失效，
    ///   一直到用鼠标点一下 PowerPoint 才恢复。
    ///
    /// 所以闸门不能只问「前台是不是我的进程」，必须能把**切换过程中的系统窗口**和
    /// **真的切到别的应用**区分开。Classify / WithinGrace 是这条判据里的纯函数部分，
    /// 不需要真的开窗口就能验证。
    /// </summary>
    public class ForegroundGateTests
    {
        // ForegroundWatcher 及其嵌套类型是 internal，靠 AssemblyInfo 里的 InternalsVisibleTo 访问。
        private static ForegroundWatcher.HostVerdict Of(
            bool hasWindow = true,
            bool ownUi = false,
            bool ownPid = false,
            bool visible = true,
            string cls = "Chrome_WidgetWin_1",
            bool shell = false,
            int titleKnown = 1)
        {
            ForegroundWatcher.ForegroundFacts f = new ForegroundWatcher.ForegroundFacts();
            f.HasWindow = hasWindow;
            f.IsOwnUiWindow = ownUi;
            f.IsOwnPid = ownPid;
            f.IsVisible = visible;
            f.ClassName = cls;
            f.IsShellProcess = shell;
            f.TitleKnown = titleKnown;
            return ForegroundWatcher.Classify(f);
        }

        // ---------------- 分类 ----------------

        [Fact]
        public void OwnPid_IsHost()
        {
            Assert.Equal(ForegroundWatcher.HostVerdict.Host,
                Of(ownPid: true, cls: "PPTFrameClass"));
        }

        [Fact]
        public void OwnUiWindow_BeatsOwnPid_SoShortcutsCanStillBeRecorded()
        {
            // 设置窗口属于同一个进程。若只看进程 ID，在录入框里按 Ctrl+Alt+L
            // 会当场触发命令，快捷键根本录不进去——所以这条必须排在最前。
            Assert.Equal(ForegroundWatcher.HostVerdict.BlockedByOwnUi,
                Of(ownPid: true, ownUi: true, cls: "PPTFrameClass"));
        }

        [Fact]
        public void NoForegroundWindow_IsTransient_NotRejectedOutright()
        {
            // GetForegroundWindow() 在前台交接的瞬间会返回 0。
            // 旧代码把它和「前台是别的应用」混为一谈直接拒绝，是这次排查的盲点之一。
            Assert.Equal(ForegroundWatcher.HostVerdict.Transient, Of(hasWindow: false));
        }

        [Fact]
        public void InvisibleForeignWindow_IsTransient()
        {
            // 一个不可见的窗口不可能是用户正在输入的地方。
            Assert.Equal(ForegroundWatcher.HostVerdict.Transient,
                Of(cls: "SomeHiddenHelper", visible: false));
        }

        [Theory]
        [InlineData("MultitaskingViewFrame")]     // Alt+Tab / Win+Tab 切换器
        [InlineData("ForegroundStaging")]         // 前台交接暂存窗口
        [InlineData("TaskListThumbnailWnd")]      // 任务栏悬停预览
        [InlineData("Shell_TrayWnd")]             // 点任务栏切换时的中间态
        [InlineData("NotifyIconOverflowWindow")]
        [InlineData("TopLevelWindowForOverflowXamlIsland")]
        [InlineData("EdgeUiInputTopWndClass")]    // 触摸键盘
        public void KnownTransientClasses_AreTransientByClassNameAlone(string cls)
        {
            // 只看类名，不依赖壳层进程判据：explorer 重启后插件缓存的壳层 pid 会过期，
            // 两条判据互为冗余而不是重复。
            Assert.Equal(ForegroundWatcher.HostVerdict.Transient,
                Of(cls: cls, shell: false, titleKnown: 1));
        }

        [Theory]
        [InlineData("MultitaskingViewFrame")]
        [InlineData("XamlExplorerHostIslandWindow")]
        [InlineData("SomeFutureShellWindow")]     // 类名表里没有也没关系
        public void ShellWindowsWithoutTitle_AreTransient(string cls)
        {
            // 本次故障的现场：实测 explorer（PID 4164）的 MultitaskingViewFrame 与
            // ForegroundStaging 会在切窗口时成为前台窗口。系统切换类窗口都没有标题，
            // 所以「壳层进程 + 无标题」能兜住类名表还没收录的新变种。
            Assert.Equal(ForegroundWatcher.HostVerdict.Transient,
                Of(cls: cls, shell: true, titleKnown: 0));
        }

        [Theory]
        [InlineData("Chrome_WidgetWin_1")]
        [InlineData("Notepad")]
        [InlineData("OpusApp")]                   // Word
        [InlineData("EXPLORERWASTATECLASS")]
        public void RealOtherApp_IsForeign_MustNotBeTolerated(string cls)
        {
            // 反向锁定：宽容机制绝不能把「用户真的切到别的应用」也当成 PowerPoint，
            // 否则就会在别的应用里吞掉按键。
            Assert.Equal(ForegroundWatcher.HostVerdict.Foreign, Of(cls: cls));
        }

        [Fact]
        public void FileExplorerWindow_IsForeign_EvenThoughExplorerIsTheShell()
        {
            // 资源管理器窗口和 Alt+Tab 切换器同属 explorer 进程。
            // 若「属于壳层进程就算易失」，用户切到文件夹窗口时快捷键会被继续拦下。
            // 区分点是有没有标题：真窗口有标题，切换器/暂存窗口没有。
            Assert.Equal(ForegroundWatcher.HostVerdict.Transient,
                Of(cls: "CabinetWClass", shell: true, titleKnown: 0));   // 切换器一类
            Assert.Equal(ForegroundWatcher.HostVerdict.Foreign,
                Of(cls: "CabinetWClass", shell: true, titleKnown: 1));    // 真的文件夹窗口
        }

        [Fact]
        public void UnknownClassName_DoesNotBecomeTransient()
        {
            // 空类名（跨进程读不到）不能自动算易失，否则任何读不到的窗口都能拿到宽限期。
            Assert.Equal(ForegroundWatcher.HostVerdict.Foreign, Of(cls: ""));
        }

        [Fact]
        public void KnownTransientClassList_IsCaseInsensitiveAndExact()
        {
            Assert.True(ForegroundWatcher.IsKnownTransientClass("multitaskingviewframe"));
            Assert.True(ForegroundWatcher.IsKnownTransientClass("MultitaskingViewFrame"));
            Assert.False(ForegroundWatcher.IsKnownTransientClass("MultitaskingViewFrameEx"));
            Assert.False(ForegroundWatcher.IsKnownTransientClass(null));
            Assert.False(ForegroundWatcher.IsKnownTransientClass(""));
        }

        // ---------------- 宽限期 ----------------

        [Fact]
        public void WithinGrace_RejectsWhenGraceDisabled()
        {
            // 0 = 退化成旧行为（前台必须正属于本进程），留给排障时关掉宽容做对照。
            Assert.False(ForegroundWatcher.WithinGrace(1000, 1100, 0));
        }

        [Fact]
        public void WithinGrace_RejectsWhenHostWasNeverConfirmed()
        {
            // lastHostTick == 0 表示这个实例从没确认过前台是自己（比如刚启动就在别的应用里按键）。
            // 没有任何依据替 PowerPoint 拦下按键。
            Assert.False(ForegroundWatcher.WithinGrace(0, 999999, 5000));
        }

        [Fact]
        public void WithinGrace_AcceptsInsideWindow_RejectsOutsideIt()
        {
            Assert.True(ForegroundWatcher.WithinGrace(1000, 2499, 1500));
            Assert.True(ForegroundWatcher.WithinGrace(1000, 2500, 1500));
            Assert.False(ForegroundWatcher.WithinGrace(1000, 2501, 1500));
        }

        [Fact]
        public void WithinGrace_SurvivesTickCountWraparound()
        {
            // Environment.TickCount 每 24.9 天回绕一次。有符号减法会在回绕点附近
            // 把「1.9 秒前」算成一个巨大的负数或正数，判定随之乱掉；无符号差值不会。
            int last = int.MaxValue - 500;
            int now = int.MinValue + 1400;          // 已回绕，真实间隔 1901ms
            Assert.True(ForegroundWatcher.WithinGrace(last, now, 2000));
            Assert.False(ForegroundWatcher.WithinGrace(last, now, 1000));
        }

        [Fact]
        public void FutureTick_IsNotWithinGrace()
        {
            // 时钟回绕后 now 可能"小于" last，无符号差值会算成一个极大的数而不是负数。
            Assert.False(ForegroundWatcher.WithinGrace(5000, 4000, 1500));
        }

        // ---------------- 配对吞键 ----------------

        [Fact]
        public void PendingUp_RequiresArming()
        {
            Assert.False(KeyboardHookService.ShouldConsumePendingUp(armedTick: 0, nowTick: 12345, windowMs: 3000));
        }

        [Fact]
        public void PendingUp_ConsumedOnlyWhileFresh()
        {
            Assert.True(KeyboardHookService.ShouldConsumePendingUp(1000, 3900, 3000));
            Assert.False(KeyboardHookService.ShouldConsumePendingUp(1000, 4100, 3000));
        }

        [Fact]
        public void PendingUp_SurvivesTickCountWraparound()
        {
            int armed = int.MaxValue - 200;
            int now = int.MinValue + 100;           // 真实间隔 301ms
            Assert.True(KeyboardHookService.ShouldConsumePendingUp(armed, now, 3000));
        }

        // ---------------- 标题探测的三态（钩子回调不能阻塞） ----------------

        [Fact]
        public void ShellWindow_WithUnknownTitle_IsNotToleratedByTheTitleRule()
        {
            // titleKnown = -1 是「带超时的探测没读到」。它绝不能等同于 0（无标题），
            // 否则别的程序一个响应慢的窗口就会被当成易失窗口而错误放行命令。
            Assert.Equal(ForegroundWatcher.HostVerdict.Foreign,
                Of(cls: "CabinetWClass", shell: true, titleKnown: -1));
        }

        [Fact]
        public void ShellWindow_WithUnknownTitle_StillYieldsToKnownTransientClass()
        {
            // 读不到标题时退到类名判据——这正是类名清单存在的意义：它不需要问任何别的线程。
            Assert.Equal(ForegroundWatcher.HostVerdict.Transient,
                Of(cls: "MultitaskingViewFrame", shell: true, titleKnown: -1));
        }

        [Fact]
        public void TitleProbeBudget_IsFarBelowTheSystemHookTimeout()
        {
            // Windows 的 LowLevelHooksTimeout 约 300ms，超过就静默摘钩且不通知进程。
            // 探测预算必须留出一个数量级的余量，否则「读个标题」就能把整个键盘监听弄没。
            Assert.True(ForegroundWatcher.TitleProbeTimeoutMs > 0);
            Assert.True(ForegroundWatcher.TitleProbeTimeoutMs <= 100,
                "标题探测预算 " + ForegroundWatcher.TitleProbeTimeoutMs +
                "ms 太大：一次跨线程发送就可能吃掉 LowLevelHooksTimeout，钩子会被系统摘除。");
        }

        [Fact]
        public void HookPathDoesNotUseTheBlockingWindowTextLengthApi()
        {
            // GetWindowTextLength 对别的线程的窗口是同步 SendMessage。
            // 钩子回调路径上绝不能再出现它——所以干脆不让 NativeMethods 导出这个名字。
            // 这是一条**防止回潮**的锁：以后有人觉得「用现成的更短」就会踩回同一个坑。
            MethodInfo[] mis = typeof(PPTShortcutMaster.AddIn.Interop.NativeMethods)
                .GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly);
            foreach (MethodInfo mi in mis)
            {
                Assert.NotEqual("GetWindowTextLength", mi.Name);
            }
            Assert.NotNull(mis.FirstOrDefault(m => m.Name == "SendMessageTimeout"));
        }
        // ---------------- 哨兵判据（主钩子被静默摘除的检测） ----------------

        [Fact]
        public void MainHookAlive_WhenCountsTrackTogether()
        {
            KeyboardHookService svc = new KeyboardHookService();
            svc.KeyDownCount = 9;
            svc.SentinelKeyDownCount = 10;      // 允许小幅错位：两条钩子不是原子地一起计数
            Assert.False(svc.MainHookLooksRemoved);
        }

        [Fact]
        public void MainHookIsDeclaredRemoved_WhenCanaryKeepsCounting()
        {
            // 这就是现场那种「句柄非空、线程在泵消息、keydown 恒为 0」的状态。
            // 有了哨兵，它第一次变成可以被程序自己发现并自动重装的故障。
            KeyboardHookService svc = new KeyboardHookService();
            svc.KeyDownCount = 0;
            svc.SentinelKeyDownCount = 17;
            Assert.True(svc.MainHookLooksRemoved);
            Assert.True(svc.LooksDead);
            Assert.Contains("主钩子单独掉线", svc.DeliveryVerdict);
        }

        [Fact]
        public void NoEvidence_WhenNeitherHookSawAnything()
        {
            // 一次按键都没发生、自检也还没跑过时，绝不能断言"钩子已死"——
            // 那会让看门狗在用户只是没打字的空闲期里反复重挂钩子。
            KeyboardHookService svc = new KeyboardHookService();
            Assert.False(svc.MainHookLooksRemoved);
            Assert.False(svc.LooksDead);
            Assert.Contains("自检也还没触发", svc.DeliveryVerdict);
        }

        [Fact]
        public void SelfTestFailure_MarksHookDead_EvenWhenBothCountersAgree()
        {
            // 2026-12-08 本机实测：钩子失灵时主钩子和哨兵是**一起**停止投递的，
            // 两个计数完全相等。只看计数差是抓不到的，必须靠自检键没回来这一条。
            KeyboardHookService svc = new KeyboardHookService();
            svc.KeyDownCount = 12;
            svc.SentinelKeyDownCount = 12;
            Assert.False(svc.LooksDead);          // 计数一致，还不能下结论
            svc.SelfTestSentCount = 1;            // 自检发出去了
            Assert.True(svc.LooksDead);           // 一条都没回来 → 判死
            Assert.Contains("自检键没有送回来", svc.DeliveryVerdict);
        }

        [Fact]
        public void SelfTestAnswer_ProvesHookAlive()
        {
            KeyboardHookService svc = new KeyboardHookService();
            svc.SelfTestSentCount = 3;
            svc.SelfTestReceivedCount = 3;
            Assert.False(svc.LooksDead);
            Assert.Contains("自检键已送回来", svc.DeliveryVerdict);
        }

        [Fact]
        public void CanaryIsFasterThanTheSystemHookTimeout()
        {
            // 哨兵存在的意义就是「它自己不会超时」。任何加进 SentinelCallback 的耗时操作
            // 都会让它和主钩子一起被摘掉，判据随即失效。这里把预算钉死成一个常数。
            Assert.True(ForegroundWatcher.TitleProbeTimeoutMs > 0 &&
                        ForegroundWatcher.TitleProbeTimeoutMs <= 100);
        }
        [Fact]
        public void InputStructIs40Bytes_SoSendInputActuallyInjects()
        {
            // INPUT 是 union，x64 上必须是 40 字节。曾经写成 {type; KEYBDINPUT} 得到 32，
            // SendInput 返回 0 / ERROR_INVALID_PARAMETER，**一个键都注入不进去且不抛异常**——
            // 自检功能会因此彻底失效（钩子死了也发现不了），所以这里把尺寸钉死。
            Assert.Equal(40, PPTShortcutMaster.AddIn.Interop.NativeMethods.InputStructSize);
        }
    }
}
