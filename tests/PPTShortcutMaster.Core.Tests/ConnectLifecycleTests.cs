using System;
using System.Linq;
using PPTShortcutMaster.AddIn;
using PPTShortcutMaster.AddIn.Interop;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 生命周期回调时序测试。
    ///
    /// 锁的是一个「换台电脑就失效」的缺陷（2026-12-07 在另一台机器上实测）：
    /// 插件只把 Initialize() 挂在 OnStartupComplete 上，而 Office 只有在
    /// **启动期**加载加载项时才会调 OnStartupComplete。用其他方式连上时
    /// （ext_cm_AfterStartup 等）它永远不会来，于是：
    ///
    ///   OnConnection 跑了 → GetCustomUI 跑了 → 功能区「快捷键」选项卡正常出现
    ///   但命令库、键盘钩子、调度器一个都没启动
    ///
    /// 现象是「装好了、选项卡在、快捷键一个都不响应」，而日志里没有任何错误——
    /// 家庭电脑上的日志正是这样断在 OnConnection 之后的：
    ///   OnConnection, mode=ext_cm_AfterStartup
    ///   GetCustomUI 返回 3095 字节功能区 XML
    ///   （之后再无 命令库加载完成 / 键盘钩子已安装 / 快捷键引擎已启动）
    /// 本机用 COMAddIns.Connect=true 复现同一条路径已验证修复。
    /// </summary>
    public class ConnectLifecycleTests
    {
        [Fact]
        public void StartupMode_WaitsForOnStartupComplete()
        {
            // 启动期不要抢初始化：那时 Application 对象模型还没就绪，
            // 提前调 COM 反而不稳（也可能撞上 PowerPoint 自己的加载顺序）。
            Assert.False(Connect.NeedsSelfInitialize(ext_ConnectMode.ext_cm_Startup));
        }

        [Theory]
        [InlineData(ext_ConnectMode.ext_cm_AfterStartup)]
        [InlineData(ext_ConnectMode.ext_cm_External)]
        [InlineData(ext_ConnectMode.ext_cm_CommandLine)]
        [InlineData(ext_ConnectMode.ext_cm_Solution)]
        [InlineData(ext_ConnectMode.ext_cm_UISetup)]
        public void EveryNonStartupMode_MustSelfInitialize(ext_ConnectMode mode)
        {
            // 这五种 Office 都不会再调 OnStartupComplete。漏掉任何一种，
            // 对应的加载方式下插件就是"界面在、功能死"。
            Assert.True(Connect.NeedsSelfInitialize(mode),
                mode + " 之后 Office 不会再调 OnStartupComplete，必须在 OnConnection 里自己初始化");
        }

        [Theory]
        [InlineData(ext_ConnectMode.ext_cm_AfterStartup, 0)]
        [InlineData(ext_ConnectMode.ext_cm_Startup, 1)]
        [InlineData(ext_ConnectMode.ext_cm_External, 2)]
        [InlineData(ext_ConnectMode.ext_cm_CommandLine, 3)]
        [InlineData(ext_ConnectMode.ext_cm_Solution, 4)]
        [InlineData(ext_ConnectMode.ext_cm_UISetup, 5)]
        public void ConnectMode_NumericValuesMatchTheOfficialEnum(ext_ConnectMode mode, int expected)
        {
            // 判据是 `mode != ext_cm_Startup`，所以 Startup 的**数值**一旦抄错，
            // 整个判断会安静地反向失效——而这正是本项目反复吃过的那类静默错误。
            // 数值取自 VS 自带的 extensibility 类型库（官方 ext_ConnectMode 定义）。
            Assert.Equal(expected, (int)mode);
        }

        [Fact]
        public void ConnectMode_IsComVisibleSoMarshalDoesNotMangleIt()
        {
            // OnConnection 的第二个参数就是这个枚举，Office 按 4 字节整型传入。
            // 枚举必须 ComVisible(true) 且有 GUID，否则封送出来的值不可预期，
            // 上面的判据会拿到一个不存在的枚举值。
            Type t = typeof(ext_ConnectMode);
            var data = t.GetCustomAttributesData()
                        .FirstOrDefault(a => a.AttributeType.Name == "ComVisibleAttribute");
            Assert.NotNull(data);
            Assert.True((bool)data.ConstructorArguments[0].Value,
                "ext_ConnectMode 必须 ComVisible(true)，否则 OnConnection 第二个参数的封送值不可预期");
            Assert.NotEqual(Guid.Empty, t.GUID);
        }
    }
}
