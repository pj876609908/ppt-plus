using System;
using System.IO;
using System.Runtime.InteropServices;
using PPTShortcutMaster.AddIn;
using PPTShortcutMaster.Core.Config;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// COM 激活契约测试：真正建一个 CCW，再按 IID 去 QueryInterface。
    ///
    /// 与 <see cref="ComVisibilityTests"/> 的分工：那一组只读元数据（便宜、无副作用），
    /// 这一组验证**运行时行为**——元数据全对也不等于 CCW 真的按 IID 暴露接口。
    /// Office 加载 COM 加载项时做的正是这两步：CoCreateInstance，然后
    /// QueryInterface(IID_IDTExtensibility2)。QI 一旦返回 E_NOINTERFACE，
    /// Office 一个回调都不调，直接把 LoadBehavior 改掉静默放弃，
    /// 现象是"插件不见了"且没有任何异常——单元测试全绿也照样发生。
    ///
    /// 这个测试就是把那个只有 PowerPoint 才能暴露的失败点搬到 CI 里。
    ///
    /// 能力边界（重要）：QI 返回 S_OK 只代表 CCW 按 IID 暴露了接口，
    /// **不代表接口可以被调用**。曾出现过 IDTExtensibility2 被声明成
    /// InterfaceIsIDispatch 的情况——QI 全绿，但交回的指针没有方法虚表槽，
    /// PowerPoint 按虚表调 OnConnection 时失败，于是一个回调都不发、静默放弃加载。
    /// 那一类错误只能由 <see cref="ComVisibilityTests.Interfaces_AreDualAndComImport"/>
    /// 的元数据断言和 tools\verify.ps1 第 4 步的真实加载来捕获。
    ///
    /// 副作用说明：实例化 Connect 会触发它的静态构造函数（Bootstrap），
    /// 因此这里和 ConfigStoreTests 一样把 AppPaths.RootOverride 指到临时目录，
    /// 避免引导日志写进用户真实的 %AppData%。
    /// </summary>
    public class ComActivationTests : IDisposable
    {
        private readonly string _root;

        public ComActivationTests()
        {
            _root = Path.Combine(Path.GetTempPath(), "pptsm-com-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_root);
            AppPaths.RootOverride = _root;
        }

        public void Dispose()
        {
            AppPaths.RootOverride = null;
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        private static void AssertInterfaceExposed(object instance, IntPtr pUnk, string iidText, string what)
        {
            Guid iid = new Guid(iidText);
            IntPtr pInterface = IntPtr.Zero;
            int hr = Marshal.QueryInterface(pUnk, ref iid, out pInterface);
            try
            {
                Assert.True(hr == 0 && pInterface != IntPtr.Zero,
                    string.Format("CCW 未按 IID {0} 暴露 {1}（hr=0x{2:X8}）。" +
                                  "Office 的 QueryInterface 会失败，加载项将被静默放弃、功能区不出现。",
                        iidText, what, hr));
            }
            finally
            {
                if (pInterface != IntPtr.Zero) Marshal.Release(pInterface);
            }
        }

        [Fact]
        public void Connect_Ccw_ExposesEverythingOfficeQueriesFor()
        {
            object instance = Activator.CreateInstance(typeof(Connect));
            Assert.NotNull(instance);

            IntPtr pUnk = Marshal.GetIUnknownForObject(instance);
            Assert.NotEqual(IntPtr.Zero, pUnk);
            try
            {
                // Office 拿生命周期回调的唯一途径。
                // 注意这个 IID 来自 Extensibility 类型库，不是 Office 那批 000C03xx。
                AssertInterfaceExposed(instance, pUnk,
                    "B65AD801-ABAF-11D0-BB8B-00A0C90F2744", "IDTExtensibility2");

                // Office 拿功能区 XML 的唯一途径；缺了它快捷键仍可用，但选项卡不出现
                AssertInterfaceExposed(instance, pUnk,
                    "000C0396-0000-0000-C000-000000000046", "IRibbonExtensibility");

                // 功能区回调（OnSettingsClick 等）是自定义 public 方法，
                // Office 靠 IDispatch::GetIDsOfNames 按名字找它们
                AssertInterfaceExposed(instance, pUnk,
                    "00020400-0000-0000-C000-000000000046", "IDispatch");
            }
            finally
            {
                Marshal.Release(pUnk);
            }
        }

        [Fact]
        public void Connect_Ccw_ReachableThroughRegisteredClassGuid()
        {
            // 注册表里 InprocServer32 指向的就是这个 CLSID；
            // 与 Connect.ClassGuid 不一致会导致 CoCreateInstance 直接失败
            Guid classGuid = new Guid(Connect.ClassGuid);
            Assert.Equal(typeof(Connect).GUID, classGuid);
        }
    }
}
