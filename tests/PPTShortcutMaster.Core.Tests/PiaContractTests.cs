using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using PPTShortcutMaster.AddIn.Interop;
using Xunit;
using Xunit.Abstractions;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 把本项目的 COM 接口声明与**微软官方 PIA** 逐项对照。
    ///
    /// 为什么必须有这一组：<see cref="ComVisibilityTests"/> 里的 GUID 是手抄的常量，
    /// 而被测代码里的 GUID 也是手抄的常量——两边抄错成同一个值时，测试永远全绿。
    /// 这不是假设：本项目真实发生过。IDTExtensibility2 被写成 000C0396-…
    /// （那是 IRibbonExtensibility 的 IID），IRibbonExtensibility 被写成 000C03A7-…
    /// （那是 IRibbonUI 的），IRibbonUI 的 DispId 也整体错了一位，
    /// 而 ComVisibilityTests 断言的正是同一批错值。152 个测试全绿，
    /// PowerPoint 里插件彻底不出现，日志无任何异常。
    ///
    /// 这一组直接读机器上真实存在的 PIA 程序集做对照，抄错就会红。
    ///
    /// PIA 不在本机时（没装 Visual Studio）这一组会跳过并打印说明——
    /// 它不是硬性前置条件，CI 上没有 VS 也应该能跑其余测试。
    /// 但请注意：跳过意味着 GUID 又变回了"自证"，
    /// 改动 ComInterfaces.cs 时务必在一台装了 VS 的机器上跑一次。
    /// </summary>
    public class PiaContractTests
    {
        private readonly ITestOutputHelper _output;

        public PiaContractTests(ITestOutputHelper output)
        {
            _output = output;
        }

        private static readonly string[] ExtensibilityPiaCandidates =
        {
            @"C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\PublicAssemblies\extensibility.dll",
            @"C:\Program Files\Microsoft Visual Studio\2022\Community\Common7\IDE\PublicAssemblies\extensibility.dll",
            @"C:\Program Files\Microsoft Visual Studio\2022\Professional\Common7\IDE\PublicAssemblies\extensibility.dll",
            @"C:\Program Files\Microsoft Visual Studio\2022\Enterprise\Common7\IDE\PublicAssemblies\extensibility.dll",
            @"C:\Program Files (x86)\Microsoft Visual Studio\2019\Community\Common7\IDE\PublicAssemblies\extensibility.dll"
        };

        private static readonly string[] OfficePiaCandidates =
        {
            @"C:\Program Files (x86)\Microsoft Visual Studio\Shared\Visual Studio Tools for Office\PIA\Office15\Office.dll",
            @"C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\ReferenceAssemblies\v4.0\Office15\Office.dll",
            @"C:\Program Files (x86)\Microsoft Visual Studio\Shared\Visual Studio Tools for Office\PIA\Office16\Office.dll",
            @"C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\PrivateAssemblies\Office15\Office.dll"
        };

        private static Assembly TryLoadPia(string[] candidates)
        {
            foreach (string path in candidates)
            {
                if (!File.Exists(path)) continue;
                try { return Assembly.LoadFrom(path); }
                catch { /* 试下一个候选路径 */ }
            }
            return null;
        }

        private static Type FindType(Assembly pia, params string[] fullNames)
        {
            foreach (string n in fullNames)
            {
                Type t = pia.GetType(n);
                if (t != null) return t;
            }
            return null;
        }

        private static int DispIdOf(MethodInfo m)
        {
            CustomAttributeData d = m.GetCustomAttributesData()
                .FirstOrDefault(a => a.AttributeType.Name == "DispIdAttribute");
            return d != null ? (int)d.ConstructorArguments[0].Value : -1;
        }

        private static UnmanagedType? MarshalOf(ParameterInfo p)
        {
            CustomAttributeData d = p.GetCustomAttributesData()
                .FirstOrDefault(a => a.AttributeType.Name == "MarshalAsAttribute");
            return d != null ? (UnmanagedType)(int)d.ConstructorArguments[0].Value : (UnmanagedType?)null;
        }

        // ---------------- IDTExtensibility2 ----------------

        [Fact]
        public void IDTExtensibility2_MatchesOfficialExtensibilityPia()
        {
            Assembly pia = TryLoadPia(ExtensibilityPiaCandidates);
            if (pia == null)
            {
                _output.WriteLine("SKIPPED: 未找到 Extensibility PIA（extensibility.dll）。" +
                                  "本机可能没装 Visual Studio，GUID 对照无法进行。");
                return;
            }

            Type theirs = FindType(pia, "Extensibility.IDTExtensibility2");
            Assert.True(theirs != null, "PIA 里找不到 Extensibility.IDTExtensibility2");

            _output.WriteLine("对照 PIA: " + pia.Location);

            // GUID：这是 PowerPoint 做 QueryInterface 的唯一依据，错一个字节
            // 就会 E_NOINTERFACE，然后 Office 静默放弃加载。
            Assert.Equal(theirs.GUID, typeof(IDTExtensibility2).GUID);

            // DispId 与虚表顺序（dual 接口的槽位按声明顺序排）
            string[] order = { "OnConnection", "OnDisconnection", "OnAddInsUpdate", "OnStartupComplete", "OnBeginShutdown" };
            for (int i = 0; i < order.Length; i++)
            {
                MethodInfo mine = typeof(IDTExtensibility2).GetMethod(order[i]);
                MethodInfo piam = theirs.GetMethod(order[i]);
                Assert.True(mine != null, "本项目缺少 " + order[i]);
                Assert.True(piam != null, "PIA 里没有 " + order[i] + "？请重新核对 PIA 版本");
                Assert.Equal(i + 1, DispIdOf(mine));
                Assert.Equal(DispIdOf(piam), DispIdOf(mine));

                // 参数封送：object 必须显式标 IDispatch，否则裸指针被当成 VARIANT，
                // 二进制布局不同，虚表调用失败且不会抛托管异常。
                ParameterInfo[] mp = mine.GetParameters();
                ParameterInfo[] pp = piam.GetParameters();
                Assert.Equal(pp.Length, mp.Length);
                for (int j = 0; j < mp.Length; j++)
                {
                    Assert.True(MarshalOf(mp[j]) == MarshalOf(pp[j]),
                        string.Format("{0} 的第 {1} 个参数 {2} 封送方式与 PIA 不一致：本项目 {3}，PIA {4}",
                            order[i], j, mp[j].Name, MarshalOf(mp[j]), MarshalOf(pp[j])));
                }
            }
        }

        // ---------------- Office 功能区接口 ----------------

        [Fact]
        public void RibbonInterfaces_MatchOfficialOfficePia()
        {
            Assembly pia = TryLoadPia(OfficePiaCandidates);
            if (pia == null)
            {
                _output.WriteLine("SKIPPED: 未找到 Office PIA（Office.dll）。" +
                                  "本机可能没装 Visual Studio，GUID 对照无法进行。");
                return;
            }

            _output.WriteLine("对照 PIA: " + pia.Location);

            CheckInterface(pia, "Microsoft.Office.Core.IRibbonExtensibility", "Office.IRibbonExtensibility",
                typeof(IRibbonExtensibility), new[] { "GetCustomUI" });

            // IRibbonUI 只声明了 PIA 的前两个成员（Invalidate / InvalidateControl）。
            // dual 接口按声明顺序排虚表槽，所以必须是 PIA 里**最前面**的那几个，
            // 顺序或 DispId 错位都会调到别的方法上去。
            CheckInterface(pia, "Microsoft.Office.Core.IRibbonUI", "Office.IRibbonUI",
                typeof(IRibbonUI), new[] { "Invalidate", "InvalidateControl" });

            CheckInterface(pia, "Microsoft.Office.Core.IRibbonControl", "Office.IRibbonControl",
                typeof(IRibbonControl), new string[0]);
        }

        private static void CheckInterface(Assembly pia, string primaryName, string legacyName,
            Type mine, string[] methodsToCompare)
        {
            Type theirs = FindType(pia, primaryName, legacyName);
            Assert.True(theirs != null, "PIA 里找不到 " + primaryName);

            Assert.True(theirs.GUID == mine.GUID,
                string.Format("{0} 的 GUID 与官方 PIA 不一致：本项目 {1}，PIA {2}。" +
                              "GUID 错了 PowerPoint 会 QueryInterface 失败并静默放弃加载。",
                    mine.Name, mine.GUID, theirs.GUID));

            foreach (string name in methodsToCompare)
            {
                MethodInfo m = mine.GetMethod(name);
                MethodInfo t = theirs.GetMethod(name);
                Assert.True(m != null, mine.Name + " 缺少 " + name);
                Assert.True(t != null, "PIA 里没有 " + name);
                Assert.True(DispIdOf(m) == DispIdOf(t),
                    string.Format("{0}.{1} 的 DispId 与 PIA 不一致：本项目 {2}，PIA {3}",
                        mine.Name, name, DispIdOf(m), DispIdOf(t)));
            }
        }
    }
}
