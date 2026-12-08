using System;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using PPTShortcutMaster.AddIn;
using PPTShortcutMaster.AddIn.Interop;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// COM 可见性与接口契约测试。
    ///
    /// 这一组锁的是一类**只有 PowerPoint 真正加载时才会暴露**的错误。
    /// AssemblyInfo.cs 里有 [assembly: ComVisible(false)]，可见性按类型继承。
    /// 曾经出现过：Connect 标了 ComVisible(true)，但它实现的 IDTExtensibility2 没标。
    /// 结果 CoCreateInstance 成功、静态构造函数照跑、日志里留下一行「插件引导完成」，
    /// 而 Office 随后的 QueryInterface(IID_IDTExtensibility2) 返回 E_NOINTERFACE，
    /// 于是一个回调都不调，直接把 LoadBehavior 改写成 2 静默放弃。
    /// 现象是「插件不见了」，没有任何异常，其余 125 个逻辑测试全绿。
    ///
    /// 同理，接口 GUID 或 DispId 写错也是静默失败：Office 靠 GetIDsOfNames / Invoke
    /// 按 DispId 调方法，编号错了只会什么都不发生。
    ///
    /// 注意：本文件只读元数据，不实例化 Connect，因此不会触发它的静态构造函数
    /// （那会在测试进程里装 AssemblyResolve 钩子）。
    /// </summary>
    public class ComVisibilityTests
    {
        private static readonly Assembly AddInAssembly = typeof(Connect).Assembly;

        private static CustomAttributeData Attr(MemberInfo member, string attributeName)
        {
            return member.GetCustomAttributesData()
                         .FirstOrDefault(a => a.AttributeType.Name == attributeName);
        }

        // Assembly 不派生自 MemberInfo，需要单独的重载
        private static CustomAttributeData Attr(Assembly assembly, string attributeName)
        {
            return assembly.GetCustomAttributesData()
                           .FirstOrDefault(a => a.AttributeType.Name == attributeName);
        }

        private static bool IsComVisible(MemberInfo member)
        {
            CustomAttributeData data = Attr(member, "ComVisibleAttribute");
            // 未显式标注时继承程序集级设置，而程序集级是 false
            return data != null && (bool)data.ConstructorArguments[0].Value;
        }

        // ---------------- 可见性 ----------------

        [Fact]
        public void AddIn_Assembly_DefaultsToComInvisible()
        {
            CustomAttributeData data = Attr(AddInAssembly, "ComVisibleAttribute");
            Assert.NotNull(data);
            Assert.False((bool)data.ConstructorArguments[0].Value,
                "程序集级 ComVisible 应为 false：Core / Office / UI 里的类型不该被注册成 COM 组件。" +
                "若确实要改成 true，请同步重新审视本文件其余断言的意义。");
        }

        [Theory]
        // 少标任何一个，Office 就 QueryInterface 不到它，加载项静默不加载
        [InlineData(typeof(Connect))]
        [InlineData(typeof(IDTExtensibility2))]
        [InlineData(typeof(IRibbonExtensibility))]
        [InlineData(typeof(IRibbonUI))]
        [InlineData(typeof(IRibbonControl))]
        [InlineData(typeof(ext_ConnectMode))]
        [InlineData(typeof(ext_DisconnectMode))]
        public void AddIn_ComExposedTypes_AreExplicitlyComVisible(Type type)
        {
            Assert.True(IsComVisible(type),
                type.Name + " 缺少 [ComVisible(true)]。程序集级是 ComVisible(false)，" +
                "该类型会继承为不可见——Connect 少标会导致无法激活；" +
                "接口少标会导致 CCW 不按 IID 暴露它，Office 的 QueryInterface 直接失败。");
        }

        [Fact]
        public void Connect_ImplementsBothOfficeInterfaces()
        {
            Assert.True(typeof(IDTExtensibility2).IsAssignableFrom(typeof(Connect)),
                "Connect 必须实现 IDTExtensibility2，否则 Office 拿不到生命周期回调。");
            Assert.True(typeof(IRibbonExtensibility).IsAssignableFrom(typeof(Connect)),
                "Connect 必须实现 IRibbonExtensibility，否则功能区不会出现。");
        }

        [Fact]
        public void Connect_UsesAutoDualClassInterface()
        {
            CustomAttributeData data = Attr(typeof(Connect), "ClassInterfaceAttribute");
            Assert.NotNull(data);
            Assert.Equal(ClassInterfaceType.AutoDual,
                (ClassInterfaceType)data.ConstructorArguments[0].Value);
            // 功能区回调（GetPausePressed / OnSettingsClick …）是自定义 public 方法，
            // Office 通过 IDispatch::GetIDsOfNames 按名字找它们。
            // ClassInterfaceType.None 不生成可调用的类接口，这些回调会全部静默失效。
        }

        // ---------------- GUID ----------------

        [Theory]
        [InlineData(typeof(IDTExtensibility2), "B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
        [InlineData(typeof(IRibbonExtensibility), "000C0396-0000-0000-C000-000000000046")]
        [InlineData(typeof(IRibbonUI), "000C03A7-0000-0000-C000-000000000046")]
        [InlineData(typeof(IRibbonControl), "000C0395-0000-0000-C000-000000000046")]
        public void Interfaces_UseOfficeTypeLibraryGuids(Type type, string expected)
        {
            CustomAttributeData data = Attr(type, "GuidAttribute");
            Assert.NotNull(data);
            Assert.Equal(new Guid(expected), Guid.Parse((string)data.ConstructorArguments[0].Value));
        }

        [Theory]
        [InlineData(typeof(IDTExtensibility2))]
        [InlineData(typeof(IRibbonExtensibility))]
        [InlineData(typeof(IRibbonUI))]
        [InlineData(typeof(IRibbonControl))]
        public void Interfaces_AreDualAndComImport(Type type)
        {
            CustomAttributeData iface = Attr(type, "InterfaceTypeAttribute");
            Assert.NotNull(iface);

            // 必须是 Dual，不能是 IDispatch。Office 的类型库把这些接口声明为 dual，
            // PowerPoint 是按类型库编译的原生代码，拿到指针后走**虚表**调 OnConnection /
            // GetCustomUI。声明成 InterfaceIsIDispatch 时 CCW 交回的指针只有 IDispatch
            // 的 7 个虚表槽、没有方法槽，于是 QueryInterface 照样 S_OK，
            // 但 Office 一次都调不通，随后静默改写 LoadBehavior 放弃加载。
            // 进程内的 QI 自检验不出这个错误——只有元数据断言和真实加载能。
            Assert.Equal(ComInterfaceType.InterfaceIsDual,
                (ComInterfaceType)iface.ConstructorArguments[0].Value);
            Assert.NotNull(Attr(type, "ComImportAttribute"));
        }

        // ---------------- DispId ----------------

        private static int DispIdOf(Type type, string memberName)
        {
            MemberInfo m = type.GetMember(memberName).FirstOrDefault();
            Assert.True(m != null, type.Name + " 上没有成员 " + memberName);
            CustomAttributeData data = Attr(m, "DispIdAttribute");
            Assert.True(data != null, type.Name + "." + memberName + " 缺少 [DispId]。");
            return (int)data.ConstructorArguments[0].Value;
        }

        [Fact]
        public void IDTExtensibility2_DispatchIds_MatchOfficeTypeLibrary()
        {
            // Office 按 DispId 而非方法名调用，编号错位会调错方法或直接失败
            Assert.Equal(1, DispIdOf(typeof(IDTExtensibility2), "OnConnection"));
            Assert.Equal(2, DispIdOf(typeof(IDTExtensibility2), "OnDisconnection"));
            Assert.Equal(3, DispIdOf(typeof(IDTExtensibility2), "OnAddInsUpdate"));
            Assert.Equal(4, DispIdOf(typeof(IDTExtensibility2), "OnStartupComplete"));
            Assert.Equal(5, DispIdOf(typeof(IDTExtensibility2), "OnBeginShutdown"));
        }

        [Fact]
        public void RibbonInterfaces_DispatchIds_MatchOfficeTypeLibrary()
        {
            Assert.Equal(1, DispIdOf(typeof(IRibbonExtensibility), "GetCustomUI"));
            Assert.Equal(1, DispIdOf(typeof(IRibbonUI), "Invalidate"));
            Assert.Equal(2, DispIdOf(typeof(IRibbonUI), "InvalidateControl"));
            Assert.Equal(1, DispIdOf(typeof(IRibbonControl), "Id"));
            Assert.Equal(2, DispIdOf(typeof(IRibbonControl), "Context"));
        }

        // ---------------- 注册标识 ----------------

        [Fact]
        public void ProgIdAndClassGuid_MatchRegistrationScripts()
        {
            // 这两个值是 COM 激活的唯一依据，并且被**另外两处硬编码**：
            //   tools\register.ps1 / tools\unregister.ps1
            //   installer\PPTShortcutMaster.wxs（build-installer.ps1 也传同样的值）
            // 改了这里却没同步那两处，加载项会静默加载不上。
            Assert.Equal("PPTShortcutMaster.Connect", Connect.ProgId);
            Assert.Equal("7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31", Connect.ClassGuid);

            CustomAttributeData guid = Attr(typeof(Connect), "GuidAttribute");
            Assert.NotNull(guid);
            Assert.Equal(Connect.ClassGuid,
                ((string)guid.ConstructorArguments[0].Value).Trim('{', '}'),
                ignoreCase: true);

            CustomAttributeData progId = Attr(typeof(Connect), "ProgIdAttribute");
            Assert.NotNull(progId);
            Assert.Equal(Connect.ProgId, (string)progId.ConstructorArguments[0].Value);
        }

        [Fact]
        public void RibbonXml_IsPresentAsEmbeddedResource()
        {
            // GetCustomUI 读的就是这个资源名；名字对不上只会返回空字符串，功能区不出现
            const string resourceName = "PPTShortcutMaster.AddIn.Ribbon.xml";
            Assert.Contains(resourceName, AddInAssembly.GetManifestResourceNames());

            using (System.IO.Stream s = AddInAssembly.GetManifestResourceStream(resourceName))
            {
                Assert.NotNull(s);
                Assert.True(s.Length > 0, "Ribbon.xml 资源为空。");
            }
        }

        [Fact]
        public void RibbonXml_EveryCallbackName_ExistsOnConnect()
        {
            // Ribbon.xml 里的回调是按**名字**经 IDispatch 查找的。名字写错不会报错、
            // 不会有日志，只会让那个按钮点了没反应——又一类静默失败。
            string xml;
            using (System.IO.Stream s = AddInAssembly.GetManifestResourceStream("PPTShortcutMaster.AddIn.Ribbon.xml"))
            using (System.IO.StreamReader sr = new System.IO.StreamReader(s, System.Text.Encoding.UTF8))
            {
                xml = sr.ReadToEnd();
            }

            string[] callbackAttributes =
            {
                "onLoad", "onAction", "getPressed", "getLabel", "getImage",
                "getEnabled", "getVisible", "getScreentip", "getSupertip", "getDescription"
            };

            System.Collections.Generic.List<string> names = System.Xml.Linq.XDocument.Parse(xml)
                .Descendants()
                .SelectMany(e => e.Attributes())
                .Where(a => callbackAttributes.Contains(a.Name.LocalName))
                .Select(a => a.Value)
                .Where(v => !string.IsNullOrWhiteSpace(v))
                .Distinct()
                .ToList();

            Assert.NotEmpty(names);
            foreach (string name in names)
            {
                MethodInfo m = typeof(Connect).GetMethod(name,
                    BindingFlags.Public | BindingFlags.Instance);
                Assert.True(m != null,
                    "Ribbon.xml 引用了回调 " + name + "，但 Connect 上没有这个 public 实例方法。" +
                    "PowerPoint 通过 IDispatch 按名字查找它，找不到只会让控件静默失效。");
            }
        }
    }
}
