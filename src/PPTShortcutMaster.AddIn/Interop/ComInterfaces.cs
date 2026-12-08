using System;
using System.Runtime.InteropServices;

namespace PPTShortcutMaster.AddIn.Interop
{
    // ---------------------------------------------------------------------
    // 本机原本没有 Extensibility.dll / Office PIA，因此按类型库定义声明所需的
    // COM 接口。COM 互操作按 GUID 匹配，不依赖程序集标识，
    // 所以自声明与引用 PIA 在运行时是等价的——**前提是 GUID 一个字都不能错**。
    //
    // 本文件所有 GUID / DispId / 封送方式都逐项抄自微软官方 PIA，
    // 校对来源（本机实际存在，可随时复核）：
    //   Extensibility.IDTExtensibility2 / ext_ConnectMode / ext_DisconnectMode
    //     <- C:\Program Files\Microsoft Visual Studio\18\Community\Common7\IDE\
    //        PublicAssemblies\extensibility.dll
    //   Microsoft.Office.Core.IRibbonExtensibility / IRibbonUI / IRibbonControl
    //     <- ...\Shared\Visual Studio Tools for Office\PIA\Office15\Office.dll
    // 并与第三方 NetOffice（OfficeApi.dll / NetOffice.dll）交叉验证过，两者一致。
    //
    // 【曾经踩过的坑，务必读懂再改这个文件】
    // 早期版本把这些 GUID 记错了：IDTExtensibility2 写成 000C0396-…（那其实是
    // IRibbonExtensibility 的 IID），IRibbonExtensibility 写成 000C03A7-…
    // （那是 IRibbonUI 的），IRibbonUI 写成 000C03A9-…，IRibbonUI 的 DispId 也整体
    // 错了一位。整条链像是被平移了一格。
    //
    // 后果是**彻底静默**的：CoCreateInstance 成功、静态构造函数照跑、
    // 实例构造函数照跑、日志一切正常，但 PowerPoint 用真正的
    // IID_IDTExtensibility2（B65AD801-…）做 QueryInterface 时拿到 E_NOINTERFACE，
    // 于是一个回调都不发，把 LoadBehavior 改成 2 后放弃。
    // 不抛异常、不写事件日志、功能区不出现。
    //
    // 更坑的是：自己写个脚本对**自己声明的那个错误 GUID** 做 QueryInterface，
    // 会得到 S_OK，看起来"COM 契约完全正常"。自证式的探测在这里毫无价值，
    // 唯一可靠的对照物是官方 PIA。
    //
    // 另外两条同类约束（也都曾出错）：
    //   · 必须逐个标 [ComVisible(true)]：AssemblyInfo.cs 里有
    //     [assembly: ComVisible(false)]，可见性按类型继承。
    //   · 必须用 InterfaceIsDual：PIA 的 TypeLibType 是 4160
    //     （FDual | FOleAutomation）。PowerPoint 是按类型库编译的原生代码，
    //     拿到指针后走**虚表**调用；声明成 InterfaceIsIDispatch 时交回的指针
    //     只有 IDispatch 那 7 个槽、没有方法槽，QI 照样 S_OK 但一次都调不通。
    //   · 参数封送必须与 PIA 一致：Application / AddInInst 是 IDispatch*
    //     （8 字节裸指针），裸写 object 会被当成 VARIANT（24 字节结构体）封送，
    //     二进制布局不同，虚表调用同样失败。
    //
    // 这三类错误的共同点是：进程内自检全部通过，只有 Office 真去调一次才暴露。
    // tools\verify.ps1 第 4 步做的就是这件事。
    // ---------------------------------------------------------------------

    /// <summary>Extensibility.ext_ConnectMode</summary>
    [ComVisible(true)]
    [Guid("289E9AF1-4973-11D1-AE81-00A0C90F26F4")]
    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5
    }

    /// <summary>Extensibility.ext_DisconnectMode</summary>
    [ComVisible(true)]
    [Guid("289E9AF2-4973-11D1-AE81-00A0C90F26F4")]
    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1,
        ext_dm_UISetupComplete = 2,
        ext_dm_SolutionClosed = 3
    }

    /// <summary>
    /// Extensibility.IDTExtensibility2 — COM 加载项生命周期入口。
    /// IID 来自 Visual Studio 的 Extensibility 类型库，**不是** Office 类型库，
    /// 所以它的 GUID 形态（B65AD801-…-11D0-…）与 Office 那批 000C03xx-… 完全不同。
    /// </summary>
    [ComImport]
    [ComVisible(true)]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [In, MarshalAs(UnmanagedType.IDispatch)] object Application,
            [In] ext_ConnectMode ConnectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [In, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

        [DispId(2)]
        void OnDisconnection(
            [In] ext_DisconnectMode RemoveMode,
            [In, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

        [DispId(4)]
        void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);

        [DispId(5)]
        void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
    }

    /// <summary>Office.IRibbonExtensibility — 提供功能区自定义 XML。</summary>
    [ComImport]
    [ComVisible(true)]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    /// <summary>
    /// Office.IRibbonUI — Office 回传给加载项，用于刷新功能区。
    /// DispId 从 1 开始（Invalidate=1、InvalidateControl=2）；
    /// PIA 里后面还有 InvalidateControlMso=3、ActivateTab=4 等，本项目用不到，
    /// 但**声明顺序必须与 PIA 一致**：dual 接口的虚表槽位就是按声明顺序排的。
    /// </summary>
    [ComImport]
    [ComVisible(true)]
    [Guid("000C03A7-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonUI
    {
        [DispId(1)]
        void Invalidate();

        [DispId(2)]
        void InvalidateControl([In, MarshalAs(UnmanagedType.BStr)] string ControlID);
    }

    /// <summary>Office 功能区回调传入的控件描述对象（只读）。PIA 里 Tag=3，本项目未用。</summary>
    [ComImport]
    [ComVisible(true)]
    [Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }

        [DispId(2)]
        object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
    }
}
