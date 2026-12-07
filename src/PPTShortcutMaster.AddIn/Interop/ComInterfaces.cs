using System;
using System.Runtime.InteropServices;

namespace PPTShortcutMaster.AddIn.Interop
{
    // ---------------------------------------------------------------------
    // 本机没有 Extensibility.dll / Office PIA，因此直接按类型库定义声明所需的
    // COM 接口。COM 互操作按 GUID 匹配，不依赖程序集标识，
    // 所以自声明与引用 PIA 在运行时是等价的。
    //
    // DispId 必须与 Office 类型库一致：Office 通过 IDispatch::GetIDsOfNames /
    // Invoke 调用这些方法，编号错了会静默失败。
    // ---------------------------------------------------------------------

    /// <summary>Extensibility.ext_ConnectMode</summary>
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
    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1,
        ext_dm_UISetupComplete = 2,
        ext_dm_SolutionClosed = 3
    }

    /// <summary>Extensibility.IDTExtensibility2 — COM 加载项生命周期入口。</summary>
    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom);

        [DispId(2)]
        void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate(ref Array custom);

        [DispId(4)]
        void OnStartupComplete(ref Array custom);

        [DispId(5)]
        void OnBeginShutdown(ref Array custom);
    }

    /// <summary>Office.IRibbonExtensibility — 提供功能区自定义 XML。</summary>
    [ComImport]
    [Guid("000C03A7-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        string GetCustomUI(string RibbonID);
    }

    /// <summary>Office.IRibbonUI — Office 回传给加载项，用于刷新功能区。</summary>
    [ComImport]
    [Guid("000C03A9-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonUI
    {
        [DispId(2)]
        void Invalidate();

        [DispId(3)]
        void InvalidateControl(string ControlID);
    }

    /// <summary>Office 功能区回调传入的控件描述对象（只读）。</summary>
    [ComImport]
    [Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { get; }

        [DispId(2)]
        object Context { get; }
    }
}
