using System;
using System.Reflection;
using System.Runtime.InteropServices;

[assembly: ComVisible(false)]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]
[assembly: AssemblyProduct("OfficeGit")]
[assembly: AssemblyTitle("OfficeGit (Word / PPT / Excel / Visio) 四合一版本控制插件套件")]

namespace OfficeGit
{
    public enum OfficeHostKind
    {
        PowerPoint = 1,
        Excel = 2,
        Visio = 3,
        Word = 4
    }

    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object application,
            int connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(2)]
        void OnDisconnection(
            int removeMode,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(4)]
        void OnStartupComplete(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(5)]
        void OnBeginShutdown(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport, Guid("000C0395-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }

        [DispId(2)]
        object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

        [DispId(3)]
        string Tag { [return: MarshalAs(UnmanagedType.BStr)] get; }
    }

    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComImport, Guid("000C033D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICTPFactory
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.Interface)]
        object CreateCTP(
            [MarshalAs(UnmanagedType.BStr)] string ctpAxID,
            [MarshalAs(UnmanagedType.BStr)] string ctpTitle,
            [MarshalAs(UnmanagedType.Struct)] object ctpParentWindow);
    }

    [ComImport, Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)]
        void CTPFactoryAvailable([MarshalAs(UnmanagedType.Interface)] ICTPFactory CTPFactoryInst);
    }

    [ComVisible(true), Guid("A19C4E11-6B42-4D9A-9A11-3F8E52C40010"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IOfficeGitActions
    {
        [DispId(1)] void OnTogglePane([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(2)] void OnQuickCommit([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void OnSmartCommit([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(4)] void OnSemanticDiff([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(5)] void OnRestoreVersion([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(6)] void OnExportVersion([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(7)] void OnCreateBranch([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(8)] void OnSwitchBranch([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(9)] void OnToggleRepoMode([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(10)] void OnConfigureRemote([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(11)] void OnPullRemote([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(12)] void OnPushRemote([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(13)] void OnOpenRepoFolder([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(14)] void OnAbout([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(15)] void OnRibbonLoad([MarshalAs(UnmanagedType.IDispatch)] object ribbon);
        [DispId(16)] [return: MarshalAs(UnmanagedType.BStr)] string GetModeLabel([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(17)] [return: MarshalAs(UnmanagedType.BStr)] string GetBranchLabel([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(18)] void ActivateOfficeGitTab();
        [DispId(19)] void OnPreviewVersion([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(20)] void OnUndoRestore([MarshalAs(UnmanagedType.IDispatch)] object control);
    }
}
