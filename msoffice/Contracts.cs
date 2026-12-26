using System;
using System.Runtime.InteropServices;

[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyVersion("0.4.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("0.4.0.2")]
[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("TwoDrive.Office.HostSmoke")]

namespace TwoDrive.Office
{
    // Office's documented COM add-in interfaces; no version-specific PIA needed.
    [ComImport, ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application,
            [In] int connectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int removeMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport, ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    public interface IDocument
    {
        string Key { get; }
        string FullName { get; }
        bool Saved { get; }
        bool Eligible { get; }
        void Save();
    }

    // Readiness is transient and can be checked without reopening a package.
    public interface IHostReadiness
    {
        string BusyStatus { get; }
    }

    public interface IRootGuard
    {
        void Validate(string fullName);
    }
}
