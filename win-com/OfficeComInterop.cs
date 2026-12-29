using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;

namespace EnhancedSearchAddIn
{
    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1,
        ext_dm_UISetupComplete = 2,
        ext_dm_SolutionClosed = 3
    }

    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [In, MarshalAs(UnmanagedType.IDispatch)] object Application,
            [In] ext_ConnectMode ConnectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(2)]
        void OnDisconnection(
            [In] ext_DisconnectMode RemoveMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(4)]
        void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(5)]
        void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    [ComImport]
    [Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }

        [DispId(2)]
        object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

        [DispId(3)]
        string Tag { [return: MarshalAs(UnmanagedType.BStr)] get; }
    }

    [ComImport]
    [Guid("000C033D-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICTPFactory
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        object CreateCTP(
            [In, MarshalAs(UnmanagedType.BStr)] string CTPAxID,
            [In, MarshalAs(UnmanagedType.BStr)] string CTPTitle,
            [In, Optional, MarshalAs(UnmanagedType.Struct)] object CTPParentWindow);
    }

    [ComImport]
    [Guid("000C033E-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)]
        void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.Interface)] ICTPFactory CTPFactoryInst);
    }

    internal static class NativeBootstrap
    {
        private static readonly object InitLock = new object();
        private static volatile bool _initialized;

        private const uint LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR = 0x00000100;
        private const uint LOAD_LIBRARY_SEARCH_DEFAULT_DIRS = 0x00001000;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibraryEx(string lpFileName, IntPtr hFile, uint dwFlags);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibrary(string lpFileName);

        public static string AssemblyDir
        {
            get
            {
                // Prefer Location (immune to '#' truncation in Uri(CodeBase))
                string loc = Assembly.GetExecutingAssembly().Location;
                if (!string.IsNullOrEmpty(loc)) return Path.GetDirectoryName(loc);
                string codeBase = (Assembly.GetExecutingAssembly().CodeBase ?? "").Replace("#", "%23");
                return Path.GetDirectoryName(new Uri(codeBase).LocalPath);
            }
        }

        public static void EnsureInitialized()
        {
            if (_initialized) return;
            lock (InitLock)
            {
                if (_initialized) return;
                string arch = IntPtr.Size == 8 ? "x64" : "x86";
                string rustDll = Path.Combine(AssemblyDir, "native", arch, "enhanced_search_core.dll");
                string candidate = File.Exists(rustDll) ? rustDll : Path.Combine(AssemblyDir, "enhanced_search_core.dll");
                if (!File.Exists(candidate))
                {
                    string hint = arch == "x86"
                        ? "当前 Office/WPS 为 32 位，缺少 native\\x86\\enhanced_search_core.dll。请使用 64 位 Office/WPS 或编译 32 位 Rust 核心。"
                        : "缺少 64 位核心文件：" + rustDll;
                    DiagLog.Error("NativeBootstrap", hint);
                    throw new DllNotFoundException(hint);
                }
                IntPtr h = LoadLibraryEx(candidate, IntPtr.Zero, LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR | LOAD_LIBRARY_SEARCH_DEFAULT_DIRS);
                if (h == IntPtr.Zero) h = LoadLibrary(candidate);
                if (h == IntPtr.Zero)
                {
                    int err = Marshal.GetLastWin32Error();
                    string msg = string.Format("Failed to load {0} (Win32 error {1}, arch={2})", candidate, err, arch);
                    DiagLog.Error("NativeBootstrap", msg);
                    throw new InvalidOperationException(msg);
                }
                DiagLog.Info("NativeBootstrap", "Loaded " + candidate + " (" + arch + ")");
                _initialized = true;
            }
        }
    }
}
