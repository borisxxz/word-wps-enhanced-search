// Exercise the actual installed classes in a dedicated STA without starting Office.
// Read the installer's temporary COM registration through the mapped roots. Only
// the CLR class factory is exercised here. The Windows COM resolver and Office's
// automatic loading policy belong to the separate InstalledWord/WPS tests.
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml;
using Microsoft.Win32;
using EnhancedSearchAddIn;

internal static class InstallerActivation
{
    [ComImport, Guid("00000001-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IClassFactory
    {
        void CreateInstance(IntPtr outer, ref Guid iid, out IntPtr value);
        void LockServer([MarshalAs(UnmanagedType.Bool)] bool locked);
    }

    [DllImport("mscoree.dll", ExactSpelling = true, PreserveSig = false)]
    static extern void DllGetClassObject(ref Guid clsid, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IClassFactory factory);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr GetModuleHandle(string name);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    static extern int GetModuleFileName(IntPtr module, StringBuilder path, int length);

    static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    static object Activate(string prog, string name, string path)
    {
        Guid id = Guid.Empty;
        IClassFactory factory = null;
        // Keep machine-wide services (e.g. WinForms and system providers) available
        // during construction. Only the CLR factory lookup needs the private roots.
        InstallerSandbox.WithClasses(() =>
        {
            using (var key = Registry.ClassesRoot.OpenSubKey(prog + @"\CLSID"))
            {
                Require(key != null, "Missing isolated ProgID: " + prog);
                id = new Guid((string)key.GetValue(""));
            }
            string server = @"CLSID\" + id.ToString("B") + @"\InprocServer32";
            using (var key = Registry.ClassesRoot.OpenSubKey(server))
            using (var machine = Registry.LocalMachine.OpenSubKey(@"Software\Classes\" + server))
            {
                foreach (var registration in new[] { key, machine })
                    Require(registration != null && (string)registration.GetValue("") == "mscoree.dll" &&
                        (string)registration.GetValue("Class") == "EnhancedSearchAddIn." + name &&
                        (string)registration.GetValue("CodeBase") == "file:///" + path.Replace('\\', '/'),
                        "Unexpected COM server for " + prog);
            }
            Guid factoryId = typeof(IClassFactory).GUID;
            DllGetClassObject(ref id, ref factoryId, out factory);
        });

        IntPtr ptr;
        var iid = new Guid("00000000-0000-0000-C000-000000000046"); // IUnknown
        try { factory.CreateInstance(IntPtr.Zero, ref iid, out ptr); }
        finally { Marshal.ReleaseComObject(factory); }
        try
        {
            object value = Marshal.GetObjectForIUnknown(ptr);
            Type type = value.GetType();
            Require(type.GUID == id && type.FullName == "EnhancedSearchAddIn." + name &&
                String.Equals(type.Assembly.Location, path, StringComparison.OrdinalIgnoreCase),
                "COM did not activate the installed " + name + " class: " + type.FullName);
            if (name == "Connect")
            {
                RequireInterface(ptr, "B65AD801-ABAF-11D0-BB8B-00A0C90F2744", "IDTExtensibility2");
                RequireInterface(ptr, "000C0396-0000-0000-C000-000000000046", "IRibbonExtensibility");
                RequireInterface(ptr, "000C033E-0000-0000-C000-000000000046", "ICustomTaskPaneConsumer");
            }
            else RequireInterface(ptr, "00000112-0000-0000-C000-000000000046", "IOleObject");
            Console.WriteLine("PASS CLR class factory, installed DLL and COM interfaces for " + prog);
            return value;
        }
        finally { Marshal.Release(ptr); }
    }

    static void RequireInterface(IntPtr ptr, string text, string name)
    {
        var iid = new Guid(text);
        IntPtr value;
        Require(Marshal.QueryInterface(ptr, ref iid, out value) == 0 && value != IntPtr.Zero, "Missing " + name);
        Marshal.Release(value);
    }

    public static void Check(string dir, string prog, string paneId, string dll)
    {
        string path = Path.Combine(dir, dll);
        foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies())
            Require(assembly.GetName().Name != Path.GetFileNameWithoutExtension(dll), "Add-in preloaded before COM.");
        object connection = null, pane = null;
        try
        {
            connection = Activate(prog, "Connect", path);
            IsolatedDiagnostics.Redirect(connection.GetType().Assembly, dir);
            pane = Activate(paneId, "SearchPaneControl", path);
            // Bind this worker's callback interfaces to the exact LoadFrom assembly
            // returned by the class factory. Do not help the activation itself resolve.
            var loaded = connection.GetType().Assembly;
            ResolveEventHandler bind = (s, e) => e.Name == loaded.FullName ? loaded : null;
            AppDomain.CurrentDomain.AssemblyResolve += bind;
            try { Callbacks(connection, pane, dir); }
            finally { AppDomain.CurrentDomain.AssemblyResolve -= bind; }
            IsolatedDiagnostics.Verify(dir);
            Require(!File.ReadAllText(Path.Combine(dir, "logs", "addin.log")).Contains("[ERROR]"),
                "Plugin reported an initialization failure.");
        }
        finally { if (pane != null) ((IDisposable)pane).Dispose(); }
    }

    sealed class RibbonButton : IRibbonControl
    {
        public string Id { get; set; }
        public object Context { get { return null; } }
        public string Tag { get { return ""; } }
    }

    // Delay binding to the managed interfaces until both COM activations are verified.
    [MethodImpl(MethodImplOptions.NoInlining)]
    static void Callbacks(object addin, object pane, string dir)
    {
        var connect = (Connect)addin;
        var lifecycle = (IDTExtensibility2)connect;
        Array custom = new object[0];
        lifecycle.OnConnection(new object(), ext_ConnectMode.ext_cm_Startup, null, ref custom);
        try
        {
            lifecycle.OnStartupComplete(ref custom);
            var xml = new XmlDocument { XmlResolver = null };
            xml.LoadXml(((IRibbonExtensibility)connect).GetCustomUI("Microsoft.Word.Document"));
            var buttons = xml.SelectNodes("//*[@getImage='GetRibbonImage']");
            Require(buttons.Count >= 4, "Ribbon buttons missing.");
            foreach (XmlElement button in buttons)
            {
                Require(connect.GetType().GetMethod(button.GetAttribute("onAction")) != null, "Missing ribbon action.");
                var icon = connect.GetRibbonImage(new RibbonButton { Id = button.GetAttribute("id") });
                Require(icon != null && Marshal.IsComObject(icon), "Invalid ribbon icon.");
                Marshal.ReleaseComObject(icon);
            }
            Require(pane is SearchPaneControl && ((SearchPaneControl)pane).Controls.Count > 0, "Pane has no controls.");
            const string arch = "x64";
            string file = "enhanced_search_core.dll";
            var module = GetModuleHandle(file);
            var actual = new StringBuilder(1024);
            Require(module != IntPtr.Zero && GetModuleFileName(module, actual, actual.Capacity) > 0 &&
                String.Equals(actual.ToString(), Path.Combine(dir, "native", arch, file), StringComparison.OrdinalIgnoreCase),
                "Startup did not load the installed " + arch + " core.");
            var result = (Dictionary<string, object>)RustCoreBridge.Invoke("get_macros", null);
            Require(((ICollection)result["macros"]).Count >= 10, "Unexpected result from installed core.");
            Console.WriteLine("PASS simulated startup, {0} ribbon actions and icons, pane controls and installed {1} core", buttons.Count, arch);
        }
        finally
        {
            lifecycle.OnBeginShutdown(ref custom);
            lifecycle.OnDisconnection(ext_DisconnectMode.ext_dm_HostShutdown, ref custom);
        }
    }
}
