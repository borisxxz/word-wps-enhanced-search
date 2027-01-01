using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32;

// Process-only HKCU redirection. Run in a dedicated worker, never in the user's PowerShell.
internal static class InstallerSandbox
{
    private const string Marker = "EsInstallerTestOwner";
    private static readonly IntPtr CurrentUser = new IntPtr(unchecked((int)0x80000001));
    private static RegistryKey testRoot;
    [DllImport("advapi32.dll")]
    private static extern int RegOverridePredefKey(IntPtr key, IntPtr replacement);

    private static void Override(IntPtr root, IntPtr replacement)
    {
        int error = RegOverridePredefKey(root, replacement);
        if (error != 0) throw new Win32Exception(error);
    }

    private static void WithRoot(RegistryHive hive, RegistryKey root, RegistryKey replacement, string id, Action test)
    {
        IntPtr handle = new IntPtr((int)hive);
        Override(handle, replacement.Handle.DangerousGetHandle());
        try
        {
            if ((string)root.GetValue(Marker) != id)
                throw new InvalidOperationException("Missing test mapping: " + root.Name);
            test();
        }
        finally
        {
            Override(handle, IntPtr.Zero);
            if ((string)root.GetValue(Marker) == id)
                throw new InvalidOperationException("Test mapping remains: " + root.Name);
        }
    }

    // Elevated CI workers can resolve COM classes via HKLM\Software\Classes.
    // Both lookups must see the same private registration. Restore both roots
    // before running any add-in callbacks. Never install into the machine hive.
    public static void WithClasses(Action activate)
    {
        string id = Registry.CurrentUser.GetValue(Marker) as string;
        Guid token;
        if (!Guid.TryParseExact(id, "N", out token) || testRoot == null || (string)testRoot.GetValue(Marker) != id)
            throw new InvalidOperationException("Not in an installer test.");
        Verify(id);
        using (var classes = Registry.CurrentUser.OpenSubKey(@"Software\Classes", true))
        {
            if (classes == null || classes.GetValue(Marker) != null) throw new InvalidOperationException("Expected private classes.");
            classes.SetValue(Marker, id);
            try
            {
                WithRoot(RegistryHive.LocalMachine, Registry.LocalMachine, testRoot, id, () =>
                    WithRoot(RegistryHive.ClassesRoot, Registry.ClassesRoot, classes, id, activate));
            }
            finally { classes.DeleteValue(Marker); }
        }
        Console.WriteLine("PASS process-only HKLM and HKCR mapped to test registration and restored");
    }

    private static void Verify(string id)
    {
        if ((string)Registry.CurrentUser.GetValue(Marker) != id)
            throw new InvalidOperationException("HKCU sandbox identity check failed.");
        foreach (RegistryView view in new[] { RegistryView.Registry32, RegistryView.Registry64 })
        {
            using (var key = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                if ((string)key.GetValue(Marker) != id)
                    throw new InvalidOperationException("Unmapped HKCU view: " + view);
        }
    }

    // PE header fixtures under a temporary directory in a mapped HKCU. They are never executed.
    public static void HostImages(string root, bool word64, bool wps64)
    {
        string token = Registry.CurrentUser.GetValue(Marker) as string;
        Guid owner;
        if (!Guid.TryParseExact(token, "N", out owner)) throw new InvalidOperationException("Unmapped test HKCU.");
        Verify(token);
        foreach (string exe in new[] { "WINWORD.EXE", "wps.exe" })
        {
            bool x64 = exe == "WINWORD.EXE" ? word64 : wps64;
            string dir = Directory.CreateDirectory(Path.Combine(root, "Host images " + token, x64 ? "A" : "B")).FullName;
            string path = Path.Combine(dir, exe);
            if (!File.Exists(path))
            {
                using (var writer = new BinaryWriter(new FileStream(path, FileMode.CreateNew, FileAccess.Write)))
                {
                    writer.Write((ushort)0x5a4d);
                    writer.BaseStream.Position = 0x3c;
                    writer.Write(64);
                    writer.Write(0x4550);
                    writer.Write((ushort)(x64 ? 0x8664 : 0x014c));
                    writer.BaseStream.Position = 88;
                    writer.Write((ushort)(x64 ? 0x20b : 0x10b));
                }
            }
            using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\" + exe))
                key.SetValue("", "\"" + path + "\"");
        }
    }

    public static void Run(Action test)
    {
        string id = Guid.NewGuid().ToString("N");
        string path = @"Software\EsInstallerTest" + id;
        using (var collision = Registry.CurrentUser.OpenSubKey(path))
            if (collision != null) throw new InvalidOperationException("Registry path already exists.");
        bool mapped = false;
        try
        {
            using (var key = Registry.CurrentUser.CreateSubKey(path))
            {
                key.SetValue(Marker, id);
                try
                {
                    Override(CurrentUser, key.Handle.DangerousGetHandle());
                    mapped = true;
                    Verify(id);
                    Console.WriteLine("PASS isolated HKCU verified in default, 32-bit and 64-bit views");
                    testRoot = key;
                    try { test(); }
                    finally { testRoot = null; }
                    Verify(id);
                }
                finally
                {
                    if (mapped) { Override(CurrentUser, IntPtr.Zero); mapped = false; }
                }
            }
        }
        finally
        {
            if (!mapped)
            {
                using (var check = Registry.CurrentUser.OpenSubKey(path))
                    if (check == null || (string)check.GetValue(Marker) != id)
                        throw new InvalidOperationException("Cannot confirm test registry key ownership.");
                Registry.CurrentUser.DeleteSubKeyTree(path);
                using (var remaining = Registry.CurrentUser.OpenSubKey(path))
                    if (remaining != null) throw new InvalidOperationException("Test registry key remains.");
                Console.WriteLine("PASS isolated test key removed");
            }
        }
    }
}
