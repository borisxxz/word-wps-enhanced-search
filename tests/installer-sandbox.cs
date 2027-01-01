using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32;

// Process-only HKCU redirection. Run in a dedicated worker, never in the user's PowerShell.
internal static class InstallerSandbox
{
    private const string Marker = "EsInstallerTestOwner";
    private static readonly IntPtr CurrentUser = new IntPtr(unchecked((int)0x80000001));
    [DllImport("advapi32.dll")]
    private static extern int RegOverridePredefKey(IntPtr key, IntPtr replacement);

    private static void Override(IntPtr replacement)
    {
        int error = RegOverridePredefKey(CurrentUser, replacement);
        if (error != 0) throw new Win32Exception(error);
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
                    Override(key.Handle.DangerousGetHandle());
                    mapped = true;
                    Verify(id);
                    Console.WriteLine("PASS isolated HKCU verified in default, 32-bit and 64-bit views");
                    test();
                    Verify(id);
                }
                finally
                {
                    if (mapped) { Override(IntPtr.Zero); mapped = false; }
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
