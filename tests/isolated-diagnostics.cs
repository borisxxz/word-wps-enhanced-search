using System;
using System.IO;
using System.Reflection;

// Only call this inside a standalone test process. Keep using the packaged add-in DLL.
public static class IsolatedDiagnostics
{
    public static void Redirect(Assembly addin, string root)
    {
        var logger = addin.GetType("EnhancedSearchAddIn.DiagLog", true);
        var directory = logger.GetField("_logDirectory", BindingFlags.NonPublic | BindingFlags.Static);
        if (directory == null) throw new InvalidOperationException("Rebuild the add-in to isolate diagnostics.");
        var expected = Path.Combine(root, "logs");
        directory.SetValue(null, expected);
        if ((string)logger.GetProperty("LogDir").GetValue(null, null) != expected)
            throw new InvalidOperationException("Unexpected diagnostics directory.");
    }

    public static void Verify(string root)
    {
        if (!File.Exists(Path.Combine(root, "logs", "addin.log")))
            throw new InvalidOperationException("No private native bootstrap log.");
        Console.WriteLine("[PASS] Native diagnostics in the temporary test folder.");
    }
}
