using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using Microsoft.Win32;

// Load the built EXE, including its embedded payload. No Office activation or real profile install.
internal static class InstallerLifecycle
{
    private const string Prog = "EnhancedSearchAddIn.Connect";
    private const string Pane = "EnhancedSearchAddIn.TaskPaneControl";
    private const string Product = "WordEnhancedSearch";
    private const string Managed = "EnhancedSearchAddIn.dll";
    private const string Word = @"Software\Microsoft\Office\Word\Addins\";
    private const string Apps = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\WordEnhancedSearch";
    private const string Settings = @"Software\WordEnhancedSearch\Setup";
    private const string Res = @"Software\Microsoft\Office\16.0\Word\Resiliency\";
    private static readonly string[] Lists = { @"Software\Kingsoft\Office\WPS\AddinsWL", @"Software\Kingsoft\Office\6.0\wps\AddinsWL" };
    private const string Native = @"native\x64\enhanced_search_core.dll";
    private const string Legacy = @"native\x86\enhanced_search_core.dll";
    private static readonly string[] Files = { Managed, Native, "app.ico", "Uninstall.exe" };
    private static readonly string[] Logs = { "addin.log", "addin.log.1", "addin.log.2" };
    private static readonly string[] Data = { "storage.json", "storage.json.bak", "storage.json.0123456789abcdef0123456789abcdef.tmp" };
    private static string root, local, roaming, logs, bin, version;
    private static Assembly setup;
    private static Type engine;

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private static void Sample(string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        File.WriteAllText(path, "untouched");
    }

    private static void CheckFile(string path, bool present = true)
    {
        Require(present ? File.Exists(path) && File.ReadAllText(path) == "untouched" : !File.Exists(path),
            "Unexpected file state: " + path);
    }

    private static string Fingerprint(string path)
    {
        using (var sha = SHA256.Create())
        using (var file = File.OpenRead(path))
            return BitConverter.ToString(sha.ComputeHash(file));
    }

    private static object Value(string path, string name)
    {
        using (var key = Registry.CurrentUser.OpenSubKey(path))
            return key == null ? null : key.GetValue(name);
    }

    private static void Put(string path, string name, object value)
    {
        using (var key = Registry.CurrentUser.CreateSubKey(path)) key.SetValue(name, value);
    }

    private static void CheckData(bool keep)
    {
        foreach (string name in Data) CheckFile(Path.Combine(roaming, Product, name), keep);
        foreach (string name in Logs) CheckFile(Path.Combine(logs, name), keep);
        CheckFile(Path.Combine(logs, "keep.log"));
        CheckFile(Path.Combine(roaming, Product, "storage.json.keep"));
        CheckFile(Path.Combine(roaming, Product, "storage.json.not-an-id.tmp"));
    }

    private static void CheckOthers()
    {
        foreach (string list in Lists) Require((string)Value(list, "Other.Connect") == "keep", "WPS sibling changed");
        Require((int)Value(Word + "Other.Connect", "LoadBehavior") == 2, "Word sibling changed");
        foreach (string record in new[] { "DisabledItems", "CrashingAddinList" })
            Require((string)Value(Res + record, "Other") == "keep " + Prog, "Office resiliency record changed");
        Require((int)Value(Res + "DoNotDisableAddinList", "Other.Connect") == 1, "Sibling exception changed");
    }

    private static void CheckInstall(string dir, bool wps = true, bool apps = true, int behavior = 3, bool legacy = false)
    {
        Require((string)Value(Settings, "InstallLocation") == dir, "Location not recorded");
        Require((int)Value(Word + Prog, "LoadBehavior") == behavior, "LoadBehavior mismatch");
        Require((string)Value(Apps, "DisplayVersion") == (apps ? version : null), "DisplayVersion mismatch");
        if (apps)
        {
            string uninstall = "\"" + Path.Combine(dir, "Uninstall.exe") + "\" --uninstall";
            Require((string)Value(Apps, "InstallLocation") == dir && (string)Value(Apps, "UninstallString") == uninstall &&
                (string)Value(Apps, "QuietUninstallString") == uninstall + " --silent", "Uninstall registration mismatch");
        }
        foreach (string list in Lists) Require((Value(list, Prog) != null) == wps, "WPS permission mismatch");
        foreach (string name in Files)
        {
            string file = Path.Combine(dir, name);
            Require(File.Exists(file), "Missing file: " + name);
            if (name == "app.ico") continue;
            string input = name == "Uninstall.exe" ? setup.Location : Path.Combine(bin, name);
            Require(Fingerprint(file) == Fingerprint(input), "Payload mismatch: " + name);
        }
        var inventory = (string[])Value(Settings, "Files");
        var expected = new List<string>(Files);
        if (legacy) expected.Add(Legacy);
        Require(inventory.Length == expected.Count, "Incorrect installation inventory length");
        foreach (string name in expected)
        {
            string record = Fingerprint(Path.Combine(dir, name)).Replace("-", "") + " " + name;
            Require(Array.IndexOf(inventory, record) >= 0, "Inventory mismatch: " + name);
        }
        CheckCom(dir);
        CheckOthers();
    }

    private static void CheckCom(string dir)
    {
        // A process-remapped HKCU can share the same test subkey across both views.
        // Verify the x64 classes here. CI checks the real redirected view separately.
        using (var hive = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
        {
            foreach (string prog in new[] { Prog, Pane })
            {
                string id = "{A1E45D10-6C2B-4B9E-9A11-5E80D201000" + (prog == Prog ? "1}" : "2}");
                using (var key = hive.OpenSubKey(@"Software\Classes\" + prog + @"\CLSID"))
                using (var ip = hive.OpenSubKey(@"Software\Classes\CLSID\" + id + @"\InprocServer32"))
                {
                    if (dir == null) Require(key == null && ip == null, "COM registration remains");
                    else Require(key != null && (string)key.GetValue("") == id && ip != null &&
                        (string)ip.GetValue("CodeBase") == "file:///" + Path.Combine(dir, Managed).Replace('\\', '/') &&
                        (string)ip.GetValue("Assembly") == AssemblyName.GetAssemblyName(Path.Combine(dir, Managed)).FullName &&
                        (string)ip.GetValue("ThreadingModel") == "Both", "x64 COM view mismatch: " + prog);
                }
            }
        }
    }

    private static void SetConnectCodeBase(string code)
    {
        using (var hive = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
        using (var ip = hive.OpenSubKey(@"Software\Classes\CLSID\{A1E45D10-6C2B-4B9E-9A11-5E80D2010001}\InprocServer32", true))
            ip.SetValue("CodeBase", code);
    }

    private static void CheckAmbiguousLocation()
    {
        string a = Path.Combine(root, "folder%20name"), b = Path.Combine(root, "folder name");
        string code = "file:///" + Path.Combine(a, Managed).Replace('\\', '/');
        // A '#' or a literal escape in the system TEMP path can make this pair
        // impossible. Never put a fixture outside this worker's test directory.
        if (new Uri(code).LocalPath != Path.Combine(b, Managed))
        {
            Console.WriteLine("SKIP ambiguous URI fixture outside temporary root");
            return;
        }
        Sample(Path.Combine(a, "Uninstall.exe"));
        Sample(Path.Combine(b, "Uninstall.exe"));
        SetConnectCodeBase(code);
        bool refused = false;
        try { engine.GetMethod("GetExistingInstallDir").Invoke(null, null); }
        catch (TargetInvocationException ex)
        {
            var error = ex.InnerException as IOException;
            if (error == null || !error.Message.Contains(a) || !error.Message.Contains(b)) throw;
            refused = true;
        }
        Require(refused, "Ambiguous registration accepted");
        Command(setup, false);
        Command(setup, false, "--uninstall");
        CheckFile(Path.Combine(a, "Uninstall.exe"));
        CheckFile(Path.Combine(b, "Uninstall.exe"));
        Require(Value(Settings, "InstallLocation") == null, "Ambiguous registration wrote settings");
        Console.WriteLine("PASS ambiguous literal and escaped folders rejected before install or uninstall");
    }

    private static void Removed()
    {
        foreach (string path in new[] { Word + Prog, Apps, Settings })
            using (var key = Registry.CurrentUser.OpenSubKey(path)) Require(key == null, "Registration remains: " + path);
        foreach (string list in Lists) Require(Value(list, Prog) == null, "WPS permission remains");
        CheckCom(null);
        CheckOthers();
    }

    private static Assembly Load(string path)
    {
        var asm = Assembly.LoadFile(Path.GetFullPath(path));
        Require(asm.Location == Path.GetFullPath(path), "Unexpected setup image");
        var type = asm.GetType("PluginSetup.InstallerEngine", true);
        foreach (var pair in new Dictionary<string, string> { { "localRoot", local }, { "roamingRoot", roaming } })
        {
            var field = type.GetField(pair.Key, BindingFlags.Static | BindingFlags.NonPublic);
            Require(field != null, "Cannot isolate data roots. Use a current test build.");
            field.SetValue(null, pair.Value);
            Require((string)field.GetValue(null) == pair.Value, "Data root isolation failed");
        }
        Require((string)type.GetMethod("DefaultInstallDir").Invoke(null, null) == Path.Combine(local, Product), "Default folder was not redirected");
        return asm;
    }

    private static void Command(Assembly image, bool success, params string[] options)
    {
        var args = new List<string> { "--silent" };
        args.AddRange(options);
        var error = Console.Error;
        var output = Console.Out;
        using (var log = new StringWriter())
        {
            int code;
            try
            {
                Console.SetError(log);
                Console.SetOut(log);
                code = (int)image.EntryPoint.Invoke(null, new object[] { args.ToArray() });
            }
            finally { Console.SetError(error); Console.SetOut(output); }
            Require(code == (success ? 0 : 1), "Unexpected exit code " + code + " " + log);
        }
    }

    private static void AddLegacyCore(string dir)
    {
        string file = Path.Combine(dir, Legacy);
        Sample(file);
        var inventory = new List<string>((string[])Value(Settings, "Files"));
        inventory.Add(Fingerprint(file).Replace("-", "") + " " + Legacy);
        Put(Settings, "Files", inventory.ToArray());
    }

    private static void Exercise(string mode)
    {
        foreach (string path in Lists) Put(path, "Other.Connect", "keep");
        Put(Word + "Other.Connect", "LoadBehavior", 2);
        Put(Res + "DoNotDisableAddinList", "Other.Connect", 1);
        foreach (string record in new[] { "DisabledItems", "CrashingAddinList" })
            Put(Res + record, "Other", "keep " + Prog);
        foreach (string name in Data) Sample(Path.Combine(roaming, Product, name));
        foreach (string name in Logs) Sample(Path.Combine(logs, name));
        Sample(Path.Combine(logs, "keep.log"));
        Sample(Path.Combine(roaming, Product, "storage.json.keep"));
        Sample(Path.Combine(roaming, Product, "storage.json.not-an-id.tmp"));

        InstallerSandbox.HostImages(root, true, true);
        string dir = Path.Combine(root, "混用 100% & files");
        if (mode == "--activation")
        {
            dir = Path.Combine(root, "插件 #1 100% & %20");
            Command(setup, true, "--dir=" + dir);
            CheckInstall(dir);
            InstallerActivation.Check(dir, Prog, Pane, Managed);
            CheckInstall(dir);
            CheckData(true);
            return; // The parent removes this worker's temporary files after the DLLs unload.
        }
        if (mode == "--wizard")
        {
            InstallerWizard.Run(setup, dir, () => CheckInstall(dir, false), () =>
            {
                Removed();
                CheckData(true);
                Require(!Directory.Exists(dir), "Wizard left installed files.");
            });
            return;
        }
        InstallerSandbox.HostImages(root, false, false);
        Command(setup, false, "--dir=" + dir);
        Require(!Directory.Exists(dir), "32-bit hosts caused an installation");
        Removed();
        InstallerSandbox.HostImages(root, true, false);
        Command(setup, true, "--dir=" + dir);
        CheckInstall(dir, false);
        Require((int)Value(Settings, "Word") == 1 && (int)Value(Settings, "WPS") == 0, "Expected Word only");
        Command(setup, true, "--uninstall");
        Removed();
        InstallerSandbox.HostImages(root, false, true);
        Command(setup, true, "--dir=" + dir);
        CheckInstall(dir);
        Require((int)Value(Settings, "Word") == 0 && (int)Value(Settings, "WPS") == 1, "Expected WPS only");
        InstallerSandbox.HostImages(root, false, false);
        Command(setup, false);
        CheckInstall(dir);
        Command(setup, true, "--uninstall");
        Removed();
        InstallerSandbox.HostImages(root, true, true);
        Console.WriteLine("PASS incompatible hosts refused before writes, mixed hosts filtered, uninstall still available");
        string collision = Path.Combine(root, "conflict");
        Sample(Path.Combine(collision, "app.ico"));
        Command(setup, false, "--dir=" + collision);
        CheckFile(Path.Combine(collision, "app.ico"));
        Require(!File.Exists(Path.Combine(collision, Managed)), "Partial install after a naming conflict");
        Command(setup, true, "--uninstall", "--dir=" + collision);
        CheckFile(Path.Combine(collision, "app.ico"));
        Removed();
        Console.WriteLine("PASS unregistered directory and foreign file collision protected");

        dir += " #1 %20";
        string sample = Path.Combine(dir, "MY-SYNTHETIC-SIBLING.txt");
        string nested = Path.Combine(dir, "Unrelated", "sentinel.txt");
        Sample(sample);
        Sample(nested);
        Command(setup, true, "--dir=" + dir);
        CheckInstall(dir);
        CheckData(true);
        Require(!Directory.Exists(Path.GetDirectoryName(Path.Combine(dir, Legacy))), "Fresh setup installed a legacy core");
        Console.WriteLine("PASS fresh setup v" + version + ", x64 classes and core only, Word LoadBehavior 3, both WPS lists and Apps entry");

        // Model the previous installer with its old Apps entry and no file inventory.
        Registry.CurrentUser.DeleteSubKeyTree(Settings);
        Put(Apps, "DisplayVersion", "1.2.0");
        Put(Word + Prog, "LoadBehavior", 2);
        Put(Res + "DoNotDisableAddinList", Prog, 1);
        using (File.Open(Path.Combine(dir, Native), FileMode.Open, FileAccess.Read, FileShare.None))
            Command(setup, false);
        Require(Value(Settings, "InstallLocation") == null, "Blocked legacy upgrade wrote settings");
        Command(setup, true);
        CheckInstall(dir, true, true, 2);
        Command(setup, false, "--uninstall", "--dir=" + collision);
        CheckInstall(dir, true, true, 2);
        CheckFile(Path.Combine(collision, "app.ico"));
        Console.WriteLine("PASS legacy upgrade retried after lock, opt-out retained, mismatched path refused");

        object inventory = Value(Settings, "Files");
        Put(Settings, "Files", new[] { new string('A', 64) + @" ..\outside.txt" });
        Command(setup, false);
        Command(setup, false, "--uninstall");
        Put(Settings, "Files", inventory);
        CheckInstall(dir, true, true, 2);
        CheckFile(sample);
        CheckFile(nested);
        Console.WriteLine("PASS invalid inventory refused before upgrade or removal");

        string locked = Path.Combine(dir, Native);
        using (File.Open(locked, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            Command(setup, false);
            Command(setup, false, "--uninstall");
        }
        CheckInstall(dir, true, true, 2);
        CheckData(true);
        Console.WriteLine("PASS busy binary stopped upgrade and uninstall without disturbing old files or settings");

        // Simulate a previous dual-architecture inventory and a failure after registration.
        AddLegacyCore(dir);
        var installer = engine.GetMethod("Install");
        var injected = new InvalidOperationException("test after registration");
        Action<int, string> failure = (progress, message) => { if (progress == 94) throw injected; };
        bool observed = false;
        try { installer.Invoke(null, new object[] { dir, true, false, false, failure }); }
        catch (TargetInvocationException ex) { if (ex.InnerException != injected) throw; observed = true; }
        Require(observed, "Missing rollback test checkpoint");
        CheckFile(Path.Combine(dir, Legacy));
        CheckInstall(dir, true, true, 2, true);
        CheckData(true);
        Command(setup, true);
        CheckInstall(dir, true, true, 2);
        Require(!Directory.Exists(Path.GetDirectoryName(Path.Combine(dir, Legacy))), "Retired core left behind");
        Console.WriteLine("PASS verified legacy core restored on rollback and removed on upgrade");
        Require(Directory.GetFiles(dir, "*.setup-*", SearchOption.AllDirectories).Length == 0, "Setup backup leaked after rollback");
        Console.WriteLine("PASS failed upgrade rolled back files, WPS values, Apps and COM registration");

        File.Delete(locked);
        installer.Invoke(null, new object[] { dir, true, false, false, null });
        CheckInstall(dir, false, false, 2);
        Command(setup, true);
        CheckInstall(dir, false, false, 2);
        CheckData(true);
        Console.WriteLine("PASS missing DLL repaired and Word-only / no Apps choices preserved across silent reinstall");

        // Literal '#', '%20' and space characters must identify the original folder even
        // when no Apps entry exists and the private setup record is no longer available.
        Registry.CurrentUser.DeleteSubKeyTree(Settings);
        Command(setup, true);
        CheckInstall(dir, false, false, 2);
        Console.WriteLine("PASS literal CodeBase recovered without truncation or URL decoding");

        // A v1.2 install stored an escaped URI instead. It must upgrade in place.
        Registry.CurrentUser.DeleteSubKeyTree(Settings);
        CheckAmbiguousLocation();
        SetConnectCodeBase(new Uri(Path.Combine(dir, Managed)).AbsoluteUri);
        Command(setup, true);
        CheckInstall(dir, false, false, 2);
        Console.WriteLine("PASS legacy escaped Word-only registration upgraded without enabling WPS or adding an Apps entry");

        Sample(Path.Combine(dir, "app.ico"));
        Command(setup, true, "--uninstall");
        Command(setup, true, "--uninstall");
        Removed();
        CheckFile(sample);
        CheckFile(nested);
        CheckFile(Path.Combine(dir, "app.ico"));
        foreach (string name in Files)
            if (name != "app.ico") Require(!File.Exists(Path.Combine(dir, name)), "Leftover: " + name);
        Require(Value(Res + "DoNotDisableAddinList", Prog) == null, "Legacy exception remains");
        CheckData(true);
        Console.WriteLine("PASS repeat uninstall preserved edited files, unrelated root and nested files, preferences and logs");

        Command(setup, true);
        CheckInstall(Path.Combine(local, Product));
        Command(setup, true, "--uninstall");
        Removed();
        CheckData(true);
        Command(setup, true);
        Command(setup, true, "--uninstall", "--purge");
        Removed();
        CheckData(false);
        Console.WriteLine("PASS default location retained data on normal uninstall, explicit purge removed only known settings and logs");

        string clean = Path.Combine(root, "clean");
        Command(setup, true, "--dir=" + clean);
        Command(setup, true, "--uninstall");
        Require(!Directory.Exists(clean), "Clean package directory was not removed");
        Removed();

        Command(setup, true, "--dir=" + clean);
        AddLegacyCore(clean);
        string custom = Path.Combine(clean, Legacy);
        string neighbor = Path.Combine(Path.GetDirectoryName(custom), "notes.txt");
        Sample(neighbor);
        File.WriteAllText(custom, "user replacement");
        Command(setup, true);
        CheckInstall(clean);
        Command(setup, true, "--uninstall");
        Removed();
        CheckFile(neighbor);
        Require(File.ReadAllText(custom) == "user replacement", "Modified legacy file was deleted");
        Console.WriteLine("PASS upgrade and uninstall preserved a modified legacy core and its sibling");

        string self = Path.Combine(root, "self 100% & 中文");
        Sample(Path.Combine(self, "keep.txt"));
        Command(setup, true, "--dir=" + self);
        Command(Load(Path.Combine(self, "Uninstall.exe")), true);
        Removed();
        CheckFile(Path.Combine(self, "keep.txt"));
        Require(!File.Exists(Path.Combine(self, Managed)), "Self uninstall did not remove the DLL");
        Console.WriteLine("PASS clean external uninstall, installed Uninstall.exe dispatch and shared folder preservation");
    }

    [STAThread]
    public static int Main(string[] args)
    {
        try
        {
            root = AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
            Require((args.Length == 2 || (args.Length == 3 && (args[2] == "--wizard" || args[2] == "--activation"))) &&
                Path.GetFileName(root).StartsWith("es_install_test_")
                && !File.GetAttributes(root).HasFlag(FileAttributes.ReparsePoint), "Run via installer-lifecycle.ps1");
            local = Path.Combine(root, "Local");
            roaming = Path.Combine(root, "Roaming");
            logs = Path.Combine(local, Product, "logs");
            bin = args[1];
            InstallerSandbox.Run(() =>
            {
                setup = Load(args[0]);
                engine = setup.GetType("PluginSetup.InstallerEngine", true);
                version = (string)setup.GetType("PluginSetup.SetupConfig", true).GetField("Version").GetRawConstantValue();
                Require(Path.GetFileName(setup.Location) == Product + "-Setup-v" + version + ".exe", "Setup version mismatch");
                foreach (var file in new[] { setup.Location, Path.Combine(bin, Managed) })
                {
                    var info = System.Diagnostics.FileVersionInfo.GetVersionInfo(file);
                    Require(info.ProductVersion == version && info.FileVersion == version + ".0" &&
                        AssemblyName.GetAssemblyName(file).Version.ToString() == version + ".0", "Version mismatch: " + file);
                }
                Require(AssemblyName.GetAssemblyName(setup.Location).ProcessorArchitecture == ProcessorArchitecture.Amd64 &&
                        AssemblyName.GetAssemblyName(Path.Combine(bin, Managed)).ProcessorArchitecture == ProcessorArchitecture.Amd64,
                        "Setup and COM library must target x64");
                Console.WriteLine("PASS x64 setup and COM assembly, filename, product, file and assembly versions v" + version);
                Exercise(args.Length == 3 ? args[2] : "");
            });
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }
}
