using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;

namespace PluginSetup
{
    // Back up only our dedicated keys and our individual values in shared lists.
    internal sealed class SetupRegistry : IDisposable
    {
        private const string SetupKey = @"Software\WordEnhancedSearch\Setup";
        private const string AppsKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + SetupConfig.AppId;
        private const string WordKey = @"Software\Microsoft\Office\Word\Addins\" + SetupConfig.ConnectProgId;
        private static readonly string[] WpsLists = {
            @"Software\Kingsoft\Office\WPS\AddinsWL", @"Software\Kingsoft\Office\6.0\wps\AddinsWL"
        };
        // Probe both views to recover old locations. Only Registry64 gets in-process classes.
        private static readonly RegistryView[] Views = { RegistryView.Registry64, RegistryView.Registry32 };
        private readonly Stack<Action> undo = new Stack<Action>();

        private static object Read(string path, string name)
        {
            using (var key = Registry.CurrentUser.OpenSubKey(path))
                return key == null ? null : key.GetValue(name);
        }

        internal static string Location()
        {
            string installed = (Read(SetupKey, "InstallLocation") ?? Read(AppsKey, "InstallLocation")) as string;
            if (!string.IsNullOrWhiteSpace(installed)) return installed;
            // A v1.2 installation could opt out of the Windows Apps listing.
            foreach (var view in Views)
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                using (var ip = root.OpenSubKey(@"Software\Classes\CLSID\" + SetupConfig.ConnectGuid + @"\InprocServer32"))
                {
                    string code = ip == null ? null : ip.GetValue("CodeBase") as string;
                    if (code == null || !Regex.IsMatch(code, @"\Afile:///[a-zA-Z]:/", RegexOptions.IgnoreCase)) continue;
                    // RegAsm uses a literal path. The old installer percent-encoded it instead.
                    // A literal '#' is part of a folder name. Never trim it as a URL fragment.
                    string literal = InstalledFolder(code.Substring(8).Replace('/', '\\'));
                    string legacy = null;
                    Uri uri;
                    if (code.Contains("%") && !code.Contains("#") && Uri.TryCreate(code, UriKind.Absolute, out uri)
                        && uri.IsFile && !uri.IsUnc && uri.Query.Length == 0)
                        legacy = InstalledFolder(uri.LocalPath);
                    if (literal != null && legacy != null && !String.Equals(literal, legacy, StringComparison.OrdinalIgnoreCase))
                    {
                        bool zh = System.Globalization.CultureInfo.CurrentUICulture.Name.StartsWith("zh", StringComparison.OrdinalIgnoreCase);
                        throw new IOException((zh
                            ? "两个目录都含有卸载程序，无法确认原安装位置。请备份资料，核对这两个目录后再重试。"
                            : "Both folders contain uninstallers. Back up your files and check which folder holds the original installation before retrying.")
                            + Environment.NewLine + literal + Environment.NewLine + legacy);
                    }
                    if (literal != null || legacy != null) return literal ?? legacy;
                }
            }
            return null;
        }

        private static string InstalledFolder(string path)
        {
            if (!String.Equals(Path.GetFileName(path), SetupConfig.ManagedDllName, StringComparison.OrdinalIgnoreCase)) return null;
            string dir = Path.GetDirectoryName(path);
            return File.Exists(Path.Combine(dir, SetupFiles.Uninstaller)) ? dir : null;
        }

        internal static bool Option(string name)
        {
            object saved = Read(SetupKey, name);
            if (saved != null) return !object.Equals(saved, 0);
            if (Location() == null) return true;
            // v1.2 recorded only the registrations themselves. Do not silently grant
            // WPS permission or recreate the Apps listing if the user opted out.
            if (name == "AppsEntry") return Read(AppsKey, "InstallLocation") != null;
            if (name == "Word") return Read(WordKey, "LoadBehavior") != null;
            if (name == "WPS")
                foreach (string list in WpsLists)
                    if (Read(list, SetupConfig.ConnectProgId) != null) return true;
            return false;
        }

        internal static string[] Inventory()
        {
            object value = Read(SetupKey, "Files");
            if (value == null && Read(SetupKey, "InstallLocation") == null) return null;
            if (!(value is string[])) throw new IOException("Missing installation inventory.");
            return (string[])value;
        }

        private static Action<RegistryKey> Snapshot(RegistryKey key)
        {
            var actions = new List<Action<RegistryKey>>();
            foreach (string name in key.GetValueNames())
            {
                string valueName = name;
                object value = key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                RegistryValueKind kind = key.GetValueKind(name);
                actions.Add(k => k.SetValue(valueName, value, kind));
            }
            foreach (string sub in key.GetSubKeyNames())
            {
                string child = sub;
                using (var source = key.OpenSubKey(sub))
                {
                    var restore = Snapshot(source);
                    actions.Add(k => { using (var target = k.CreateSubKey(child)) restore(target); });
                }
            }
            return target => { foreach (var action in actions) action(target); };
        }

        private void Track(string path, RegistryView view = RegistryView.Default)
        {
            Action<RegistryKey> restore = null;
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            using (var key = root.OpenSubKey(path))
                if (key != null) restore = Snapshot(key);
            undo.Push(() =>
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                {
                    root.DeleteSubKeyTree(path, false);
                    if (restore != null)
                        using (var key = root.CreateSubKey(path)) restore(key);
                }
            });
        }

        private void SetSharedValue(string path, bool include)
        {
            string name = SetupConfig.ConnectProgId;
            using (var key = include ? Registry.CurrentUser.CreateSubKey(path) : Registry.CurrentUser.OpenSubKey(path, true))
            {
                if (key == null) return;
                object old = key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                if (include == (old != null)) return; // Preserve existing permissions and explicit opt-outs.
                RegistryValueKind kind = old == null ? RegistryValueKind.String : key.GetValueKind(name);
                undo.Push(() =>
                {
                    using (var restore = Registry.CurrentUser.CreateSubKey(path))
                        if (old == null) restore.DeleteValue(name, false);
                        else restore.SetValue(name, old, kind);
                });
                if (include) key.SetValue(name, "", RegistryValueKind.String);
                else key.DeleteValue(name, false);
            }
        }

        private void UpdateCom(RegistryView view, bool enabled, string dll)
        {
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                foreach (string id in new[] { SetupConfig.ConnectGuid, SetupConfig.PaneGuid })
                {
                    string path = @"Software\Classes\CLSID\" + id;
                    Track(path, view);
                    if (!enabled) root.DeleteSubKeyTree(path, false);
                }
                foreach (string prog in new[] { SetupConfig.ConnectProgId, SetupConfig.PaneProgId })
                {
                    string path = @"Software\Classes\" + prog;
                    Track(path, view);
                    if (dll == null) root.DeleteSubKeyTree(path, false);
                }
            }
            if (!enabled) return;
            // Match .NET Framework RegAsm /codebase. The CLR class factory treats %20,
            // UTF-8 escapes etc. as literal file names when loading a registered COM DLL.
            var identity = AssemblyName.GetAssemblyName(dll);
            string assembly = identity.FullName;
            string code = identity.CodeBase;
            if (String.IsNullOrEmpty(code)) throw new IOException("Missing assembly CodeBase.");
            RegisterComClass(view, SetupConfig.ConnectGuid, SetupConfig.ConnectProgId, SetupConfig.ConnectClass, assembly, code, false);
            RegisterComClass(view, SetupConfig.PaneGuid, SetupConfig.PaneProgId, SetupConfig.PaneClass, assembly, code, true);
        }

        private static void RegisterComClass(RegistryView view, string guid, string progId, string className, string asmFullName, string codeBase, bool isControl)
        {
            using (var hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                using (var pKey = hkcu.CreateSubKey(@"Software\Classes\" + progId))
                {
                    pKey.SetValue("", className, RegistryValueKind.String);
                    using (var pClsid = pKey.CreateSubKey("CLSID"))
                        pClsid.SetValue("", guid, RegistryValueKind.String);
                }
                using (var cKey = hkcu.CreateSubKey(@"Software\Classes\CLSID\" + guid))
                {
                    cKey.SetValue("", className, RegistryValueKind.String);
                    using (var ip = cKey.CreateSubKey("InprocServer32"))
                    {
                        ip.SetValue("", "mscoree.dll", RegistryValueKind.String);
                        ip.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        ip.SetValue("Class", className, RegistryValueKind.String);
                        ip.SetValue("Assembly", asmFullName, RegistryValueKind.String);
                        ip.SetValue("RuntimeVersion", "v4.0.30319", RegistryValueKind.String);
                        ip.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                    }
                    using (var pi = cKey.CreateSubKey("ProgId"))
                        pi.SetValue("", progId, RegistryValueKind.String);
                    using (var cat = cKey.CreateSubKey(@"Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}")) { }
                    if (isControl)
                    {
                        using (var ctrl = cKey.CreateSubKey("Control")) { }
                        using (var misc = cKey.CreateSubKey("MiscStatus"))
                        {
                            misc.SetValue("", "0", RegistryValueKind.String);
                            using (var m1 = misc.CreateSubKey("1"))
                                m1.SetValue("", "131473", RegistryValueKind.String);
                        }
                    }
                }
            }
        }

        internal void Register(string dir, SetupFiles files, string[] inventory, bool word, bool wps, bool apps)
        {
            string dll = Path.Combine(dir, SetupConfig.ManagedDllName);
            if (!files.Has(SetupFiles.X64) || !Environment.Is64BitProcess)
                throw new IOException("The Windows add-in requires x64.");
            // Retire legacy CLSIDs first. ProgIDs can be shared between registry views.
            UpdateCom(RegistryView.Registry32, false, dll);
            UpdateCom(RegistryView.Registry64, true, dll);

            Track(WordKey);
            if (word || wps) // WPS also discovers the shared Word COM add-in key.
            {
                using (var key = Registry.CurrentUser.CreateSubKey(WordKey))
                {
                    key.SetValue("FriendlyName", SetupConfig.FriendlyName);
                    key.SetValue("Description", SetupConfig.Description);
                    // Respect an existing decision by the user, host or administrator.
                    if (key.GetValue("LoadBehavior") == null) key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                }
            }
            else Registry.CurrentUser.DeleteSubKeyTree(WordKey, false);
            foreach (string path in WpsLists) SetSharedValue(path, wps);

            Track(AppsKey);
            if (apps)
            {
                string exe = Path.Combine(dir, SetupFiles.Uninstaller);
                using (var key = Registry.CurrentUser.CreateSubKey(AppsKey))
                {
                    key.SetValue("DisplayName", SetupConfig.FriendlyName);
                    key.SetValue("DisplayVersion", SetupConfig.Version);
                    key.SetValue("Publisher", SetupConfig.Publisher);
                    key.SetValue("URLInfoAbout", SetupConfig.RepoUrl);
                    key.SetValue("InstallLocation", dir);
                    key.SetValue("DisplayIcon", Path.Combine(dir, "app.ico"));
                    key.SetValue("UninstallString", "\"" + exe + "\" --uninstall");
                    key.SetValue("QuietUninstallString", "\"" + exe + "\" --uninstall --silent");
                    key.SetValue("EstimatedSize", files.EstimatedKilobytes(), RegistryValueKind.DWord);
                    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                    key.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                }
            }
            else Registry.CurrentUser.DeleteSubKeyTree(AppsKey, false);

            Track(SetupKey);
            using (var key = Registry.CurrentUser.CreateSubKey(SetupKey))
            {
                key.SetValue("InstallLocation", dir);
                key.SetValue("Files", inventory, RegistryValueKind.MultiString);
                key.SetValue("Word", word ? 1 : 0, RegistryValueKind.DWord);
                key.SetValue("WPS", wps ? 1 : 0, RegistryValueKind.DWord);
                key.SetValue("AppsEntry", apps ? 1 : 0, RegistryValueKind.DWord);
            }
        }

        internal void Unregister()
        {
            foreach (var view in Views) UpdateCom(view, false, null);
            foreach (string path in WpsLists) SetSharedValue(path, false);
            // Uninstall our v1.2 exception only. Do not change DisabledItems or crash records.
            using (var office = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office"))
            {
                if (office != null)
                    foreach (string version in office.GetSubKeyNames())
                        if (Regex.IsMatch(version, @"^\d+\.\d+$"))
                            SetSharedValue(@"Software\Microsoft\Office\" + version + @"\Word\Resiliency\DoNotDisableAddinList", false);
            }
            foreach (string path in new[] { WordKey, AppsKey, SetupKey })
            {
                Track(path);
                Registry.CurrentUser.DeleteSubKeyTree(path, false);
            }
            const string parent = @"Software\WordEnhancedSearch";
            using (var key = Registry.CurrentUser.OpenSubKey(parent))
            {
                if (key == null || key.SubKeyCount != 0 || key.ValueCount != 0) return;
            }
            Registry.CurrentUser.DeleteSubKey(parent, false);
        }

        internal void Commit() { undo.Clear(); }

        public void Dispose()
        {
            var failures = new List<Exception>();
            while (undo.Count != 0)
            {
                try { undo.Pop()(); }
                catch (Exception ex) { failures.Add(ex); }
            }
            if (failures.Count > 0) throw new AggregateException("Some registration changes could not be reverted.", failures);
        }
    }
}
