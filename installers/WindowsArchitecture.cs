using Microsoft.Win32;
using System;
using System.IO;
using System.Text.RegularExpressions;

namespace PluginSetup
{
    public sealed class WindowsHosts
    {
        public readonly string Word = WindowsArchitecture.HostArchitecture("Word");
        public readonly string WPS = WindowsArchitecture.HostArchitecture("WPS");

        // If Office is absent, support pre-registration. A known incompatible
        // installation alone must not turn into a successful install for a missing host.
        public bool AllowWord { get { return Word == "x64" || (Word == null && (WPS == null || WPS == "x64")); } }
        public bool AllowWps { get { return WPS == "x64" || (WPS == null && (Word == null || Word == "x64")); } }
    }

    // Shared by the wizard, script installer and offline checks. Never start Office
    // or load an executable to determine the architecture of an installed host.
    public static class WindowsArchitecture
    {
        public static string ReadImage(string path)
        {
            using (var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var reader = new BinaryReader(file))
            {
                if (file.Length < 64 || reader.ReadUInt16() != 0x5a4d)
                    throw new InvalidDataException("Missing DOS header in " + path);
                file.Position = 0x3c;
                int offset = reader.ReadInt32();
                if (offset < 64 || offset > file.Length - 26)
                    throw new InvalidDataException("Invalid PE offset in " + path);
                file.Position = offset;
                if (reader.ReadUInt32() != 0x4550)
                    throw new InvalidDataException("Missing PE header in " + path);
                int machine = reader.ReadUInt16();
                file.Position = offset + 24;
                int magic = reader.ReadUInt16();
                if (machine == 0x8664 && magic == 0x20b) return "x64";
                if (machine == 0x014c && magic == 0x10b) return "x86";
                if (machine == 0xaa64 && magic == 0x20b) return "ARM64";
                return "unknown";
            }
        }

        private static string ReadDefault(RegistryKey root, string path)
        {
            using (var key = root.OpenSubKey(path))
                return key == null ? null : key.GetValue("") as string;
        }

        private static string LocalImage(string command, string exe)
        {
            if (String.IsNullOrWhiteSpace(command)) return null;
            var match = Regex.Match(command.TrimStart(), "^\"?([a-z]:\\\\(?:[^\"]*?\\\\)?" +
                Regex.Escape(exe) + ")\"?(?:\\s|$)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            if (!match.Success) return null;
            string path = match.Groups[1].Value;
            return File.Exists(path) ? path : null;
        }

        public static string FindHost(string host)
        {
            bool word = String.Equals(host, "Word", StringComparison.OrdinalIgnoreCase);
            if (!word && !String.Equals(host, "WPS", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Unknown Office host.");
            string exe = word ? "WINWORD.EXE" : "wps.exe";
            string progId = word ? "Word.Application" : "KWPS.Application";
            string appPath = @"Software\Microsoft\Windows\CurrentVersion\App Paths\" + exe;
            // A 32-bit Office installation may be visible in only the other registry view.
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                {
                    string path = LocalImage(ReadDefault(user, appPath), exe);
                    if (path != null) return path;
                }
                using (var classes = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view))
                {
                    Guid clsid;
                    if (Guid.TryParse(ReadDefault(classes, progId + @"\CLSID"), out clsid))
                    {
                        string key = @"CLSID\" + clsid.ToString("B") + @"\LocalServer32";
                        string path = LocalImage(ReadDefault(classes, key), exe);
                        if (path != null) return path;
                    }
                }
                using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                {
                    string path = LocalImage(ReadDefault(machine, appPath), exe);
                    if (path != null) return path;
                }
            }
            return null;
        }

        public static string HostArchitecture(string host)
        {
            try
            {
                string path = FindHost(host);
                return path == null ? null : ReadImage(path);
            }
            catch (System.Security.SecurityException) { return "unknown"; }
            catch (IOException) { return "unknown"; }
            catch (InvalidDataException) { return "unknown"; }
            catch (UnauthorizedAccessException) { return "unknown"; }
        }
    }
}
