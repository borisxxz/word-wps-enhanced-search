using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Text.RegularExpressions;

namespace PluginSetup
{
    // File operations are limited to the package inventory. An installation directory can
    // also contain user data, other programs and documents, even at the default location.
    internal sealed class SetupFiles : IDisposable
    {
        public const string Uninstaller = "Uninstall.exe";
        public const string X64 = @"native\x64\" + SetupConfig.NativeDllName;
        // Never shipped by this installer. Recognize old manifests for in-place upgrade and rollback.
        private const string LegacyX86 = @"native\x86\" + SetupConfig.NativeDllName;
        private static readonly string[] Names = { SetupConfig.ManagedDllName, X64, LegacyX86, "app.ico", Uninstaller };
        private static readonly string Self = Assembly.GetExecutingAssembly().Location;
        // Setup operations are serialized. Retrying a blocked v1.2 upgrade in the same
        // wizard must not reflection-load the same byte array into this AppDomain twice.
        private static string legacyDigest;
        private static Assembly legacyImage;
        private readonly string dir;
        private readonly Dictionary<string, string> previous = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, byte[]> payload = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        private readonly Stack<Action> rollback = new Stack<Action>();
        private readonly List<string> temporary = new List<string>();
        private bool committed;
        private string selfDigest;

        internal static string Normalize(string path)
        {
            string full = Path.GetFullPath(path.Trim());
            if (full == Path.GetPathRoot(full)) throw new IOException("Choose a folder below the drive root.");
            full = full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            CheckPath(full);
            return full;
        }

        // Check existing parent directories as well as the leaf. This also covers a
        // junction in native, logs or a custom installation path.
        private static void CheckPath(string path)
        {
            for (string p = path; !string.IsNullOrEmpty(p); p = Path.GetDirectoryName(p))
            {
                try
                {
                    if ((File.GetAttributes(p) & FileAttributes.ReparsePoint) != 0)
                        throw new IOException("The setup path contains a link: " + p);
                }
                catch (DirectoryNotFoundException) { }
                catch (FileNotFoundException) { }
            }
        }

        private static string Hash(string path)
        {
            using (var reader = File.OpenRead(path))
                return Hash(reader);
        }

        private static string Hash(Stream reader)
        {
            using (var sha = SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(reader)).Replace("-", "");
        }

        internal SetupFiles(string path, bool existing, string[] inventory)
        {
            dir = Normalize(path);
            if (!existing) return;
            if (inventory == null)
            {
                // Older installers had no inventory. Require their registered location
                // and product identity before treating the fixed legacy names as ours.
                string exe = Path.Combine(dir, Uninstaller);
                string dll = Path.Combine(dir, SetupConfig.ManagedDllName);
                CheckPath(exe);
                CheckPath(dll);
                if (!Directory.Exists(dir)) return;
                if (!File.Exists(exe) || !AssemblyName.GetAssemblyName(exe).Name.StartsWith(SetupConfig.AppId + "-Setup-v", StringComparison.OrdinalIgnoreCase)
                    || (File.Exists(dll) && AssemblyName.GetAssemblyName(dll).Name != Path.GetFileNameWithoutExtension(SetupConfig.ManagedDllName)))
                    throw new IOException("Could not identify the previous installation. No files changed.");
                // Recover the original checksums from the old copy of the installer,
                // even if a user later replaced app.ico or one of the DLLs.
                byte[] image = File.ReadAllBytes(exe);
                string digest;
                using (var input = new MemoryStream(image)) digest = Hash(input);
                if (legacyDigest != digest)
                {
                    legacyImage = Assembly.ReflectionOnlyLoad(image);
                    legacyDigest = digest;
                }
                using (var archive = legacyImage.GetManifestResourceStream("Payload.zip"))
                using (var zip = new ZipArchive(archive, ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    {
                        string name = entry.FullName.Replace('/', '\\');
                        if (Array.IndexOf(Names, name) < 0 || name == Uninstaller) continue;
                        using (var input = entry.Open()) previous.Add(name, Hash(input));
                    }
                }
                if (!previous.ContainsKey(SetupConfig.ManagedDllName)) throw new IOException("Unrecognized legacy payload.");
                previous.Add(Uninstaller, digest);
                return;
            }
            foreach (string line in inventory)
            {
                if (line.Length < 66 || line[64] != ' ' || !Regex.IsMatch(line.Substring(0, 64), "^[0-9A-F]{64}$")
                    || Array.IndexOf(Names, line.Substring(65)) < 0)
                    throw new IOException("Invalid installation inventory.");
                previous.Add(line.Substring(65), line.Substring(0, 64));
            }
            if (!previous.ContainsKey(SetupConfig.ManagedDllName) || !previous.ContainsKey(Uninstaller))
                throw new IOException("Incomplete installation inventory.");
        }

        internal bool Has(string name) { return payload.ContainsKey(name); }

        private void ReadPackage()
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("Payload.zip"))
            {
                if (stream == null) throw new InvalidDataException("Missing embedded Payload.zip.");
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    {
                        string name = entry.FullName.Replace('/', '\\');
                        if (Array.IndexOf(Names, name) < 0 || name == LegacyX86 || name == Uninstaller || entry.Length == 0)
                            throw new InvalidDataException("Unexpected package file: " + name);
                        using (var input = entry.Open())
                        using (var bytes = new MemoryStream())
                        {
                            input.CopyTo(bytes);
                            payload.Add(name, bytes.ToArray());
                        }
                    }
                }
            }
            if (!Has(SetupConfig.ManagedDllName) || !Has("app.ico") || !Has(X64))
                throw new InvalidDataException("Incomplete installation package.");
            payload.Add(Uninstaller, File.ReadAllBytes(Self));
        }

        private static bool IsSelf(string path) { return string.Equals(path, Self, StringComparison.OrdinalIgnoreCase); }

        private void ValidateTargets(bool installing)
        {
            foreach (string name in Names)
            {
                if (!Has(name) && !previous.ContainsKey(name)) continue;
                string file = Path.Combine(dir, name);
                CheckPath(file);
                if (Directory.Exists(file)) throw new IOException("A folder occupies the required file path: " + file);
                if (!File.Exists(file)) continue;
                if (!previous.ContainsKey(name))
                    throw new IOException("A file with the same name already exists. Choose an empty folder: " + file);
                if (IsSelf(file) || ((!installing || !Has(name)) && Hash(file) != previous[name])) continue;
                // Fail before replacing any files when Office still holds a binary.
                try { using (File.Open(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { } }
                catch (IOException ex) { throw new IOException("Close Word / WPS and retry. File in use: " + file, ex); }
            }
        }

        private string TemporaryName(string file)
        {
            return file + ".setup-" + Guid.NewGuid().ToString("N");
        }

        private void SavePrevious(string file, bool changed)
        {
            string backup = TemporaryName(file);
            File.Move(file, backup);
            rollback.Push(() => File.Move(backup, file));
            // A locally changed binary is kept separately when repairing this installation.
            if (!changed) temporary.Add(backup);
        }

        internal string[] Install(Action<int, string> report)
        {
            ReadPackage();
            ValidateTargets(true);
            report(22, "Installing the managed add-in and Rust core...");
            var inventory = new List<string>();
            foreach (string name in Names)
            {
                string file = Path.Combine(dir, name);
                if (!Has(name) && !previous.ContainsKey(name)) continue;
                if (!IsSelf(file))
                {
                    if (File.Exists(file))
                    {
                        bool changed = Hash(file) != previous[name];
                        if (changed && !Has(name)) continue;
                        SavePrevious(file, changed);
                        if (changed) report(36, "Retained a modified file in a .setup-* backup: " + name);
                    }
                    if (Has(name))
                    {
                        Directory.CreateDirectory(Path.GetDirectoryName(file));
                        using (var output = new FileStream(file, FileMode.CreateNew, FileAccess.Write))
                        {
                            rollback.Push(() => File.Delete(file));
                            output.Write(payload[name], 0, payload[name].Length);
                        }
                    }
                }
                if (Has(name)) inventory.Add(Hash(file) + " " + name);
            }
            return inventory.ToArray();
        }

        internal int EstimatedKilobytes()
        {
            long length = 0;
            foreach (byte[] contents in payload.Values) length += contents.Length;
            return (int)Math.Max(128, length / 1024);
        }

        internal void Remove(Action<int, string> report)
        {
            ValidateTargets(false);
            foreach (var item in previous)
            {
                string file = Path.Combine(dir, item.Key);
                if (!File.Exists(file)) continue;
                if (Hash(file) != item.Value)
                {
                    report(20, "Keeping a modified file: " + item.Key);
                    continue;
                }
                if (IsSelf(file)) selfDigest = item.Value;
                else SavePrevious(file, false);
            }
        }

        private void ScheduleSelfRemoval(string digest)
        {
            // Only data goes through the environment. The fixed cleanup script never
            // receives a command fragment, enumerates user files, or deletes a tree.
            string shell = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");
            // On UTF-8 consoles .NET Framework writes a BOM to redirected stdin.
            // Pass only the embedded text as one argument, independent of the console.
            string command;
            using (var script = new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream("RemoveSelf.ps1")))
                command = script.ReadToEnd().Replace("\"", "\\\"");
            var info = new ProcessStartInfo(shell, "-NoProfile -NonInteractive -Command \"" + command + "\"")
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden
            };
            info.EnvironmentVariables["ES_UNINSTALL_FILE"] = Self;
            info.EnvironmentVariables["ES_UNINSTALL_HASH"] = digest;
            info.EnvironmentVariables["ES_UNINSTALL_PARENT"] = Process.GetCurrentProcess().Id.ToString();
            Process.Start(info).Dispose(); // The child waits for this process to exit.
        }

        private static void DeleteEmpty(string folder)
        {
            // Non-empty folders (including user logs) are intentional.
            try { Directory.Delete(folder, false); }
            catch (DirectoryNotFoundException) { }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static void PurgeData(string roaming, string local)
        {
            roaming = Normalize(roaming);
            local = Normalize(local);
            if (Path.GetFileName(roaming) != SetupConfig.DataDirName || Path.GetFileName(local) != SetupConfig.DataDirName)
                throw new IOException("Unexpected application data path.");
            string logs = Path.Combine(local, "logs");
            CheckPath(logs);
            var files = new List<string>();
            if (Directory.Exists(roaming))
            {
                foreach (string path in Directory.GetFiles(roaming, "storage.json*"))
                    if (Regex.IsMatch(Path.GetFileName(path), @"\Astorage\.json(?:\.bak|\.[0-9a-fA-F]{32}\.tmp)?\z"))
                        files.Add(path);
            }
            foreach (string name in new[] { "addin.log", "addin.log.1", "addin.log.2" })
                files.Add(Path.Combine(logs, name));
            foreach (string file in files) CheckPath(file);
            foreach (string file in files) if (File.Exists(file)) File.Delete(file);
            DeleteEmpty(logs);
            DeleteEmpty(roaming);
            DeleteEmpty(local);
        }

        internal void Commit()
        {
            if (selfDigest != null) ScheduleSelfRemoval(selfDigest);
            committed = true;
        }

        public void Dispose()
        {
            if (!committed)
            {
                while (rollback.Count != 0) rollback.Pop()();
                return;
            }
            else
            {
                foreach (string file in temporary) File.Delete(file);
            }
            // An upgrade retires only the verified legacy DLL. Leave modified files and siblings alone.
            if (previous.ContainsKey(LegacyX86)) DeleteEmpty(Path.GetDirectoryName(Path.Combine(dir, LegacyX86)));
            if (payload.Count > 0) return;
            if (previous.ContainsKey(X64)) DeleteEmpty(Path.GetDirectoryName(Path.Combine(dir, X64)));
            if (previous.Count > 0)
            {
                DeleteEmpty(Path.Combine(dir, "native"));
                DeleteEmpty(dir);
            }
        }
    }
}
