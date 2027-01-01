using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace EnhancedSearchAddIn
{
    internal static class DiagLog
    {
        private static readonly object LogLock = new object();
        private const long MaxBytes = 2 * 1024 * 1024;
        private static readonly Regex SecretRx = new Regex(
            @"(Bearer\s+|DeepL-Auth-Key\s+|TC3-HMAC-SHA256\s+[^\r\n,]+|sk-[A-Za-z0-9_\-]{8,}|(?:api[_-]?key|x-api-key|x-goog-api-key|Ocp-Apim-Subscription-Key|sign|key)\s*[=:]\s*[^\s&""',;]+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static string _logDirectory;
        public static string LogDir
        {
            get
            {
                if (_logDirectory == null)
                    _logDirectory = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "WordEnhancedSearch",
                        "logs");
                try { Directory.CreateDirectory(_logDirectory); } catch { }
                return _logDirectory;
            }
        }

        private static string LogPath { get { return Path.Combine(LogDir, "addin.log"); } }

        public static string Redact(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return SecretRx.Replace(text, "[REDACTED]");
        }

        public static void Info(string area, string message) { Write("INFO", area, message); }
        // Only the isolated pane tests opt in. Never include document or query text.
        [Conditional("PANE_TIMING")]
        public static void Startup(string phase) { Info("PaneStartup", phase); }

        public static void Warn(string area, string message) { Write("WARN", area, message); }
        public static void Error(string area, string message, Exception ex = null)
        {
            string full = ex == null ? message : (message + " | " + ex.GetType().Name + ": " + ex.Message + " (0x" + ex.HResult.ToString("X8") + ")");
            Write("ERROR", area, full);
        }

        private static void Write(string level, string area, string message)
        {
            try
            {
                lock (LogLock)
                {
                    string path = LogPath;
                    if (File.Exists(path) && new FileInfo(path).Length > MaxBytes)
                    {
                        string p2 = path + ".2";
                        string p1 = path + ".1";
                        try { if (File.Exists(p2)) File.Delete(p2); } catch { }
                        try { if (File.Exists(p1)) File.Move(p1, p2); } catch { }
                        try { File.Move(path, p1); } catch { }
                    }
                    string line = string.Format(
                        "{0:yyyy-MM-dd HH:mm:ss.fff} [{1}] [{2}] {3}{4}",
                        DateTime.Now, level, area, Redact(message), Environment.NewLine);
                    File.AppendAllText(path, line, Encoding.UTF8);
                }
            }
            catch { }
        }

        public static void OpenLogFolder()
        {
            try
            {
                string dir = LogDir;
                Process.Start(new ProcessStartInfo { FileName = dir, UseShellExecute = true });
            }
            catch { }
        }
    }
}
