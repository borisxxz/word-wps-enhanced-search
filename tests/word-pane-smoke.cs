// Loaded only by live-word-pane.ps1. The driver stays outside Word and never switches the input desktop.
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Automation;
using Microsoft.Win32;

public static class WordPaneSmoke
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct StartupInfo
    {
        public int Size;
        public string Reserved, Desktop, Title;
        public int X, Y, Width, Height, CharsX, CharsY, Fill, Flags;
        public short Show, Reserved2;
        public IntPtr Reserved3, Input, Output, Error;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct ProcessInfo { public IntPtr Process, Thread; public int Id, ThreadId; }
    [StructLayout(LayoutKind.Sequential)]
    struct ThreadInfo
    {
        public int Size, Flags;
        public IntPtr Active, Focus, Capture, Menu, MoveSize, Caret;
        public int Left, Top, Right, Bottom;
    }
    delegate bool EnumProc(IntPtr window, IntPtr data);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr mode, int flags, int access, IntPtr security);
    [DllImport("user32.dll", SetLastError = true)] static extern bool SetThreadDesktop(IntPtr desktop);
    [DllImport("user32.dll")] static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcess(string path, StringBuilder cmd, IntPtr pa, IntPtr ta, bool inherit, int flags,
        IntPtr env, string dir, ref StartupInfo si, out ProcessInfo pi);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("user32.dll")] static extern bool EnumDesktopWindows(IntPtr desktop, EnumProc fn, IntPtr data);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr window, EnumProc fn, IntPtr data);
    [DllImport("user32.dll")] static extern bool IsChild(IntPtr parent, IntPtr child);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder buf, int len);
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(int tid, ref ThreadInfo info);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int msg, IntPtr key, IntPtr data);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IDispatch)] out object result);

    static void Require(bool ok, string reason)
    {
        if (!ok) throw new InvalidOperationException(reason);
    }

    static void WaitFor(Func<bool> ready, string reason)
    {
        var clock = Stopwatch.StartNew();
        do
        {
            Thread.Sleep(50);
            try { if (ready()) return; }
            catch (COMException ex)
            {
                // Retry only RPC_E_CALL_REJECTED and RPC_E_SERVERCALL_RETRYLATER during Word startup.
                if (ex.ErrorCode != unchecked((int)0x80010001) && ex.ErrorCode != unchecked((int)0x8001010a)) throw;
            }
        } while (clock.Elapsed.TotalSeconds < 45);
        throw new TimeoutException(reason);
    }

    // All roots use fresh IDs. Never register the release classes or change Word's trust settings.
    sealed class Registration : IDisposable
    {
        readonly List<string> created = new List<string>();
        readonly RegistryKey root = Registry.CurrentUser;
        readonly string assembly, codeBase;
        public readonly string ProgId;
        public Registration(string dll)
        {
            var name = AssemblyName.GetAssemblyName(dll);
            assembly = name.FullName;
            codeBase = new Uri(dll).AbsoluteUri;
            ProgId = name.Name;
            Require(System.Text.RegularExpressions.Regex.IsMatch(ProgId, "^EsPane[0-9a-f]{16}$"), "Invalid test ID.");
        }

        RegistryKey Create(RegistryKey parent, string path)
        {
            if (parent == root)
                using (var existing = root.OpenSubKey(path)) Require(existing == null, "Refusing to overwrite " + path);
            var key = parent.CreateSubKey(path, RegistryKeyPermissionCheck.Default, RegistryOptions.Volatile);
            if (parent == root) created.Add(path);
            return key;
        }

        void Value(RegistryKey parent, string path, string value)
        {
            using (var key = Create(parent, path)) if (value != null) key.SetValue("", value);
        }

        void RegisterClass(string prog, Guid id, string typeName, bool pane)
        {
            string guid = id.ToString("B");
            using (var key = Create(root, @"Software\Classes\" + prog)) Value(key, "CLSID", guid);
            using (var key = Create(root, @"Software\Classes\CLSID\" + guid))
            {
                key.SetValue("", typeName);
                Value(key, "ProgId", prog);
                using (var server = Create(key, "InprocServer32"))
                {
                    server.SetValue("", "mscoree.dll");
                    server.SetValue("ThreadingModel", "Both");
                    server.SetValue("Class", typeName);
                    server.SetValue("Assembly", assembly);
                    server.SetValue("RuntimeVersion", "v4.0.30319");
                    server.SetValue("CodeBase", codeBase);
                }
                using (var cat = Create(key, "Implemented Categories"))
                    Value(cat, "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}", null);
                if (!pane) return;
                Value(key, "Control", null);
                using (var misc = Create(key, "MiscStatus"))
                {
                    misc.SetValue("", "0");
                    Value(misc, "1", "131473");
                }
            }
        }

        public void Register(Guid connect, Guid pane)
        {
            RegisterClass(ProgId + ".Connect", connect, "EnhancedSearchAddIn.Connect", false);
            RegisterClass(ProgId + ".Pane", pane, "EnhancedSearchAddIn.SearchPaneControl", true);
            using (var key = Create(root, @"Software\Microsoft\Office\Word\Addins\" + ProgId + ".Connect"))
            {
                key.SetValue("FriendlyName", ProgId);
                key.SetValue("LoadBehavior", 0);
            }
        }

        public void Dispose()
        {
            created.Reverse();
            foreach (var key in created) root.DeleteSubKeyTree(key, false);
            foreach (var key in created)
                using (var check = root.OpenSubKey(key)) Require(check == null, "Temporary registration remains: " + key);
        }
    }

    static bool Owned(IntPtr handle, int pid)
    {
        int actual;
        return GetWindowThreadProcessId(handle, out actual) != 0 && actual == pid;
    }

    static string ClassName(IntPtr handle)
    {
        var text = new StringBuilder(128);
        GetClassName(handle, text, text.Capacity);
        return text.ToString();
    }

    // OBJID_NATIVEOM on Word's document window avoids picking up another instance from the ROT.
    static object DocumentWindow(IntPtr desktop, int pid)
    {
        IntPtr child = IntPtr.Zero;
        EnumDesktopWindows(desktop, (top, unused) =>
        {
            if (Owned(top, pid) && ClassName(top) == "OpusApp")
                EnumChildWindows(top, (w, data) =>
                {
                    if (Owned(w, pid) && ClassName(w) == "_WwG") child = w;
                    return child == IntPtr.Zero;
                }, IntPtr.Zero);
            return child == IntPtr.Zero;
        }, IntPtr.Zero);
        if (child == IntPtr.Zero) return null;
        var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
        object window;
        return AccessibleObjectFromWindow(child, 0xfffffff0, ref dispatch, out window) == 0 ? window : null;
    }

    sealed class Pane
    {
        readonly IntPtr owner;
        readonly int pid;
        readonly dynamic doc;
        readonly int original;
        readonly AutomationElement query, list, mode, highlight;

        IntPtr Focus()
        {
            int actual;
            int tid = GetWindowThreadProcessId(owner, out actual);
            var info = new ThreadInfo { Size = Marshal.SizeOf(typeof(ThreadInfo)) };
            if (actual != pid || tid == 0 || !GetGUIThreadInfo(tid, ref info)) return IntPtr.Zero;
            return Owned(info.Focus, pid) && IsChild(owner, info.Focus) ? info.Focus : IntPtr.Zero;
        }

        IntPtr Handle(AutomationElement el)
        {
            var h = new IntPtr(el.Current.NativeWindowHandle);
            Require(Owned(h, pid) && IsChild(owner, h), "Expected a docked child of the test document.");
            return h;
        }

        static AutomationElement Find(AutomationElement root, string name)
        {
            AutomationElement found = null;
            var condition = new PropertyCondition(AutomationElement.NameProperty, name);
            WaitFor(() => (found = root.FindFirst(TreeScope.Descendants, condition)) != null, "Missing " + name);
            return found;
        }

        void Key(AutomationElement el, int key, int scanCode)
        {
            var h = Handle(el);
            if (Focus() != h) el.SetFocus();
            WaitFor(() => Focus() == h, "Focus did not reach " + el.Current.Name);
            int data = scanCode * 65536 + 1;
            Require(Handle(el) == h && Focus() == h &&
                PostMessage(h, 0x100, (IntPtr)key, (IntPtr)data) &&
                PostMessage(h, 0x101, (IntPtr)key, (IntPtr)(data - 1073741824)), "Could not post key to the focused control.");
        }

        public Pane(object document, int processId, int color)
        {
            doc = document;
            pid = processId;
            original = color;
            owner = new IntPtr((int)doc.ActiveWindow.Hwnd);
            Require(Owned(owner, pid) && (string)doc.Path == "" && (string)doc.Content.Text == "\r", "Expected our empty test document.");
            var root = AutomationElement.FromHandle(owner);
            Require(root.Current.ProcessId == pid, "Wrong Word window.");
            doc.Content.Text = "甲方+abc";
            doc.Range(0, 2).HighlightColorIndex = original;
            doc.Range(0, 2).Select();

            var tab = Find(root, "增强搜索");
            ((SelectionItemPattern)tab.GetCurrentPattern(SelectionItemPattern.Pattern)).Select();
            var button = Find(root, "增强搜索面板");
            ((InvokePattern)button.GetCurrentPattern(InvokePattern.Pattern)).Invoke();

            // Do not set focus here. Word must give it to the query field on its own.
            WaitFor(() => ClassName(Focus()).Contains(".EDIT."), "No editor focused after opening from the ribbon.");
            query = AutomationElement.FromHandle(Focus());
            Require(query.Current.Name == "Search Query" && Handle(query) == Focus(), "Wrong initial focus.");
            // EM_GETSEL reports UTF-16 offsets when called through SendMessageW.
            WaitFor(() => SendMessage(Handle(query), 0xb0, IntPtr.Zero, IntPtr.Zero).ToInt32() == (2 << 16),
                "The two selected characters were not selected in the query field.");
            Require(Focus() == Handle(query), "The query field lost focus before Enter.");
            Key(query, 13, 28); // Enter
            list = Find(root, "Search Results");
            mode = Find(root, "Search Mode");
            highlight = Find(root, " 高亮全部");
            WaitFor(() => SendMessage(Handle(list), 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32() == 1,
                "Expected one result after Enter.");
            Console.WriteLine("PASS ribbon, docked editor focus, selection and Enter (window {0})", owner);
        }

        public int Color { get { return (int)doc.Range(0, 2).HighlightColorIndex; } }

        public void Highlight()
        {
            Key(highlight, 32, 57); // Space
            WaitFor(() => Color == 7, "Expected a yellow temporary highlight.");
        }

        void Clear(AutomationElement el)
        {
            Key(el, 27, 1);
            WaitFor(() => Color == original, "Esc did not restore the original color from " + el.Current.Name);
        }

        public void ClearFromQuery() { Clear(query); }

        public void TestKeys()
        {
            Highlight();
            Clear(query);
            Highlight();
            Clear(list);
            Highlight();
            mode.SetFocus();
            var h = Handle(mode);
            WaitFor(() => Focus() == h, "Mode selector did not receive focus.");
            SendMessage(h, 0x14f, (IntPtr)1, IntPtr.Zero); // CB_SHOWDROPDOWN
            Require(SendMessage(h, 0x157, IntPtr.Zero, IntPtr.Zero) != IntPtr.Zero, "Color check needs an open dropdown.");
            Key(mode, 27, 1);
            WaitFor(() => SendMessage(h, 0x157, IntPtr.Zero, IntPtr.Zero) == IntPtr.Zero, "Esc did not dismiss the dropdown.");
            Require(Color == 7, "Dismissing the menu cleared the highlight.");
            Clear(mode);
            Console.WriteLine("PASS Esc from query, result list and open/closed dropdown");
        }
    }

    static void RunTest(IntPtr desktop, Process process, string dll, Guid connect, Guid pane)
    {
        int pid = process.Id;
        dynamic word = null, first = null, second = null;
        WaitFor(() =>
        {
            Require(!process.HasExited, "The private Word instance exited before startup.");
            dynamic window = DocumentWindow(desktop, pid);
            if (window == null) return false;
            dynamic app = window.Application;
            if (app.Documents.Count != 1 || app.Windows.Count != 1) return false;
            dynamic doc = app.ActiveDocument;
            Require(Owned(new IntPtr((int)doc.ActiveWindow.Hwnd), pid) && (string)doc.Path == "" && (string)doc.Content.Text == "\r",
                "Refusing to use a shared window or existing document.");
            word = app;
            first = doc;
            return true;
        }, "Word failed to open a new blank document on the private desktop.");
        var alerts = word.DisplayAlerts;
        try
        {
            word.DisplayAlerts = 0;
            using (var registration = new Registration(dll))
            {
                registration.Register(connect, pane);
                dynamic addins = word.COMAddIns;
                addins.Update();
                for (int i = 1; i <= addins.Count; i++)
                {
                    dynamic other = addins.Item(i);
                    if (string.Equals((string)other.ProgId, "EnhancedSearchAddIn.Connect", StringComparison.OrdinalIgnoreCase))
                        Require(!(bool)other.Connect, "A release copy is loaded. Use an isolated test profile.");
                }
                dynamic addon = addins.Item(registration.ProgId + ".Connect");
                Require(!(bool)addon.Connect, "The test add-in was already connected.");
                try
                {
                    addon.Connect = true;
                    Require((bool)addon.Connect, "Word declined to load the test add-in.");
                    var a = new Pane((object)first, pid, 4);
                    a.TestKeys();
                    a.Highlight();
                    second = word.Documents.Add();
                    var b = new Pane((object)second, pid, 3);
                    b.Highlight();
                    b.ClearFromQuery();
                    Require(a.Color == 7, "Clearing the second document changed the first.");
                    first.Activate();
                    a.ClearFromQuery();
                    Require(b.Color == 3, "Clearing the first document changed the second.");
                    Console.WriteLine("PASS independent highlights across two Word windows");
                }
                finally { if (addon.Connect) addon.Connect = false; }
            }
        }
        finally
        {
            try { if (second != null) second.Close(0); }
            finally
            {
                try { first.Close(0); }
                finally
                {
                    if (word.Documents.Count == 0) word.Quit(0);
                    else word.DisplayAlerts = alerts;
                }
            }
        }
    }

    static Process Launch(IntPtr desktop, string name, string word)
    {
        if (!SetThreadDesktop(desktop)) throw new Win32Exception();
        var si = new StartupInfo { Size = Marshal.SizeOf(typeof(StartupInfo)), Desktop = name };
        ProcessInfo pi;
        var args = new StringBuilder("\"" + word + "\" /w /q");
        if (!CreateProcess(word, args, IntPtr.Zero, IntPtr.Zero, false, 0, IntPtr.Zero,
            Path.GetDirectoryName(word), ref si, out pi)) throw new Win32Exception();
        CloseHandle(pi.Thread);
        CloseHandle(pi.Process);
        Console.WriteLine("Private Word PID {0}, desktop {1}", pi.Id, name);
        return Process.GetProcessById(pi.Id);
    }

    public static void Run(string word, string dll, Guid connect, Guid pane)
    {
        string name = "EsTest" + Guid.NewGuid().ToString("N");
        IntPtr desktop = CreateDesktop(name, IntPtr.Zero, IntPtr.Zero, 0, 0x01ff, IntPtr.Zero);
        if (desktop == IntPtr.Zero) throw new Win32Exception();
        Exception failure = null;
        Process process = null;
        var thread = new Thread(delegate()
        {
            try
            {
                process = Launch(desktop, name, word);
                RunTest(desktop, process, dll, connect, pane);
            }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        try
        {
            thread.Start();
            thread.Join();
            // Let the automation STA release its COM references before waiting for Word to unload the DLL.
            if (process != null && !process.WaitForExit(90000))
                throw new TimeoutException("Word PID " + process.Id + " did not exit on desktop " + name, failure);
        }
        finally
        {
            if (process != null) process.Dispose();
            CloseDesktop(desktop);
        }
        if (failure != null) throw new InvalidOperationException(failure.ToString(), failure);
        Console.WriteLine("PASS Word exited and temporary registration removed");
    }
}
