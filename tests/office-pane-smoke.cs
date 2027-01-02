// Compiled only by live-office-pane.ps1. The driver never switches the input desktop.
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Automation;
using Microsoft.Win32;

internal static partial class OfficePaneSmoke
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
    [DllImport("user32.dll")] static extern IntPtr GetThreadDesktop(int tid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool GetUserObjectInformation(IntPtr h, int index, StringBuilder name, int size, out int needed);
    [DllImport("kernel32.dll")] static extern int GetCurrentThreadId();
    [DllImport("kernel32.dll", SetLastError = true)] static extern uint WaitForSingleObject(IntPtr process, uint timeout);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetExitCodeProcess(IntPtr process, out int exit);

    [DllImport("user32.dll")] static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcess(string path, StringBuilder cmd, IntPtr pa, IntPtr ta, bool inherit, int flags,
        IntPtr env, string dir, ref StartupInfo si, out ProcessInfo pi);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("user32.dll")] static extern bool EnumDesktopWindows(IntPtr desktop, EnumProc fn, IntPtr data);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr window, EnumProc fn, IntPtr data);
    [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr h, int flags);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsProcessDPIAware();
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] static extern uint GetDpiForWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out Rect rect);
    [StructLayout(LayoutKind.Sequential)]
    struct Rect { public int Left, Top, Right, Bottom; }

    [DllImport("user32.dll")] static extern bool IsChild(IntPtr parent, IntPtr child);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder buf, int len);
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(int tid, ref ThreadInfo info);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int msg, IntPtr key, IntPtr data);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, StringBuilder text);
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
                // Retry only RPC_E_CALL_REJECTED and RPC_E_SERVERCALL_RETRYLATER while the host is busy.
                if (ex.ErrorCode != unchecked((int)0x80010001) && ex.ErrorCode != unchecked((int)0x8001010a)) throw;
            }
        } while (clock.Elapsed.TotalSeconds < 45);
        throw new TimeoutException(reason);
    }

    // All roots use fresh IDs. Never register the release classes or enable automatic loading.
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
            // Use the unescaped .NET Framework CodeBase, as the installer does.
            codeBase = name.CodeBase;
            ProgId = name.Name;
            Require(Regex.IsMatch(ProgId, "^EsPane[0-9a-f]{16}$"), "Invalid test ID.");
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

    static List<IntPtr> VisibleChildren(IntPtr parent, int pid, string kind)
    {
        var windows = new List<IntPtr>();
        EnumChildWindows(parent, (h, unused) =>
        {
            if (Owned(h, pid) && IsWindowVisible(h) && ClassName(h).Contains(kind)) windows.Add(h);
            return true;
        }, IntPtr.Zero);
        return windows;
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

    sealed partial class Pane
    {
        readonly IntPtr owner, window;
        readonly int pid;
        readonly dynamic doc;
        readonly int original, last;
        readonly string sample;
        readonly AutomationElement query, list, mode, highlight;

        IntPtr Focus()
        {
            int actual;
            int tid = GetWindowThreadProcessId(window, out actual);
            var info = new ThreadInfo { Size = Marshal.SizeOf(typeof(ThreadInfo)) };
            if (actual != pid || tid == 0 || !GetGUIThreadInfo(tid, ref info)) return IntPtr.Zero;
            return Owned(info.Focus, pid) && IsChild(owner, info.Focus) ? info.Focus : IntPtr.Zero;
        }

        IntPtr Handle(AutomationElement el)
        {
            var h = new IntPtr(el.Current.NativeWindowHandle);
            Require(Owned(h, pid) && IsChild(owner, h) && IsWindowVisible(h), "Expected a docked child of the test document.");
            return h;
        }

        static AutomationElement Find(AutomationElement root, string name)
        {
            AutomationElement found = null;
            var condition = new PropertyCondition(AutomationElement.NameProperty, name);
            WaitFor(() => (found = root.FindFirst(TreeScope.Descendants, condition)) != null, "Missing " + name);
            return found;
        }

        IntPtr MoveFocus(AutomationElement el)
        {
            var h = Handle(el);
            if (Focus() == h) return h;
            el.SetFocus();
            // A busy host can discard a manual UIA focus request. Never replay a key or repair initial focus.
            var timer = Stopwatch.StartNew();
            WaitFor(() =>
            {
                if (Focus() == h) return true;
                if (timer.IsRunning && timer.ElapsedMilliseconds >= 1000)
                {
                    timer.Stop();
                    Require(Handle(el) == h, "Focus target changed.");
                    Console.WriteLine("Retry manual focus on {0} (current {1})", el.Current.Name, ClassName(Focus()));
                    el.SetFocus();
                }
                return false;
            }, "Focus did not reach " + el.Current.Name);
            return h;
        }

        void Key(AutomationElement el, int key, int scanCode, bool focus = true)
        {
            var h = focus ? MoveFocus(el) : Handle(el);
            // Distinguish the arrow cluster from the numeric keypad.
            int data = (scanCode << 16) | 1;
            if (key >= 37 && key <= 40) data |= 1 << 24;
            if (el == list) LogResultState(h);
            Require(Handle(el) == h && Focus() == h &&
                PostMessage(h, 0x100, (IntPtr)key, (IntPtr)data) &&
                PostMessage(h, 0x101, (IntPtr)key, (IntPtr)(data - 1073741824)), "Could not post key to the focused control.");
        }

        public IntPtr Query { get { return Handle(query); } }

        bool QuerySelected(string term)
        {
            // The multiline WinForms editor may expose no UIA ValuePattern in WPS.
            var text = new StringBuilder(term.Length + 2);
            var h = Query;
            SendMessage(h, 0x0d, (IntPtr)text.Capacity, text); // WM_GETTEXT
            return text.ToString() == term &&
                SendMessage(h, 0xb0, IntPtr.Zero, IntPtr.Zero).ToInt32() == (term.Length << 16); // EM_GETSEL
        }

        AutomationElement FindControl(string kind, string name)
        {
            // WPS may expose the frame and the docked WinForms subtree through different UIA providers.
            AutomationElement result = null;
            WaitFor(() =>
            {
                foreach (var h in VisibleChildren(owner, pid, kind))
                {
                    var el = AutomationElement.FromHandle(h);
                    if (el.Current.Name == name) { result = el; return true; }
                }
                return false;
            }, "Missing docked control " + name);
            return result;
        }

        long ShowWordPane(Stopwatch elapsed)
        {
            var root = AutomationElement.FromHandle(owner);
            Require(root.Current.ProcessId == pid, "Wrong Word window.");
            var tab = Find(root, "增强搜索");
            ((SelectionItemPattern)tab.GetCurrentPattern(SelectionItemPattern.Pattern)).Select();
            var button = Find(root, "增强搜索面板");
            var action = (InvokePattern)button.GetCurrentPattern(InvokePattern.Pattern);
            long start = elapsed.ElapsedMilliseconds;
            action.Invoke();
            return start;
        }

        bool Selected(int start)
        {
            dynamic selection = doc.Application.Selection;
            return (int)doc.Application.ActiveWindow.Hwnd == window.ToInt32() &&
                (int)selection.Start == start && (int)selection.End == start + 2;
        }

        static void LogResultState(IntPtr results)
        {
            Console.WriteLine("Result rows {0}, selected index {1}, focused index {2}",
                SendMessage(results, 0x1004, IntPtr.Zero, IntPtr.Zero),
                SendMessage(results, 0x100c, (IntPtr)(-1), (IntPtr)2), // LVNI_SELECTED
                SendMessage(results, 0x100c, (IntPtr)(-1), (IntPtr)1)); // LVNI_FOCUSED
        }

        void Diagnose()
        {
            Rect bounds;
            GetWindowRect(owner, out bounds);
            var focus = Focus();
            Console.WriteLine("Window {0} width {1}, focus {2} {3}", window, bounds.Right - bounds.Left, focus, ClassName(focus));
            Console.WriteLine("Visible WinForms editors {0}, lists {1}",
                VisibleChildren(owner, pid, ".EDIT.").Count, VisibleChildren(owner, pid, ".SysListView32.").Count);
            if (list != null) LogResultState(Handle(list));
            dynamic app = doc.Application;
            Console.WriteLine("Active window {0}, document window {1}, selection [{2},{3}), scroll {4}%",
                app.ActiveWindow.Hwnd, doc.ActiveWindow.Hwnd, app.Selection.Start, app.Selection.End,
                doc.ActiveWindow.VerticalPercentScrolled);
        }

        // Implemented only by the optional two-monitor Word test.
        partial void CheckMonitors(string term);

        public Pane(object document, int processId, bool wps, bool first)
        {
            doc = document;
            pid = processId;
            original = first ? 4 : 3;
            window = new IntPtr((int)doc.ActiveWindow.Hwnd);
            owner = GetAncestor(window, 2);
            Require(Owned(window, pid) && (string)doc.Path == "" && (string)doc.Content.Text == "\r",
                "Expected our empty test document.");
            WaitFor(() => IsWindowVisible(window) && (int)doc.Application.ActiveWindow.Hwnd == window.ToInt32(),
                "Test document is not active.");
            string term = first ? "甲方" : "乙方";
            sample = first ? term + new string('\r', 150) + term : term + "+abc";
            last = sample.LastIndexOf(term, StringComparison.Ordinal);
            doc.Content.Text = sample;
            doc.Range(0, 2).HighlightColorIndex = original;
            if (first) doc.Range(last, last + 2).HighlightColorIndex = 5;
            doc.Range(last, last + term.Length).Select();
            var opened = Stopwatch.StartNew();
            long ribbonMs = -1;
            long invokeMs = -1;
            try
            {
                if (wps) ToggleWpsPane(owner, pid);
                else invokeMs = ShowWordPane(opened);
                ribbonMs = opened.ElapsedMilliseconds;

                // Let the add-in focus the editor. Never repair a missed initial focus before Enter.
                WaitFor(() => ClassName(Focus()).Contains(".EDIT."), "No editor focused after opening the ribbon pane.");
                long focusMs = opened.ElapsedMilliseconds;
                Console.WriteLine("Ribbon command returned at {0} ms, editor focus observed at {1} ms (including UI automation)", ribbonMs, focusMs);
                if (!wps)
                    Console.WriteLine("Word ribbon lookup and tab selection {0} ms, button invocation to observed focus {1} ms",
                        invokeMs, focusMs - invokeMs);
                query = AutomationElement.FromHandle(Focus());
                Require(query.Current.Name == "Search Query" && Query == Focus(), "Wrong initial focus.");
                WaitFor(() => QuerySelected(term), "Expected the document selection to fill the query and be fully selected.");
                Require(Focus() == Query, "Query lost focus before Enter.");
                Key(query, 13, 28, false);
                list = FindControl(".SysListView32.", "Search Results");
                mode = FindControl(".COMBOBOX.", "Search Mode");
                highlight = FindControl(".BUTTON.", " 高亮全部");
                WaitFor(() => SendMessage(Handle(list), 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32() == (first ? 2 : 1),
                    "Enter did not list the expected matches.");
                WaitFor(() => Selected(0), "Enter did not select the first match in the active document.");
                try
                {
                    Console.WriteLine("Window DPI: frame {0}, query {1}, list {2}",
                        GetDpiForWindow(owner), GetDpiForWindow(Query), GetDpiForWindow(Handle(list)));
                }
                catch (EntryPointNotFoundException) { Console.WriteLine("Window DPI unavailable on this Windows version."); }
                if (first)
                {
                    int top = (int)doc.ActiveWindow.VerticalPercentScrolled;
                    Key(list, 40, 80); // Down
                    WaitFor(() => Selected(last), "Down did not locate the second occurrence.");
                    WaitFor(() => (int)doc.ActiveWindow.VerticalPercentScrolled > top, "Window did not scroll to the last match.");
                    Console.WriteLine("PASS document scrolled from {0}% to {1}% for the second match at {2}",
                        top, doc.ActiveWindow.VerticalPercentScrolled, last);
                    CheckMonitors(term);
                }
                Console.WriteLine("PASS docked focus, selection, Enter and navigation (window {0})", window);
            }
            catch
            {
                Console.WriteLine("Elapsed since ribbon request {0} ms, command returned at {1} ms (-1 if pending)", opened.ElapsedMilliseconds, ribbonMs);
                try { Diagnose(); } catch { }
                throw;
            }
        }

        bool HasStatus(string message)
        {
            return VisibleChildren(owner, pid, ".STATIC.").Exists(label =>
            {
                var status = new StringBuilder(256);
                SendMessage(label, 0x0d, (IntPtr)status.Capacity, status);
                return status.ToString().Contains(message);
            });
        }

        public void CheckSharedPane(object otherDocument, IntPtr otherWindow)
        {
            var h = Query;
            Require(window != otherWindow && Owned(otherWindow, pid) && GetAncestor(otherWindow, 2) == owner,
                "Expected two WPS tabs in one frame.");
            // The previous results are still on screen. They must not affect an identical word at the same offset.
            dynamic other = otherDocument;
            Require((string)other.Path == "" && (string)other.Content.Text == "\r", "Expected a new WPS tab.");
            other.Content.Text = "甲方+abc";
            other.Range(0, 2).HighlightColorIndex = 3;
            Key(highlight, 32, 57);
            WaitFor(() => HasStatus("Active document changed"), "Expected a document-change warning for stale WPS results.");
            Require((int)other.Application.ActiveWindow.Hwnd == otherWindow.ToInt32() &&
                (int)other.Range(0, 2).HighlightColorIndex == 3 && Color == 7, "Stale results changed a tab or highlight.");
            other.Content.Text = "";
            Console.WriteLine("PASS WPS blocked a stale highlight on the same word in another tab");
            ToggleWpsPane(owner, pid);
            WaitFor(() => !IsWindowVisible(h), "The ribbon button did not hide the existing WPS pane.");
        }

        public int Color { get { return (int)doc.Range(0, 2).HighlightColorIndex; } }

        public void CheckText()
        {
            Require((string)doc.Content.Text == sample + "\r", "Navigation or highlighting changed the document text.");
        }

        public void Highlight(string stage)
        {
            Key(highlight, 32, 57); // Space
            // The color can change before the adapter restores screen updates and returns to the pane.
            WaitFor(() => HasStatus(last == 0 ? "临时高亮 1 处" : "临时高亮 2 处"), "Missing highlight confirmation: " + stage);
            WaitFor(() => Color == 7 && (last == 0 || (int)doc.Range(last, last + 2).HighlightColorIndex == 7),
                "Expected all matches to be yellow: " + stage);
        }

        void Clear(AutomationElement el)
        {
            Key(el, 27, 1);
            WaitFor(() => HasStatus("已恢复原始高亮"), "Missing restore confirmation from " + el.Current.Name);
            WaitFor(() => Color == original && (last == 0 || (int)doc.Range(last, last + 2).HighlightColorIndex == 5),
                "Esc did not restore the original colors from " + el.Current.Name);
        }

        public void ClearFromQuery() { Clear(query); }

        // A real press can arrive through the host's accelerator handling before WinForms sees it.
        // Only post to this disposable document's focused child. Never refocus between presses.
        void HoldEnter(AutomationElement target, IntPtr rows, string first, int right)
        {
            var h = Handle(target);
            var editor = Query;
            string term = sample.Substring(0, 2);
            int ignored;
            int thread = GetWindowThreadProcessId(h, out ignored);
            Require(thread != 0 && thread == GetWindowThreadProcessId(editor, out ignored),
                "The query and replacement controls must share a message queue.");
            const int down = (28 << 16) | 1;
            Require(Focus() == h && PostMessage(h, 0x100, (IntPtr)13, (IntPtr)down), "Cannot press Enter.");
            WaitFor(() => SendMessage(rows, 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32() == 1 && Selected(right),
                "The first Enter did not remove exactly one row for " + target.Current.Name);
            Require((string)doc.Content.Text == first, "First Enter changed the wrong text.");

            // A synchronous SendMessage can overtake queued repeats. Post a harmless EM_SETSEL
            // behind them, then wait for the query selection to change before reading the document.
            SendMessage(editor, 0xb1, IntPtr.Zero, IntPtr.Zero);
            Require(!QuerySelected(term), "Cannot reset query selection for the queue marker.");
            for (int i = 0; i < 6; ++i)
                Require(Focus() == h && Handle(target) == h &&
                    PostMessage(h, 0x100, (IntPtr)13, (IntPtr)(down | (1 << 30))), "Lost focus before Enter repeat.");
            Require(Focus() == h && PostMessage(h, 0x101, (IntPtr)13, (IntPtr)(down | (3 << 30))) &&
                Query == editor && PostMessage(editor, 0xb1, IntPtr.Zero, (IntPtr)term.Length), "Cannot release Enter or post queue marker.");
            WaitFor(() => QuerySelected(term), "The pane did not process the queue marker.");
            int remaining = SendMessage(rows, 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32();
            Require((string)doc.Content.Text == first && remaining == 1,
                "Held Enter changed the next match. Remaining rows: " + remaining);
            Require(Selected(right) && Focus() == h, "Held Enter lost the next selection or the pane focus.");
        }

        public void TestWordReplacement()
        {
            CheckText();
            var field = FindControl(".EDIT.", "Replace Text");
            var button = FindControl(".BUTTON.", "替换选中并下一处");
            foreach (var target in new[] { field, button })
            foreach (string text in new[] { "丙方", "新甲方", "" })
            {
                Require((string)doc.Path == "" && !(bool)doc.TrackRevisions && Owned(window, pid) &&
                    (int)doc.Application.ActiveWindow.Hwnd == window.ToInt32(), "Lost the active replacement fixture.");
                CheckText();
                ((ValuePattern)field.GetCurrentPattern(ValuePattern.Pattern)).SetValue(text);
                Key(query, 13, 28);
                var rows = Handle(list);
                WaitFor(() => SendMessage(rows, 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32() == 2 && Selected(0),
                    "Expected two replacement candidates and the first selection.");
                string first = text + sample.Substring(2) + "\r";
                int right = last + text.Length - 2;
                MoveFocus(target);
                HoldEnter(target, rows, first, right);
                Key(target, 13, 28, false);
                WaitFor(() => SendMessage(rows, 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32() == 0,
                    "The fresh Enter did not consume the last result.");
                Require((string)doc.Content.Text == first.Substring(0, right) + text + "\r", "Wrong second replacement.");
                doc.Undo(1);
                Require((string)doc.Content.Text == first, "First undo should restore the second hit only.");
                doc.Undo(1);
                CheckText();
                Require(Color == original && (int)doc.Range(last, last + 2).HighlightColorIndex == 5,
                    "Two undos did not restore both original colors.");
                Console.WriteLine("PASS docked Word {0}, replacement length {1}, six repeats, next hit {2}, fresh Enter and two undos",
                    target.Current.Name, text.Length, right);
            }
        }

        public void TestKeys()
        {
            Highlight("before Esc in query");
            Clear(query);
            Highlight("before Esc in results");
            Clear(list);
            Highlight("before Esc in dropdown");
            var h = MoveFocus(mode);
            SendMessage(h, 0x14f, (IntPtr)1, IntPtr.Zero); // CB_SHOWDROPDOWN
            Require(SendMessage(h, 0x157, IntPtr.Zero, IntPtr.Zero) != IntPtr.Zero, "Color check needs an open dropdown.");
            Key(mode, 27, 1);
            WaitFor(() => SendMessage(h, 0x157, IntPtr.Zero, IntPtr.Zero) == IntPtr.Zero, "Esc did not dismiss the dropdown.");
            Require(Color == 7, "Dismissing the menu cleared the highlight.");
            Clear(mode);
            Console.WriteLine("PASS Esc from query, result list and open/closed dropdown");
        }
    }

    static void TestPanes(object application, ref object first, int pid, string prog, bool wps)
    {
        dynamic app = application, doc = first;
        dynamic addins = app.COMAddIns;
        addins.Update();
        for (int i = 1; i <= addins.Count; i++)
        {
            dynamic other = addins.Item(i);
            if (string.Equals((string)other.ProgId, "EnhancedSearchAddIn.Connect", StringComparison.OrdinalIgnoreCase))
                Require(!(bool)other.Connect, "A release copy is loaded. Use an isolated test profile.");
        }
        dynamic addon = addins.Item(prog);
        Require((string)addon.ProgId == prog && !(bool)addon.Connect, "Expected a disconnected test add-in.");
        dynamic second = null;
        try
        {
            addon.Connect = true;
            Require((bool)addon.Connect, "The host declined to load the test add-in.");
            var a = new Pane(first, pid, wps, true);
            a.TestKeys();
            a.Highlight("before opening another document");

            second = app.Documents.Add();
            var h = new IntPtr((int)second.ActiveWindow.Hwnd);
            WaitFor(() => IsWindowVisible(h) && (int)app.ActiveWindow.Hwnd == h.ToInt32(),
                "The second document did not become active.");
            if (wps) a.CheckSharedPane((object)second, h);
            var b = new Pane((object)second, pid, wps, false);
            Require(wps == (a.Query == b.Query), wps ? "Duplicate WPS pane." : "Expected separate Word panes.");
            b.Highlight("in second document");
            b.ClearFromQuery();
            Require(a.Color == 7, "Clearing the second document changed the first.");
            doc.Activate();
            WaitFor(() => (int)app.ActiveWindow.Hwnd == (int)doc.ActiveWindow.Hwnd, "Could not reactivate document A.");
            a.ClearFromQuery();
            Require(b.Color == 3, "Clearing the first document changed the second.");
            a.CheckText();
            b.CheckText();
            Console.WriteLine("PASS independent highlights and unchanged text across two documents");
            if (!wps) a.TestWordReplacement();
            if (wps)
            {
                second.Activate();
                WaitFor(() => (int)app.ActiveWindow.Hwnd == h.ToInt32(), "Could not reactivate document B.");
                doc.Close(0);
                first = null;
                b.Highlight("after closing the first tab");
                b.ClearFromQuery();
                b.CheckText();
                Console.WriteLine("PASS WPS reused one docked pane, still usable after closing its first tab");
            }
        }
        finally
        {
            try { if (second != null) second.Close(0); }
            finally { if (addon.Connect) addon.Connect = false; }
        }
    }

    static void TestWord(IntPtr desktop, Process process, string prog)
    {
        int pid = process.Id;
        dynamic word = null;
        object first = null;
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
            TestPanes((object)word, ref first, pid, prog, false);
        }
        finally
        {
            try { if (first != null) ((dynamic)first).Close(0); }
            finally
            {
                if (word.Documents.Count == 0) word.Quit(0);
                else word.DisplayAlerts = alerts;
            }
        }
    }

    static ProcessInfo Launch(string name, string path, string arguments)
    {
        var si = new StartupInfo { Size = Marshal.SizeOf(typeof(StartupInfo)), Desktop = name };
        ProcessInfo pi;
        var command = new StringBuilder("\"" + path + "\" " + arguments);
        if (!CreateProcess(path, command, IntPtr.Zero, IntPtr.Zero, false, 0x08000000, IntPtr.Zero,
            Path.GetDirectoryName(path), ref si, out pi)) throw new Win32Exception();
        CloseHandle(pi.Thread);
        return pi;
    }

    static void OnSta(Action<List<Process>> test)
    {
        Exception failure = null;
        var hosts = new List<Process>();
        var thread = new Thread(delegate()
        {
            try { test(hosts); }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        try
        {
            thread.Start();
            thread.Join();
            // Release the automation STA's COM references before waiting for the host to unload the DLL.
            foreach (var process in hosts)
                if (!process.WaitForExit(90000))
                    throw new TimeoutException("Private process " + process.Id + " did not exit.", failure);
        }
        finally { foreach (var process in hosts) process.Dispose(); }
        if (failure != null) throw new InvalidOperationException("Host test failed.", failure);
    }

    static string WorkerLog { get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "pane-worker.log"); } }

    static string DesktopName(int tid)
    {
        var text = new StringBuilder(128);
        int needed;
        if (!GetUserObjectInformation(GetThreadDesktop(tid), 2, text, text.Capacity * 2, out needed))
            throw new Win32Exception();
        return text.ToString();
    }

    // Start the client itself on the private desktop before COM and UIA create thread windows.
    static int Worker(string desktop, string prog, string host)
    {
        Require(Regex.IsMatch(desktop, @"\AEsTest[0-9a-f]{32}\z") && DesktopName(GetCurrentThreadId()) == desktop &&
            Regex.IsMatch(prog, @"\AEsPane[0-9a-f]{16}\.Connect\z"), "Expected the private desktop and test ID.");
        using (var writer = new StreamWriter(new FileStream(WorkerLog, FileMode.CreateNew, FileAccess.Write)))
        {
            writer.AutoFlush = true;
            Console.SetOut(writer);
            try
            {
                // UI Automation reports physical screen coordinates. Only change the private test process.
                if (host == "WPS") Require(IsProcessDPIAware() || SetProcessDPIAware(), "Cannot measure the WPS ribbon safely.");
                OnSta(hosts =>
                {
                    int tid = GetCurrentThreadId();
                    Require(DesktopName(tid) == desktop, "Worker thread is on the wrong desktop.");
                    if (host == "WPS") RunWps(hosts, desktop, prog);
                    else
                    {
                        Require(Path.GetFileName(host).Equals("WINWORD.EXE", StringComparison.OrdinalIgnoreCase),
                            "Expected a Word executable.");
                        var pi = Launch(desktop, host, "/w /q");
                        CloseHandle(pi.Process);
                        var process = Process.GetProcessById(pi.Id);
                        hosts.Add(process);
                        Console.WriteLine("Private Word PID {0}, desktop {1}", pi.Id, desktop);
                        TestWord(GetThreadDesktop(tid), process, prog);
                    }
                });
                return 0;
            }
            catch (Exception ex) { writer.WriteLine(ex); return 1; }
        }
    }

    // The parent owns the registration even if the isolated worker fails.
    static void StartWorker(string desktop, string prog, string host)
    {
        string args = "Worker " + desktop + " " + prog + " \"" + host + "\"";
        RunWorker(desktop, Assembly.GetExecutingAssembly().Location, args);
    }

    static void RunWorker(string desktop, string executable, string args)
    {
        var pi = Launch(desktop, executable, args);
        int exit;
        try
        {
            if (WaitForSingleObject(pi.Process, uint.MaxValue) != 0 || !GetExitCodeProcess(pi.Process, out exit))
                throw new Win32Exception();
        }
        finally { CloseHandle(pi.Process); }
        if (File.Exists(WorkerLog)) Console.Write(File.ReadAllText(WorkerLog));
        Require(exit == 0, "Pane test worker exited with code " + exit);
    }

    static int Main(string[] args)
    {
        try
        {
            if (args.Length == 4 && args[0] == "Worker") return Worker(args[1], args[2], args[3]);
            bool layout = args.Length == 3 && args[0] == "Layout";
            Require(layout || (args.Length == 5 && (args[0] == "Word" || args[0] == "WpsWithTemporaryEntry")), "Invalid arguments.");
            string desktop = "EsTest" + Guid.NewGuid().ToString("N");
            var handle = CreateDesktop(desktop, IntPtr.Zero, IntPtr.Zero, 0, 0x01ff, IntPtr.Zero);
            if (handle == IntPtr.Zero) throw new Win32Exception();
            try
            {
                if (layout)
                {
                    Require(Path.GetFileName(args[1]).Equals("powershell.exe", StringComparison.OrdinalIgnoreCase) &&
                        Regex.IsMatch(args[2], @"\A\d{1,3}\z"), "Invalid layout worker.");
                    string script = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "pane-layout-smoke.ps1");
                    RunWorker(desktop, args[1], "-NoProfile -STA -ExecutionPolicy Bypass -File \"" + script +
                        "\" -TestDesktop " + desktop + " -ExpectedScalePercent " + args[2]);
                    Require(File.Exists(WorkerLog), "Missing layout test report.");
                    return 0;
                }
                using (var registration = new Registration(args[2]))
                {
                    registration.Register(new Guid(args[3]), new Guid(args[4]));
                    string prog = registration.ProgId + ".Connect";
                    if (args[0] == "Word") StartWorker(desktop, prog, args[1]);
                    else TestWps(desktop, prog);
                }
            }
            finally { if (!CloseDesktop(handle)) throw new Win32Exception(); }
            Console.WriteLine("PASS host exited and temporary registration removed");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }
}
