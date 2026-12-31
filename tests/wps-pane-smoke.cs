// Windows WPS uses a shared frame and inherits the COM client's startup desktop.
using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Automation;
using Microsoft.Win32;

internal static partial class OfficePaneSmoke
{
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int height, int flags);
    [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr h, ref Point point);
    [StructLayout(LayoutKind.Sequential)]
    struct Point { public int X, Y; }

    // Keep the before-image in memory and compare it after removing our own value. Never write it back.
    static Dictionary<string, object[]> Snapshot(RegistryKey key)
    {
        var entries = new Dictionary<string, object[]>(StringComparer.OrdinalIgnoreCase);
        foreach (string name in key.GetValueNames())
        {
            var value = key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
            entries.Add(name, new object[] { key.GetValueKind(name), value });
        }
        return entries;
    }

    static void TestWps(string desktop, string prog)
    {
        using (var key = Registry.CurrentUser.OpenSubKey(@"Software\Kingsoft\Office\WPS\AddinsWL", true))
        {
            Require(key != null, "Expected an existing WPS AddinsWL key. No key will be created.");
            var before = Snapshot(key);
            Require(!before.ContainsKey(prog), "Refusing to change an existing WPS entry.");
            key.SetValue(prog, "", RegistryValueKind.String);
            try
            {
                Console.WriteLine("Temporary WPS entry {0}, on-demand loading only", prog);
                StartWorker(desktop, prog, "WPS");
            }
            finally
            {
                if (key.GetValue(prog) != null)
                {
                    Require(key.GetValueKind(prog) == RegistryValueKind.String && (string)key.GetValue(prog) == "",
                        "The temporary WPS value changed externally. Refusing to delete a different value.");
                    key.DeleteValue(prog);
                }
                var after = Snapshot(key);
                Require(!after.ContainsKey(prog), "The temporary WPS entry remains.");
                Require(before.Count == after.Count, "Other WPS entries changed during this run.");
                foreach (var item in before)
                    Require(after.ContainsKey(item.Key) &&
                        StructuralComparisons.StructuralEqualityComparer.Equals(item.Value, after[item.Key]),
                        "An unrelated WPS entry changed during this run.");
                Console.WriteLine("PASS temporary WPS entry removed, {0} original entries unchanged", before.Count);
            }
        }
    }

    static HashSet<int> WpsPids()
    {
        var ids = new HashSet<int>();
        foreach (var p in Process.GetProcessesByName("wps")) using (p) ids.Add(p.Id);
        return ids;
    }

    static void RunWps(List<Process> hosts, string desk, string prog)
    {
        var existing = WpsPids();
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("KWPS.Application", true));
        var added = WpsPids();
        added.ExceptWith(existing);
        Require(added.Count > 0 && !app.Visible && app.Documents.Count == 0 && app.Windows.Count == 0,
            "Refusing a shared WPS instance.");
        object first = app.Documents.Add();
        bool owned = false;
        try
        {
            dynamic doc = first;
            var window = new IntPtr((int)doc.ActiveWindow.Hwnd);
            var frame = GetAncestor(window, 2);
            int pid, framePid;
            int tid = GetWindowThreadProcessId(window, out pid);
            int frameTid = GetWindowThreadProcessId(frame, out framePid);
            owned = added.Contains(pid) && !app.Visible && (string)doc.Path == "" && (string)doc.Content.Text == "\r";
            Require(owned && DesktopName(tid) == desk && DesktopName(frameTid) == desk &&
                !existing.Contains(framePid) && ClassName(frame) == "OpusApp", "WPS did not create an isolated document and frame.");
            hosts.Add(Process.GetProcessById(pid));
            if (pid != framePid) hosts.Add(Process.GetProcessById(framePid));
            Console.WriteLine("Private WPS PID {0}, frame PID {1}, desktop {2}", pid, framePid, desk);

            app.Visible = true;
            WaitFor(() => IsWindowVisible(window) && IsWindowVisible(frame), "The private WPS frame did not open.");
            Require(Owned(frame, framePid) && GetAncestor(window, 2) == frame, "WPS changed frames.");
            Rect saved;
            Require(GetWindowRect(frame, out saved), "Cannot measure the private WPS frame.");
            bool resize = saved.Right - saved.Left < 1200 || saved.Bottom - saved.Top < 750;
            try
            {
                // Small automation windows collapse the ribbon into an overflow menu.
                if (resize) Require(SetWindowPos(frame, IntPtr.Zero, 30, 20, 1420, 930, 0x14), "Cannot expand WPS.");
                TestPanes((object)app, ref first, pid, prog, true);
            }
            finally
            {
                if (resize && Owned(frame, framePid))
                    Require(SetWindowPos(frame, IntPtr.Zero, saved.Left, saved.Top, saved.Right - saved.Left,
                        saved.Bottom - saved.Top, 0x14), "Could not restore the private WPS frame.");
            }
        }
        finally
        {
            try { if (first != null) ((dynamic)first).Close(0); }
            finally { if (owned && app.Documents.Count == 0) app.Quit(0); }
        }
    }

    static AutomationElementCollection ByClass(AutomationElement parent, string name)
    {
        return parent.FindAll(TreeScope.Descendants, new PropertyCondition(AutomationElement.ClassNameProperty, name));
    }

    static void ToggleWpsPane(IntPtr frame, int pid)
    {
        IntPtr ribbon = IntPtr.Zero;
        AutomationElement root = null, tab = null;
        WaitFor(() =>
        {
            foreach (var h in VisibleChildren(frame, pid, "bosa_sdm_"))
            {
                var el = AutomationElement.FromHandle(h);
                if (el.Current.ClassName != "KxWpsRbTabWidget") continue;
                foreach (AutomationElement item in ByClass(el, "KRbTabButton"))
                {
                    if (item.Current.Name != "增强搜索" || item.Current.IsOffscreen) continue;
                    Require(tab == null && item.Current.ProcessId == pid && item.Current.IsEnabled, "Ambiguous or disabled WPS ribbon tab.");
                    ribbon = h;
                    root = el;
                    tab = item;
                }
            }
            return tab != null;
        }, "Missing WPS Enhanced Search ribbon tab.");
        ((InvokePattern)tab.GetCurrentPattern(InvokePattern.Pattern)).Invoke();

        // WPS 12 exposes unnamed KToolButtons. Invoke selects the tab but does not run the command.
        // Match the add-in's single group (two large buttons followed by two stacked small ones).
        AutomationElementCollection buttons = null;
        WaitFor(() =>
        {
            var groups = ByClass(root, "KRbLogicGroup");
            if (groups.Count != 1) return false;
            buttons = ByClass(groups[0], "KToolButton");
            return buttons.Count == 4;
        }, "Unexpected WPS Enhanced Search ribbon group.");
        var first = buttons[0].Current;
        var left = first.BoundingRectangle;
        var next = buttons[1].Current.BoundingRectangle;
        var upper = buttons[2].Current.BoundingRectangle;
        var lower = buttons[3].Current.BoundingRectangle;
        Require(first.ProcessId == pid && first.IsEnabled && !first.IsOffscreen &&
            (String.IsNullOrEmpty(first.Name) || first.Name == "增强搜索面板") &&
            left.Left < next.Left && next.Left < upper.Left && upper.Left == lower.Left && upper.Top < lower.Top &&
            left.Height == next.Height && left.Height > upper.Height, "Unrecognized WPS command layout.");
        var pt = new Point { X = (int)(left.Left + left.Width / 2), Y = (int)(left.Top + left.Height / 2) };
        Rect area;
        Require(Owned(ribbon, pid) && IsChild(frame, ribbon) && IsWindowVisible(ribbon) &&
            GetWindowRect(ribbon, out area) && pt.X >= area.Left && pt.X < area.Right &&
            pt.Y >= area.Top && pt.Y < area.Bottom && ScreenToClient(ribbon, ref pt), "Invalid private ribbon target.");
        var point = (IntPtr)((pt.Y << 16) | (pt.X & 0xffff));
        Require(PostMessage(ribbon, 0x200, IntPtr.Zero, point) &&
            PostMessage(ribbon, 0x201, (IntPtr)1, point) && PostMessage(ribbon, 0x202, IntPtr.Zero, point),
            "Unable to click the test pane command.");
    }
}
