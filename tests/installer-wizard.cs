using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

// The worker's HKCU and data roots have already been redirected by InstallerLifecycle.
internal static class InstallerWizard
{
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr mode, int flags, int access, IntPtr security);
    [DllImport("user32.dll", SetLastError = true)] private static extern bool SetThreadDesktop(IntPtr desktop);
    [DllImport("user32.dll")] private static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("user32.dll")] private static extern IntPtr GetThreadDesktop(int thread);
    [DllImport("kernel32.dll")] private static extern int GetCurrentThreadId();

    private static T Field<T>(Form form, string name)
    {
        var info = form.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
        return (T)info.GetValue(form);
    }

    private static void Click(Form form, string field)
    {
        Button button = Field<Button>(form, field);
        if (!button.Visible || !button.Enabled)
            throw new InvalidOperationException("Unavailable button: " + field + " step=" + Field<int>(form, "_step") +
                " visible=" + button.Visible + " enabled=" + button.Enabled + " form visible=" + form.Visible);
        button.PerformClick();
        Application.DoEvents();
    }

    private static void Capture(Form form, string name)
    {
        form.PerformLayout();
        Console.WriteLine("Wizard screenshot " + name);
        form.Refresh();
        Application.DoEvents();
        using (var image = new Bitmap(form.Width, form.Height))
        {
            form.DrawToBitmap(image, new Rectangle(Point.Empty, image.Size));
            image.Save(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "wizard-" + name + ".png"), ImageFormat.Png);
        }
    }

    // Replace only the temporary path in screenshots. Exercise the real value on every action.
    private static void CapturePath(Form form, string name, Control control, string path)
    {
        string original = control.Text;
        if (!original.Contains(path)) throw new InvalidOperationException("Wrong location on " + name);
        try
        {
            control.Text = original.Replace(path, @"C:\Example\WordEnhancedSearch");
            Capture(form, name);
        }
        finally { control.Text = original; }
    }

    private static void CheckDone(Form form, bool zh, bool removed)
    {
        RequireStep(form, 3);
        string title = removed ? (zh ? "卸载已完成" : "Uninstall Complete") : (zh ? "安装已完成" : "Installation Complete");
        string summary = removed ? (zh ? "已保留" : "were kept") : (zh ? "安装目录" : "Installed in");
        if (!Field<Label>(form, "_lblDoneTitle").Text.Contains(title) ||
            !Field<Label>(form, "_lblDoneSummary").Text.Contains(summary) ||
            Field<Button>(form, "_btnOpenFolder").Visible == removed ||
            Field<Button>(form, "_btnNext").Text != (zh ? "完成" : "Finish"))
            throw new InvalidOperationException("Inconsistent completion page.");
    }

    private static void RequireStep(Form form, int step)
    {
        if (Field<int>(form, "_step") != step) throw new InvalidOperationException("Expected step " + step);
    }

    private static void Complete(Form form)
    {
        Click(form, "_btnNext");
        var watch = Stopwatch.StartNew();
        while (Field<bool>(form, "_busy") || Field<int>(form, "_step") == 2)
        {
            if (watch.Elapsed.TotalSeconds > 30) throw new TimeoutException("Setup wizard is still busy.");
            Application.DoEvents();
            Thread.Sleep(25);
        }
        RequireStep(form, 3);
    }

    private static Form Create(Assembly setup, string dir)
    {
        var type = setup.GetType("PluginSetup.SetupWizardForm", true);
        var form = (Form)Activator.CreateInstance(type, new object[] { false, dir });
        form.ShowInTaskbar = false;
        form.Show();
        Application.DoEvents();
        return form;
    }

    private static void WalkThrough(Assembly setup, string dir, Action checkInstall, Action checkRemoval)
    {
        using (Form form = Create(setup, dir))
        {
            RequireStep(form, 0);
            if (!Field<bool>(form, "_isZh")) Click(form, "_btnLang");
            var next = Field<Button>(form, "_btnNext");
            Point nextPosition = next.Location;
            if (next.Bounds.IntersectsWith(Field<Button>(form, "_btnCancel").Bounds))
                throw new InvalidOperationException("Overlapping footer buttons.");
            Capture(form, "welcome-zh");
            Click(form, "_btnLang");
            if (next.Location != nextPosition) throw new InvalidOperationException("Moved footer on language switch.");
            Capture(form, "welcome-en");
            Click(form, "_btnNext");
            RequireStep(form, 1);
            var destination = Field<TextBox>(form, "_txtInstallDir");
            CapturePath(form, "options-en", destination, dir);
            Click(form, "_btnLang");
            CapturePath(form, "options-zh", destination, dir);
            Field<CheckBox>(form, "_chkWps").Checked = false;
            if (!Field<CheckBox>(form, "_chkWord").Checked || !Field<CheckBox>(form, "_chkAppsEntry").Checked)
                throw new InvalidOperationException("Unexpected wizard defaults.");
            Complete(form);
            checkInstall();
            var summary = Field<Label>(form, "_lblDoneSummary");
            CheckDone(form, true, false);
            CapturePath(form, "complete-zh", summary, dir);
            Click(form, "_btnLang");
            CheckDone(form, false, false);
            CapturePath(form, "complete-en", summary, dir);
            Click(form, "_btnNext");
        }
        using (Form form = Create(setup, null))
        {
            if (Field<TextBox>(form, "_txtInstallDir").Text != dir || Field<CheckBox>(form, "_chkWps").Checked)
                throw new InvalidOperationException("Lost install location or host choice.");
            if (!Field<bool>(form, "_isZh")) Click(form, "_btnLang");
            Capture(form, "installed-zh");
            Click(form, "_btnGotoUninstall");
            RequireStep(form, 4);
            if (Field<CheckBox>(form, "_chkPurgeData").Checked) throw new InvalidOperationException("Purge must be opt-in.");
            var path = Field<Label>(form, "_lblUnPath");
            CapturePath(form, "uninstall-zh", path, dir);
            Click(form, "_btnLang");
            CapturePath(form, "uninstall-en", path, dir);
            Complete(form);
            checkRemoval();
            CheckDone(form, false, true);
            Capture(form, "removed-en");
            Click(form, "_btnLang");
            CheckDone(form, true, true);
            Capture(form, "removed-zh");
            Click(form, "_btnNext");
        }
        Console.WriteLine("PASS private wizard, bilingual completion pages, stable footer, host choice and path on reopen, opt-in purge and uninstall");
    }

    internal static void Run(Assembly setup, string dir, Action checkInstall, Action checkRemoval)
    {
        IntPtr desktop = CreateDesktop("EsTest" + Guid.NewGuid().ToString("N"), IntPtr.Zero, IntPtr.Zero, 0, 0x01ff, IntPtr.Zero);
        if (desktop == IntPtr.Zero) throw new Win32Exception();
        try
        {
            Exception failure = null;
            var thread = new Thread(() =>
            {
                try
                {
                    if (!SetThreadDesktop(desktop)) throw new Win32Exception();
                    if (GetThreadDesktop(GetCurrentThreadId()) != desktop) throw new InvalidOperationException("Unexpected desktop.");
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    using (var context = new ApplicationContext())
                    using (var start = new System.Windows.Forms.Timer { Interval = 10 })
                    {
                        start.Tick += (s, e) =>
                        {
                            start.Stop();
                            try { WalkThrough(setup, dir, checkInstall, checkRemoval); }
                            catch (Exception ex) { failure = ex; }
                            finally { context.ExitThread(); }
                        };
                        start.Start();
                        Application.Run(context);
                    }
                }
                catch (Exception ex) { failure = ex; }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            if (failure != null) throw failure;
        }
        finally { CloseDesktop(desktop); }
    }
}
