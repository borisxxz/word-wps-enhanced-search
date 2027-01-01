using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PluginSetup
{
    internal static class DpiUtil
    {
        [DllImport("user32.dll")] private static extern bool SetProcessDpiAwarenessContext(IntPtr dpiContext);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr hdc);
        [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(IntPtr hdc, int nIndex);

        public static void EnablePerMonitorDpi()
        {
            try { SetProcessDpiAwarenessContext(new IntPtr(-4)); } catch { }
        }

        public static float GetScale()
        {
            try
            {
                IntPtr dc = GetDC(IntPtr.Zero);
                if (dc != IntPtr.Zero)
                {
                    int dpi = GetDeviceCaps(dc, 88);
                    ReleaseDC(IntPtr.Zero, dc);
                    if (dpi >= 96 && dpi <= 384) return dpi / 96f;
                }
            }
            catch { }
            return 1f;
        }
    }

    internal static class InstallerEngine
    {
        private static string localRoot = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        private static string roamingRoot = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);

        public static string DefaultInstallDir()
        {
            return Path.Combine(localRoot, SetupConfig.DefaultDirName);
        }

        public static string GetExistingInstallDir()
        {
            return SetupRegistry.Location();
        }

        private static string ResolveDirectory(string requested, string previous)
        {
            string dir = SetupFiles.Normalize(string.IsNullOrWhiteSpace(requested) ? previous ?? DefaultInstallDir() : requested);
            if (previous != null && !string.Equals(SetupFiles.Normalize(previous), dir, StringComparison.OrdinalIgnoreCase))
                throw new IOException("An installation already exists at " + previous + ". Uninstall it before changing folders.");
            return dir;
        }

        private static void RunExclusive(Action action)
        {
            using (var mutex = new System.Threading.Mutex(false, @"Local\WordEnhancedSearch.Setup"))
            {
                try
                {
                    if (!mutex.WaitOne(0)) throw new IOException("Another setup is running. Wait for it to finish.");
                }
                catch (System.Threading.AbandonedMutexException) { }
                try { action(); } finally { mutex.ReleaseMutex(); }
            }
        }

        public static bool DetectWordInstalled()
        {
            try
            {
                if (Type.GetTypeFromProgID("Word.Application") != null) return true;
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office"))
                    if (k != null) return true;
            }
            catch { }
            return false;
        }

        public static bool DetectWpsInstalled()
        {
            try
            {
                if (Type.GetTypeFromProgID("KWPS.Application") != null) return true;
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Kingsoft\Office"))
                    if (k != null) return true;
            }
            catch { }
            return false;
        }

        public static List<string> DetectRunningHostApps()
        {
            var running = new List<string>();
            try
            {
                foreach (var p in Process.GetProcessesByName("WINWORD"))
                {
                    try { if (p.MainWindowHandle != IntPtr.Zero) { running.Add("Microsoft Word"); break; } }
                    catch { }
                }
            }
            catch { }
            try
            {
                foreach (var p in Process.GetProcessesByName("wps"))
                {
                    try { if (p.MainWindowHandle != IntPtr.Zero) { running.Add("WPS Office"); break; } }
                    catch { }
                }
            }
            catch { }
            return running;
        }

        public static void Install(string installDir, bool registerWord, bool registerWps,
            bool registerUninstall, Action<int, string> onProgress)
        {
            var report = onProgress ?? delegate { };
            RunExclusive(() =>
            {
                string previous = GetExistingInstallDir();
                string dir = ResolveDirectory(installDir, previous);
                report(8, "Checking installation folder: " + dir);
                using (var files = new SetupFiles(dir, previous != null, SetupRegistry.Inventory()))
                using (var registry = new SetupRegistry())
                {
                    var inventory = files.Install(report);
                    report(58, "Registering the per-user COM classes and selected hosts...");
                    registry.Register(dir, files, inventory, registerWord, registerWps, registerUninstall);
                    report(94, "Finishing installation...");
                    files.Commit();
                    registry.Commit();
                }
            });
            report(100, "Installation completed.");
        }

        public static void Uninstall(string installDir, bool purgeUserData, Action<int, string> onProgress)
        {
            var report = onProgress ?? delegate { };
            RunExclusive(() =>
            {
                string previous = GetExistingInstallDir();
                if (previous != null)
                {
                    string dir = ResolveDirectory(installDir, previous);
                    report(12, "Checking the registered installation...");
                    using (var files = new SetupFiles(dir, true, SetupRegistry.Inventory()))
                    using (var registry = new SetupRegistry())
                    {
                        files.Remove(report);
                        report(46, "Removing this add-in's registration...");
                        registry.Unregister();
                        report(72, "Removing package files...");
                        files.Commit();
                        registry.Commit();
                    }
                }
                if (purgeUserData)
                {
                    report(85, "Removing saved settings and plug-in logs...");
                    SetupFiles.PurgeData(Path.Combine(roamingRoot, SetupConfig.DataDirName),
                        Path.Combine(localRoot, SetupConfig.DataDirName));
                }
            });
            report(100, "Uninstall completed.");
        }
    }

    internal class SetupWizardForm : Form
    {
        private readonly float _sc;
        private readonly bool _uninstallOnlyMode;
        private readonly string _archBadge;
        private bool _isZh;
        private int _step; // 0=Welcome, 1=Options, 2=Progress, 3=Finish, 4=UninstallConfirm
        private bool _busy;
        private string _existingDir;

        private readonly Font _fBase, _fBold, _fTitle, _fSub, _fSmall, _fMono;
        private Panel _pnlSidebar, _pnlContent, _pnlFooter;
        private Panel[] _pages;
        private Button _btnBack, _btnNext, _btnCancel, _btnLang;

        // Step 0 controls
        private Label _lblWTitle, _lblWSub, _lblEnvWord, _lblEnvWps, _lblRunWarn, _lblExistingNote;
        private Panel _pnlRunWarn, _pnlExisting;
        private Button _btnRefreshEnv, _btnGotoUninstall;
        private readonly List<Label> _highlightLabels = new List<Label>();

        // Step 1 controls
        private Label _lblOptTitle, _lblDirLbl, _lblSpaceNote;
        private TextBox _txtInstallDir;
        private Button _btnBrowse;
        private CheckBox _chkWord, _chkWps, _chkAppsEntry;

        // Step 2 controls
        private Label _lblProgTitle, _lblProgSub;
        private ProgressBar _progBar;
        private TextBox _txtLog;

        // Step 3 controls
        private Label _lblDoneTitle, _lblDoneSub, _lblDoneSummary;
        private Button _btnOpenFolder;
        private bool _finishedUninstall;

        // Step 4 (Uninstall confirmation) controls
        private Label _lblUnTitle, _lblUnSub, _lblUnPath;
        private CheckBox _chkPurgeData;

        private static readonly Color ColBg = Color.FromArgb(248, 250, 252);
        private static readonly Color ColCard = Color.White;
        private static readonly Color ColBorder = Color.FromArgb(221, 228, 238);
        private static readonly Color ColText = Color.FromArgb(15, 23, 42);
        private static readonly Color ColMuted = Color.FromArgb(71, 85, 105);
        private static readonly Color ColOk = Color.FromArgb(22, 163, 74);
        private static readonly Color ColWarnBg = Color.FromArgb(255, 251, 235);
        private static readonly Color ColWarnText = Color.FromArgb(146, 64, 14);
        private static readonly Color ColDanger = Color.FromArgb(220, 38, 38);

        public SetupWizardForm(bool uninstallMode, string overrideDir)
        {
            _uninstallOnlyMode = uninstallMode;
            _archBadge = DetectBundledArchLabel();
            _isZh = CultureInfo.CurrentUICulture.Name.StartsWith("zh", StringComparison.OrdinalIgnoreCase);
            _sc = DpiUtil.GetScale();
            _existingDir = InstallerEngine.GetExistingInstallDir();

            _fBase = new Font("Microsoft YaHei UI", 9.2F, FontStyle.Regular);
            _fBold = new Font("Microsoft YaHei UI", 9.2F, FontStyle.Bold);
            _fTitle = new Font("Microsoft YaHei UI", 13.5F, FontStyle.Bold);
            _fSub = new Font("Microsoft YaHei UI", 9.6F, FontStyle.Regular);
            _fSmall = new Font("Microsoft YaHei UI", 8.4F, FontStyle.Regular);
            _fMono = new Font("Consolas", 8.6F, FontStyle.Regular);

            AutoScaleMode = AutoScaleMode.None;
            Font = _fBase;
            ForeColor = ColText;
            BackColor = ColCard;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(680), S(475));

            try { Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location); } catch { }

            BuildLayout();
            FormClosing += (s, e) => { if (_busy && e.CloseReason == CloseReason.UserClosing) e.Cancel = true; };
            _chkWord.Checked = SetupRegistry.Option("Word");
            _chkWps.Checked = SetupRegistry.Option("WPS");
            _chkAppsEntry.Checked = SetupRegistry.Option("AppsEntry");
            if (!string.IsNullOrWhiteSpace(overrideDir)) _txtInstallDir.Text = overrideDir;
            else if (!string.IsNullOrWhiteSpace(_existingDir)) _txtInstallDir.Text = _existingDir;
            else _txtInstallDir.Text = InstallerEngine.DefaultInstallDir();

            ApplyLocalization();
            ShowStep(_uninstallOnlyMode ? 4 : 0);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _fBase.Dispose(); } catch { }
                try { _fBold.Dispose(); } catch { }
                try { _fTitle.Dispose(); } catch { }
                try { _fSub.Dispose(); } catch { }
                try { _fSmall.Dispose(); } catch { }
                try { _fMono.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }

        private int S(int v) { return Math.Max(1, (int)Math.Round(v * _sc)); }

        private static string DetectBundledArchLabel()
        {
            try
            {
                bool has64 = false, has32 = false;
                using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("Payload.zip"))
                {
                    if (s != null)
                    {
                        using (var zip = new ZipArchive(s, ZipArchiveMode.Read))
                        {
                            foreach (var e in zip.Entries)
                            {
                                string n = (e.FullName ?? "").Replace('\\', '/');
                                if (n.IndexOf("native/x64/", StringComparison.OrdinalIgnoreCase) >= 0) has64 = true;
                                if (n.IndexOf("native/x86/", StringComparison.OrdinalIgnoreCase) >= 0) has32 = true;
                            }
                        }
                    }
                }
                if (has64 && has32) return "x64 / x86";
                if (has32) return "x86";
            }
            catch { }
            return "x64";
        }

        private Button MakeBtn(string text, bool primary, bool danger = false)
        {
            var b = new Button
            {
                Text = text,
                Height = S(34),
                Width = S(104),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                UseMnemonic = false,
                Font = primary ? _fBold : _fBase
            };
            b.FlatAppearance.BorderSize = 1;
            if (primary)
            {
                b.BackColor = danger ? ColDanger : SetupConfig.BrandAccent;
                b.ForeColor = Color.White;
                b.FlatAppearance.BorderColor = b.BackColor;
            }
            else if (danger)
            {
                b.BackColor = Color.FromArgb(254, 242, 242);
                b.ForeColor = ColDanger;
                b.FlatAppearance.BorderColor = Color.FromArgb(252, 165, 165);
            }
            else
            {
                b.BackColor = Color.White;
                b.ForeColor = ColText;
                b.FlatAppearance.BorderColor = ColBorder;
            }
            return b;
        }

        private void BuildLayout()
        {
            // Left branded sidebar
            _pnlSidebar = new Panel { Dock = DockStyle.Left, Width = S(190) };
            _pnlSidebar.Paint += OnPaintSidebar;

            // Bottom footer bar (explicit initial size + Resize handler to avoid Dock/Anchor shift)
            _pnlFooter = new Panel { Dock = DockStyle.Bottom, Height = S(58), Width = S(490), BackColor = ColBg };
            _pnlFooter.Paint += (s, e) =>
            {
                using (var p = new Pen(ColBorder, 1))
                    e.Graphics.DrawLine(p, 0, 0, _pnlFooter.Width, 0);
            };
            _pnlFooter.Resize += (s, e) => LayoutFooterButtons();

            _btnLang = new Button
            {
                Text = "EN",
                Width = S(54),
                Height = S(30),
                Location = new Point(S(20), S(14)),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = ColMuted,
                Font = _fSmall,
                Cursor = Cursors.Hand,
                UseMnemonic = false
            };
            _btnLang.FlatAppearance.BorderColor = ColBorder;
            _btnLang.Click += (s, e) => { _isZh = !_isZh; ApplyLocalization(); _pnlSidebar.Invalidate(); };

            _btnCancel = MakeBtn("取消", false);
            _btnCancel.Click += (s, e) => { if (!_busy) Close(); };

            _btnNext = MakeBtn("下一步 >", true);
            _btnNext.Click += (s, e) => OnNextClick();

            _btnBack = MakeBtn("< 上一步", false);
            _btnBack.Click += (s, e) => { if (_step == 1) ShowStep(0); else if (_step == 4 && !_uninstallOnlyMode) ShowStep(0); };

            _pnlFooter.Controls.Add(_btnLang);
            _pnlFooter.Controls.Add(_btnBack);
            _pnlFooter.Controls.Add(_btnNext);
            _pnlFooter.Controls.Add(_btnCancel);
            LayoutFooterButtons();

            // Right content area
            _pnlContent = new Panel { Dock = DockStyle.Fill, BackColor = ColCard };
            var rightHost = new Panel { Dock = DockStyle.Fill, BackColor = ColCard };
            rightHost.Controls.Add(_pnlContent);
            rightHost.Controls.Add(_pnlFooter);

            _pages = new Panel[5];
            _pages[0] = BuildWelcomePage();
            _pages[1] = BuildOptionsPage();
            _pages[2] = BuildProgressPage();
            _pages[3] = BuildFinishPage();
            _pages[4] = BuildUninstallConfirmPage();
            foreach (var p in _pages)
            {
                p.Dock = DockStyle.Fill;
                p.Visible = false;
                _pnlContent.Controls.Add(p);
            }

            Controls.Add(rightHost);
            Controls.Add(_pnlSidebar);
        }

        private void OnPaintSidebar(object sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            var r = _pnlSidebar.ClientRectangle;
            using (var br = new LinearGradientBrush(r, SetupConfig.BrandTop, SetupConfig.BrandBottom, LinearGradientMode.Vertical))
                g.FillRectangle(br, r);

            // Brand emblem
            SetupConfig.DrawBrandEmblem(g, S(24), S(28), S(60));

            // Title & version badge
            string title = _isZh ? SetupConfig.ShortTitleZh : SetupConfig.ShortTitleEn;
            using (var fSideTitle = new Font("Microsoft YaHei UI", _isZh ? 13.2F : 11.4F, FontStyle.Bold))
            {
                TextRenderer.DrawText(g, title, fSideTitle, new Rectangle(S(20), S(102), r.Width - S(28), S(32)), Color.White,
                    TextFormatFlags.Left | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            }
            TextRenderer.DrawText(g, "v" + SetupConfig.Version + "  ·  " + _archBadge, _fSmall, new Rectangle(S(20), S(136), r.Width - S(28), S(20)),
                Color.FromArgb(219, 234, 254), TextFormatFlags.Left | TextFormatFlags.NoPrefix);

            // Step list
            string[] steps = _step == 4 || _finishedUninstall
                ? (_isZh ? new[] { "确认卸载", "移除组件", "卸载完成" } : new[] { "Confirm", "Removing", "Complete" })
                : (_isZh ? new[] { "1. 欢迎使用", "2. 安装选项", "3. 正在安装", "4. 安装完成" } : new[] { "1. Welcome", "2. Options", "3. Installing", "4. Finish" });

            int y = S(188);
            int curIdx = (_step == 4) ? 0 : (_finishedUninstall ? (_busy ? 1 : 2) : _step);
            for (int i = 0; i < steps.Length; i++)
            {
                bool active = i == curIdx;
                bool done = i < curIdx;
                Color dotCol = active ? Color.White : (done ? Color.FromArgb(134, 239, 172) : Color.FromArgb(130, 255, 255, 255));
                using (var brDot = new SolidBrush(dotCol))
                    g.FillEllipse(brDot, S(24), y + S(6), S(8), S(8));
                TextRenderer.DrawText(g, steps[i], active ? _fBold : _fSmall, new Rectangle(S(40), y, r.Width - S(48), S(22)),
                    active ? Color.White : Color.FromArgb(210, 230, 255), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                y += S(30);
            }

            // Bottom tag
            TextRenderer.DrawText(g, _isZh ? "零浏览器 · Rust 原生内核\r\n免管理员权限安装" : "Zero Browser · Rust Core\r\nPer-User (No Admin)",
                _fSmall, new Rectangle(S(22), r.Height - S(58), r.Width - S(36), S(44)),
                Color.FromArgb(200, 224, 255), TextFormatFlags.Left | TextFormatFlags.NoPrefix);
        }

        private Panel BuildWelcomePage()
        {
            var p = new Panel { BackColor = ColCard, Padding = new Padding(S(24), S(18), S(24), S(12)) };
            int y = S(18);
            int w = S(442);

            _lblWTitle = new Label { Location = new Point(S(24), y), Size = new Size(w, S(30)), Font = _fTitle, ForeColor = ColText, UseMnemonic = false };
            p.Controls.Add(_lblWTitle);
            y += S(34);

            _lblWSub = new Label { Location = new Point(S(24), y), Size = new Size(w, S(24)), Font = _fSub, ForeColor = ColMuted, UseMnemonic = false };
            p.Controls.Add(_lblWSub);
            y += S(30);

            for (int i = 0; i < 4; i++)
            {
                var hl = new Label { Location = new Point(S(24), y), Size = new Size(w, S(32)), Font = _fSmall, ForeColor = ColText, UseMnemonic = false };
                _highlightLabels.Add(hl);
                p.Controls.Add(hl);
                y += S(33);
            }
            y += S(6);

            // Environment detection box
            var envBox = new Panel { Location = new Point(S(24), y), Size = new Size(w, S(64)), BackColor = ColBg };
            envBox.Paint += (s, e) => { using (var pen = new Pen(ColBorder)) e.Graphics.DrawRectangle(pen, 0, 0, envBox.Width - 1, envBox.Height - 1); };
            _lblEnvWord = new Label { Location = new Point(S(12), S(10)), Size = new Size(w - S(116), S(20)), Font = _fSmall, BackColor = Color.Transparent, UseMnemonic = false };
            _lblEnvWps = new Label { Location = new Point(S(12), S(34)), Size = new Size(w - S(116), S(20)), Font = _fSmall, BackColor = Color.Transparent, UseMnemonic = false };
            _btnRefreshEnv = new Button
            {
                Location = new Point(w - S(94), S(18)), Size = new Size(S(82), S(28)),
                FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = ColMuted, Font = _fSmall, Cursor = Cursors.Hand, UseMnemonic = false
            };
            _btnRefreshEnv.FlatAppearance.BorderColor = ColBorder;
            _btnRefreshEnv.Click += (s, e) => RefreshEnvironmentStatus();
            envBox.Controls.Add(_lblEnvWord);
            envBox.Controls.Add(_lblEnvWps);
            envBox.Controls.Add(_btnRefreshEnv);
            p.Controls.Add(envBox);
            y += S(72);

            // Warning if Word/WPS open
            _pnlRunWarn = new Panel { Location = new Point(S(24), y), Size = new Size(w, S(42)), BackColor = ColWarnBg, Visible = false };
            _pnlRunWarn.Paint += (s, e) => { using (var pen = new Pen(Color.FromArgb(253, 230, 138))) e.Graphics.DrawRectangle(pen, 0, 0, _pnlRunWarn.Width - 1, _pnlRunWarn.Height - 1); };
            _lblRunWarn = new Label { Location = new Point(S(10), S(6)), Size = new Size(w - S(20), S(30)), Font = _fSmall, ForeColor = ColWarnText, BackColor = Color.Transparent, UseMnemonic = false };
            _pnlRunWarn.Controls.Add(_lblRunWarn);
            p.Controls.Add(_pnlRunWarn);

            // Existing install bar (Upgrade or Uninstall)
            _pnlExisting = new Panel { Location = new Point(S(24), y), Size = new Size(w, S(44)), BackColor = SetupConfig.BrandSoftBg, Visible = false };
            _pnlExisting.Paint += (s, e) => { using (var pen = new Pen(SetupConfig.BrandSoftBorder)) e.Graphics.DrawRectangle(pen, 0, 0, _pnlExisting.Width - 1, _pnlExisting.Height - 1); };
            _lblExistingNote = new Label { Location = new Point(S(12), S(6)), Size = new Size(w - S(116), S(32)), Font = _fSmall, ForeColor = SetupConfig.BrandAccent, BackColor = Color.Transparent, TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false };
            _btnGotoUninstall = MakeBtn("卸载插件", false, true);
            _btnGotoUninstall.Location = new Point(w - S(96), S(8));
            _btnGotoUninstall.Size = new Size(S(86), S(28));
            _btnGotoUninstall.Font = _fSmall;
            _btnGotoUninstall.Click += (s, e) => ShowStep(4);
            _pnlExisting.Controls.Add(_lblExistingNote);
            _pnlExisting.Controls.Add(_btnGotoUninstall);
            p.Controls.Add(_pnlExisting);

            return p;
        }

        private Panel BuildOptionsPage()
        {
            var p = new Panel { BackColor = ColCard };
            int y = S(22);
            int w = S(442);

            _lblOptTitle = new Label { Location = new Point(S(24), y), Size = new Size(w, S(30)), Font = _fTitle, ForeColor = ColText, UseMnemonic = false };
            p.Controls.Add(_lblOptTitle);
            y += S(40);

            _lblDirLbl = new Label { Location = new Point(S(24), y), Size = new Size(w, S(20)), Font = _fBold, ForeColor = ColText, UseMnemonic = false };
            p.Controls.Add(_lblDirLbl);
            y += S(26);

            _txtInstallDir = new TextBox { Location = new Point(S(24), y), Size = new Size(w - S(96), S(28)), Font = _fBase };
            _btnBrowse = MakeBtn("浏览...", false);
            _btnBrowse.Location = new Point(S(24) + w - S(88), y - S(2));
            _btnBrowse.Size = new Size(S(88), S(30));
            _btnBrowse.Click += (s, e) =>
            {
                using (var dlg = new FolderBrowserDialog { SelectedPath = _txtInstallDir.Text })
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        string sel = dlg.SelectedPath;
                        if (!sel.EndsWith(SetupConfig.DefaultDirName, StringComparison.OrdinalIgnoreCase))
                            sel = Path.Combine(sel, SetupConfig.DefaultDirName);
                        _txtInstallDir.Text = sel;
                    }
                }
            };
            p.Controls.Add(_txtInstallDir);
            p.Controls.Add(_btnBrowse);
            y += S(48);

            _chkWord = new CheckBox { Location = new Point(S(24), y), Size = new Size(w, S(26)), Checked = true, Font = _fBase, UseMnemonic = false, Cursor = Cursors.Hand };
            p.Controls.Add(_chkWord);
            y += S(34);

            _chkWps = new CheckBox { Location = new Point(S(24), y), Size = new Size(w, S(26)), Checked = true, Font = _fBase, UseMnemonic = false, Cursor = Cursors.Hand };
            p.Controls.Add(_chkWps);
            y += S(34);

            _chkAppsEntry = new CheckBox { Location = new Point(S(24), y), Size = new Size(w, S(26)), Checked = true, Font = _fBase, UseMnemonic = false, Cursor = Cursors.Hand };
            p.Controls.Add(_chkAppsEntry);
            y += S(44);

            _lblSpaceNote = new Label { Location = new Point(S(24), y), Size = new Size(w, S(44)), Font = _fSmall, ForeColor = ColMuted, UseMnemonic = false };
            p.Controls.Add(_lblSpaceNote);

            return p;
        }

        private Panel BuildProgressPage()
        {
            var p = new Panel { BackColor = ColCard };
            int w = S(442);

            _lblProgTitle = new Label { Location = new Point(S(24), S(22)), Size = new Size(w, S(30)), Font = _fTitle, ForeColor = ColText, UseMnemonic = false };
            _lblProgSub = new Label { Location = new Point(S(24), S(56)), Size = new Size(w, S(22)), Font = _fSmall, ForeColor = ColMuted, UseMnemonic = false };
            _progBar = new ProgressBar { Location = new Point(S(24), S(86)), Size = new Size(w, S(22)), Minimum = 0, Maximum = 100 };
            _txtLog = new TextBox
            {
                Location = new Point(S(24), S(122)), Size = new Size(w, S(238)),
                Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                BackColor = ColBg, ForeColor = ColText, Font = _fMono, BorderStyle = BorderStyle.FixedSingle
            };

            p.Controls.Add(_lblProgTitle);
            p.Controls.Add(_lblProgSub);
            p.Controls.Add(_progBar);
            p.Controls.Add(_txtLog);
            return p;
        }

        private Panel BuildFinishPage()
        {
            var p = new Panel { BackColor = ColCard };
            int w = S(442);

            _lblDoneTitle = new Label { Location = new Point(S(24), S(28)), Size = new Size(w, S(34)), Font = _fTitle, ForeColor = ColOk, UseMnemonic = false };
            _lblDoneSub = new Label { Location = new Point(S(24), S(68)), Size = new Size(w, S(48)), Font = _fSub, ForeColor = ColText, UseMnemonic = false };

            var sumBox = new Panel { Location = new Point(S(24), S(128)), Size = new Size(w, S(142)), BackColor = ColBg };
            sumBox.Paint += (s, e) => { using (var pen = new Pen(ColBorder)) e.Graphics.DrawRectangle(pen, 0, 0, sumBox.Width - 1, sumBox.Height - 1); };
            _lblDoneSummary = new Label { Location = new Point(S(14), S(12)), Size = new Size(w - S(28), S(118)), Font = _fSmall, ForeColor = ColMuted, BackColor = Color.Transparent, UseMnemonic = false };
            sumBox.Controls.Add(_lblDoneSummary);

            _btnOpenFolder = MakeBtn("打开安装目录", false);
            _btnOpenFolder.Location = new Point(S(24), S(286));
            _btnOpenFolder.Size = new Size(S(130), S(32));
            _btnOpenFolder.Click += (s, e) =>
            {
                try { if (Directory.Exists(_txtInstallDir.Text)) Process.Start("explorer.exe", _txtInstallDir.Text); } catch { }
            };

            p.Controls.Add(_lblDoneTitle);
            p.Controls.Add(_lblDoneSub);
            p.Controls.Add(sumBox);
            p.Controls.Add(_btnOpenFolder);
            return p;
        }

        private Panel BuildUninstallConfirmPage()
        {
            var p = new Panel { BackColor = ColCard };
            int w = S(442);

            _lblUnTitle = new Label { Location = new Point(S(24), S(24)), Size = new Size(w, S(32)), Font = _fTitle, ForeColor = ColDanger, UseMnemonic = false };
            _lblUnSub = new Label { Location = new Point(S(24), S(64)), Size = new Size(w, S(54)), Font = _fSub, ForeColor = ColText, UseMnemonic = false };
            _lblUnPath = new Label { Location = new Point(S(24), S(128)), Size = new Size(w, S(46)), Font = _fSmall, ForeColor = ColMuted, UseMnemonic = false };
            _chkPurgeData = new CheckBox { Location = new Point(S(24), S(188)), Size = new Size(w, S(42)), Checked = false, Font = _fBase, UseMnemonic = false, Cursor = Cursors.Hand };

            p.Controls.Add(_lblUnTitle);
            p.Controls.Add(_lblUnSub);
            p.Controls.Add(_lblUnPath);
            p.Controls.Add(_chkPurgeData);
            return p;
        }

        private void RefreshEnvironmentStatus()
        {
            bool hasWord = InstallerEngine.DetectWordInstalled();
            bool hasWps = InstallerEngine.DetectWpsInstalled();
            var running = InstallerEngine.DetectRunningHostApps();

            _lblEnvWord.ForeColor = hasWord ? ColOk : ColMuted;
            _lblEnvWord.Text = hasWord
                ? (_isZh ? "✓ 已检测到 Microsoft Word" : "✓ Microsoft Word detected")
                : (_isZh ? "○ 未检测到 Microsoft Word（仍可预注册）" : "○ Microsoft Word not detected");

            _lblEnvWps.ForeColor = hasWps ? ColOk : ColMuted;
            _lblEnvWps.Text = hasWps
                ? (_isZh ? "✓ 已检测到 WPS Office" : "✓ WPS Office detected")
                : (_isZh ? "○ 未检测到 WPS Office（仍可预注册）" : "○ WPS Office not detected");

            _pnlRunWarn.Visible = running.Count > 0;
            if (running.Count > 0)
            {
                string joined = string.Join(" / ", running.ToArray());
                _lblRunWarn.Text = _isZh
                    ? ("提示：检测到 " + joined + " 窗口正在运行，建议先关闭后再安装，安装完成后重新打开即可生效。")
                    : ("Note: " + joined + " is currently running. Please close it before installing, then reopen afterwards.");
            }

            _existingDir = InstallerEngine.GetExistingInstallDir();
            bool hasExisting = !string.IsNullOrWhiteSpace(_existingDir);
            _pnlExisting.Visible = hasExisting;
            if (hasExisting)
            {
                _pnlExisting.Top = running.Count > 0 ? (_pnlRunWarn.Bottom + S(8)) : _pnlRunWarn.Top;
                _lblExistingNote.Text = _isZh
                    ? "检测到本机已安装此插件：点击下一步可直接覆盖升级"
                    : "Already installed: click Next to upgrade in place";
            }
        }

        private string UninstallPath
        {
            get { return _uninstallOnlyMode ? _txtInstallDir.Text : _existingDir ?? _txtInstallDir.Text; }
        }

        private void LocalizeDone()
        {
            if (_finishedUninstall)
            {
                bool purge = _chkPurgeData.Checked;
                _lblDoneTitle.Text = _isZh ? "✓ 卸载已完成" : "✓ Uninstall Complete";
                _lblDoneSub.Text = _isZh
                    ? (SetupConfig.ShortTitleZh + " 已从本机安全移除，其他 Word / WPS 插件未受影响。")
                    : (SetupConfig.ShortTitleEn + " has been cleanly removed from this computer.");
                _lblDoneSummary.Text = _isZh
                    ? ("已移除本插件的注册和加载许可。\r\n" + (purge ? "已清除本地设置和插件日志。" : "已保留您的设置和插件日志，重装后可继续使用。"))
                    : ("Removed the add-in registration and WPS permissions.\r\n" + (purge ? "Settings and plug-in logs were removed." : "Your settings and plug-in logs were kept."));
                _btnOpenFolder.Visible = false;
            }
            else
            {
                bool regUn = _chkAppsEntry.Checked;
                string dir = _txtInstallDir.Text;
                _lblDoneTitle.Text = _isZh ? "✓ 安装已完成！" : "✓ Installation Complete!";
                _lblDoneSub.Text = _isZh
                    ? "重新打开所选应用，查看「增强搜索」选项卡。"
                    : "Reopen the selected apps and look for the Enhanced Search tab.";
                _lblDoneSummary.Text = _isZh
                    ? ("安装目录  " + dir + "\r\n\r\n" +
                       "若未看到选项卡，请检查加载项列表中「增强搜索」的状态。\r\n" +
                       (regUn ? "可从 Windows「已安装的应用」中卸载。" : "如需卸载，请运行安装目录中的 Uninstall.exe。"))
                    : ("Installed in " + dir + "\r\n\r\n" +
                       "If the tab is missing, check Enhanced Search in the add-ins list.\r\n" +
                       (regUn ? "Uninstall from Windows Settings." : "Run Uninstall.exe in the installation folder to remove it."));
                _btnOpenFolder.Visible = true;
            }
        }

        private void ApplyLocalization()
        {
            Text = (_isZh ? SetupConfig.NameZh : SetupConfig.NameEn) + " - " + (_isZh ? "安装向导" : "Setup") + " v" + SetupConfig.Version;
            _btnLang.Text = _isZh ? "EN" : "中文";

            _lblWTitle.Text = _isZh ? ("欢迎安装 " + SetupConfig.ShortTitleZh) : ("Install " + SetupConfig.ShortTitleEn);
            _lblWSub.Text = _isZh ? "适用于 Microsoft Word 与 WPS 文字的高性能本地插件" : "Fast, native local add-in for Microsoft Word & WPS Office";
            string[] hls = _isZh ? SetupConfig.HighlightsZh : SetupConfig.HighlightsEn;
            for (int i = 0; i < _highlightLabels.Count && i < hls.Length; i++) _highlightLabels[i].Text = hls[i];
            _btnRefreshEnv.Text = _isZh ? "重新检测" : "Refresh";
            _btnGotoUninstall.Text = _isZh ? "卸载插件" : "Uninstall";

            _lblOptTitle.Text = _isZh ? "选择安装位置与宿主集成" : "Install Location & Host Integration";
            _lblDirLbl.Text = _isZh ? "目标文件夹（免管理员权限，写入当前用户目录）：" : "Destination Folder (Per-user, no admin required):";
            _btnBrowse.Text = _isZh ? "浏览..." : "Browse...";
            _chkWord.Text = _isZh ? "在 Microsoft Word 中注册 COM 加载项" : "Register the Microsoft Word COM add-in";
            _chkWps.Text = _isZh ? "在 WPS 文字中加载（需共用 Word 注册项并加入 AddinsWL）" : "Enable WPS Writer using the Word entry and AddinsWL";
            _chkAppsEntry.Text = _isZh ? "在 Windows「已安装的应用」中显示卸载入口" : "Show the uninstaller in Windows Settings";
            _lblSpaceNote.Text = _isZh
                ? "升级保留您的收藏、清洗方案和自动加载设置。更换安装目录前，请先卸载旧版。"
                : "Upgrades keep saved searches, profiles and startup choices. Uninstall first to change folders.";

            _lblUnTitle.Text = _isZh ? ("卸载 " + SetupConfig.ShortTitleZh) : ("Uninstall " + SetupConfig.ShortTitleEn);
            _lblUnSub.Text = _isZh
                ? "此操作将从 Microsoft Word 与 WPS 文字中安全注销本插件，并移除安装目录中的程序文件（不会影响其他已安装插件）。"
                : "This will cleanly unregister the add-in from Word & WPS Office and remove installed binaries (sibling plugins stay intact).";
            _chkPurgeData.Text = _isZh
                ? "同时删除本地设置、收藏、清洗方案、搜索历史和插件日志"
                : "Also delete settings, favorites, profiles, search history and plug-in logs";

            _btnOpenFolder.Text = _isZh ? "打开安装目录" : "Open Folder";
            if (_step == 0) RefreshEnvironmentStatus();
            UpdateFooterButtons();
        }

        public void ShowStep(int step)
        {
            _step = step;
            for (int i = 0; i < _pages.Length; i++) _pages[i].Visible = (i == step);
            UpdateFooterButtons();
            _pnlSidebar.Invalidate();
        }

        private void LayoutFooterButtons()
        {
            if (_pnlFooter == null || _btnCancel == null || _btnNext == null || _btnBack == null) return;
            int right = _pnlFooter.ClientSize.Width - S(20);
            int top = (_pnlFooter.ClientSize.Height - _btnNext.Height) / 2;
            int gap = S(10);

            // Child.Visible is false until the parent form has been shown.
            if (_step != 3)
            {
                _btnCancel.Location = new Point(right - _btnCancel.Width, top);
                right = _btnCancel.Left - gap;
            }
            _btnNext.Location = new Point(right - _btnNext.Width, top);
            right = _btnNext.Left - gap;

            if (_step == 1 || (_step == 4 && !_uninstallOnlyMode))
            {
                _btnBack.Location = new Point(right - _btnBack.Width, top);
            }
            if (_btnLang != null)
            {
                _btnLang.Location = new Point(S(20), (_pnlFooter.ClientSize.Height - _btnLang.Height) / 2);
            }
        }

        private void UpdateFooterButtons()
        {
            _btnBack.Visible = (_step == 1) || (_step == 4 && !_uninstallOnlyMode);
            _btnLang.Enabled = !_busy;
            _btnBack.Enabled = !_busy;
            _btnBack.Text = _isZh ? "< 上一步" : "< Back";

            _btnCancel.Visible = _step != 3;
            _btnCancel.Enabled = !_busy;
            _btnCancel.Text = _isZh ? "取消" : "Cancel";

            _btnNext.Enabled = !_busy;
            if (_step == 0)
            {
                _btnNext.Text = _isZh ? "下一步 >" : "Next >";
                _btnNext.BackColor = SetupConfig.BrandAccent;
                _btnNext.FlatAppearance.BorderColor = SetupConfig.BrandAccent;
            }
            else if (_step == 1)
            {
                _btnNext.Text = _isZh ? "立即安装" : "Install";
                _btnNext.BackColor = SetupConfig.BrandAccent;
                _btnNext.FlatAppearance.BorderColor = SetupConfig.BrandAccent;
            }
            else if (_step == 2)
            {
                _btnNext.Text = _isZh ? "处理中..." : "Working...";
                _btnNext.Enabled = false;
            }
            else if (_step == 3)
            {
                LocalizeDone();
                _btnNext.Text = _isZh ? "完成" : "Finish";
                _btnNext.BackColor = ColOk;
                _btnNext.FlatAppearance.BorderColor = ColOk;
            }
            else if (_step == 4)
            {
                _lblUnPath.Text = (_isZh ? "安装路径：" : "Installed at: ") + UninstallPath;
                _btnNext.Text = _isZh ? "确认卸载" : "Uninstall";
                _btnNext.BackColor = ColDanger;
                _btnNext.FlatAppearance.BorderColor = ColDanger;
            }
            LayoutFooterButtons();
        }

        private void OnNextClick()
        {
            if (_busy) return;
            if (_step == 0) { ShowStep(1); return; }
            if (_step == 1) { StartInstallAsync(); return; }
            if (_step == 4) { StartUninstallAsync(); return; }
            if (_step == 3) { Close(); return; }
        }

        private async void StartInstallAsync()
        {
            string dir = (_txtInstallDir.Text ?? "").Trim();
            bool regWord = _chkWord.Checked;
            bool regWps = _chkWps.Checked;
            bool regUn = _chkAppsEntry.Checked;

            _busy = true;
            _finishedUninstall = false;
            _lblProgTitle.Text = _isZh ? "正在安装插件..." : "Installing...";
            _lblProgSub.Text = _isZh ? "请稍候，正在解压核心并写入注册表..." : "Please wait while files are extracted and registered...";
            _progBar.Value = 0;
            _txtLog.Text = "";
            ShowStep(2);

            try
            {
                await Task.Run(() =>
                {
                    InstallerEngine.Install(dir, regWord, regWps, regUn, (pct, msg) =>
                    {
                        BeginInvoke(new Action(() =>
                        {
                            _progBar.Value = Math.Max(0, Math.Min(100, pct));
                            _lblProgSub.Text = msg;
                            _txtLog.AppendText("[" + pct + "%] " + msg + "\r\n");
                        }));
                    });
                });

                _busy = false;
                _txtInstallDir.Text = InstallerEngine.GetExistingInstallDir() ?? dir;
                ShowStep(3);
            }
            catch (Exception ex)
            {
                _busy = false;
                _txtLog.AppendText("\r\n[ERROR] " + ex.Message + "\r\n");
                MessageBox.Show(
                    (_isZh ? "安装未能完成：\r\n" : "Installation failed:\r\n") + ex.Message,
                    _isZh ? "安装提示" : "Setup Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                ShowStep(1);
            }
        }

        private async void StartUninstallAsync()
        {
            string dir = UninstallPath;
            bool purge = _chkPurgeData.Checked;

            _busy = true;
            _finishedUninstall = true;
            _lblProgTitle.Text = _isZh ? "正在卸载插件..." : "Uninstalling...";
            _lblProgSub.Text = _isZh ? "正在注销 Word / WPS 注册表项并清理文件..." : "Unregistering Word / WPS entries and removing files...";
            _progBar.Value = 0;
            _txtLog.Text = "";
            ShowStep(2);

            try
            {
                await Task.Run(() =>
                {
                    InstallerEngine.Uninstall(dir, purge, (pct, msg) =>
                    {
                        BeginInvoke(new Action(() =>
                        {
                            _progBar.Value = Math.Max(0, Math.Min(100, pct));
                            _lblProgSub.Text = msg;
                            _txtLog.AppendText("[" + pct + "%] " + msg + "\r\n");
                        }));
                    });
                });

                _busy = false;
                ShowStep(3);
            }
            catch (Exception ex)
            {
                _busy = false;
                _txtLog.AppendText("\r\n[ERROR] " + ex.Message + "\r\n");
                _finishedUninstall = false;
                MessageBox.Show(ex.Message, _isZh ? "卸载提示" : "Uninstall Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                ShowStep(4);
            }
        }

        public void RenderAllScreenshots(string outDir)
        {
            Directory.CreateDirectory(outDir);
            StartPosition = FormStartPosition.Manual;
            Location = new Point(-3000, -3000);
            ShowInTaskbar = false;
            Show();
            Action<string> snap = name =>
            {
                PerformLayout();
                Application.DoEvents();
                using (var bmp = new Bitmap(Width, Height))
                {
                    DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height));
                    bmp.Save(Path.Combine(outDir, name), ImageFormat.Png);
                }
            };
            ShowStep(0); snap(SetupConfig.AppId + "_step0_welcome.png");
            ShowStep(1); snap(SetupConfig.AppId + "_step1_options.png");
            ShowStep(4); snap(SetupConfig.AppId + "_step4_uninstall.png");
            _isZh = false; ApplyLocalization();
            ShowStep(0); snap(SetupConfig.AppId + "_step0_welcome_en.png");
            Close();
        }
    }

    internal static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            bool silent = false;
            bool uninstall = string.Equals(Path.GetFileName(Assembly.GetExecutingAssembly().Location),
                SetupFiles.Uninstaller, StringComparison.OrdinalIgnoreCase);
            bool purge = false;
            string customDir = uninstall ? Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) : null;
            string shotDir = null;

            foreach (string raw in args)
            {
                string a = (raw ?? "").Trim();
                if (a.Equals("--silent", StringComparison.OrdinalIgnoreCase) || a.Equals("/S", StringComparison.OrdinalIgnoreCase)) silent = true;
                else if (a.Equals("--uninstall", StringComparison.OrdinalIgnoreCase) || a.Equals("/U", StringComparison.OrdinalIgnoreCase)) uninstall = true;
                else if (a.Equals("--purge", StringComparison.OrdinalIgnoreCase)) purge = true;
                else if (a.StartsWith("--dir=", StringComparison.OrdinalIgnoreCase)) customDir = a.Substring(6).Trim('"');
                else if (a.StartsWith("--screenshot=", StringComparison.OrdinalIgnoreCase)) shotDir = a.Substring(13).Trim('"');
            }

            if (!silent)
            {
                DpiUtil.EnablePerMonitorDpi();
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
            }
            if (!string.IsNullOrWhiteSpace(shotDir))
            {
                using (var f = new SetupWizardForm(false, customDir))
                    f.RenderAllScreenshots(shotDir);
                return 0;
            }

            if (silent)
            {
                try
                {
                    if (uninstall) InstallerEngine.Uninstall(customDir, purge, (p, m) => Console.WriteLine("[" + p + "%] " + m));
                    else InstallerEngine.Install(customDir, SetupRegistry.Option("Word"), SetupRegistry.Option("WPS"),
                        SetupRegistry.Option("AppsEntry"), (p, m) => Console.WriteLine("[" + p + "%] " + m));
                    return 0;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("ERROR: " + ex.Message);
                    return 1;
                }
            }

            SetupWizardForm wizard;
            try { wizard = new SetupWizardForm(uninstall, customDir); }
            catch (IOException ex)
            {
                MessageBox.Show(ex.Message, SetupConfig.FriendlyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 1;
            }
            using (wizard) Application.Run(wizard);
            return 0;
        }
    }
}
