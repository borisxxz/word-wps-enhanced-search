using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace EnhancedSearchAddIn
{
    [ComVisible(true)]
    [Guid("A1E45D10-6C2B-4B9E-9A11-5E80D2010001")]
    [ProgId("EnhancedSearchAddIn.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        private class PaneEntry
        {
            public dynamic TaskPane;
            public SearchPaneControl Control;
        }

        private object _application;
        private ICTPFactory _ctpFactory;
        private readonly Dictionary<string, PaneEntry> _panesByWin = new Dictionary<string, PaneEntry>();
        private WordSearchAdapter _adapter;
        private Form _fallbackWindow;
        private SearchPaneControl _fallbackControl;
        private string _initError;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _application = Application;
            try
            {
                NativeBootstrap.EnsureInitialized();
                _initError = null;
            }
            catch (Exception ex)
            {
                // Keep Ribbon alive instead of throwing to Office (which triggers Resiliency auto-disable!)
                _initError = ex.Message;
                DiagLog.Error("Connect", "NativeBootstrap failed during OnConnection", ex);
            }
            _adapter = new WordSearchAdapter(Application);
            DiagLog.Info("Connect", "EnhancedSearchAddIn connected (arch=" + (IntPtr.Size == 8 ? "x64" : "x86") + ")");
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            DiagLog.Info("Connect", "EnhancedSearchAddIn disconnecting");
            foreach (var kv in _panesByWin)
            {
                try { if (kv.Value.TaskPane != null) kv.Value.TaskPane.Visible = false; } catch { }
                try { if (kv.Value.Control != null && !kv.Value.Control.IsDisposed) kv.Value.Control.Dispose(); } catch { }
                try { object tp = kv.Value.TaskPane; if (tp != null && Marshal.IsComObject(tp)) Marshal.ReleaseComObject(tp); } catch { }
            }
            _panesByWin.Clear();

            try
            {
                if (_fallbackWindow != null && !_fallbackWindow.IsDisposed)
                {
                    _fallbackWindow.Close();
                    _fallbackWindow.Dispose();
                    _fallbackWindow = null;
                }
                _fallbackControl = null;
            }
            catch { }

            try { if (_adapter != null) { _adapter.Dispose(); _adapter = null; } } catch { }
            try { if (_ctpFactory != null && Marshal.IsComObject(_ctpFactory)) Marshal.ReleaseComObject(_ctpFactory); _ctpFactory = null; } catch { }
            try { if (_application != null && Marshal.IsComObject(_application)) Marshal.ReleaseComObject(_application); _application = null; } catch { }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string RibbonID)
        {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>
  <ribbon>
    <tabs>
      <tab id='TabEnhancedSearch' label='增强搜索'>
        <group id='GrpEnhancedSearchMain' label='搜索与清洗'>
          <button id='BtnEsTogglePane' label='增强搜索面板' size='large' getImage='GetRibbonImage' onAction='OnToggleSearchPane' screentip='打开或关闭零浏览器增强搜索侧边栏（Rust 高性能引擎）' />
          <button id='BtnEsBatch' label='批量清洗方案' size='large' getImage='GetRibbonImage' onAction='OnOpenBatchClean' screentip='打开多规则批量正则清洗方案（支持单步 Ctrl+Z 撤销）' />
          <button id='BtnEsClearHl' label='清除临时高亮' size='normal' getImage='GetRibbonImage' onAction='OnClearHighlights' screentip='恢复当前文档的原始高亮颜色，保存前请核对' />
          <button id='BtnEsRegexRef' label='正则语法表' size='normal' getImage='GetRibbonImage' onAction='OnOpenRegexRef' screentip='打开内置正则表达式语法速查表（支持筛选与一键插入）' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public object GetRibbonImage(IRibbonControl control)
        {
            try { return RibbonIcons.GetRibbonPicture(control != null ? control.Id : ""); }
            catch (Exception ex) { DiagLog.Warn("Ribbon", "GetRibbonImage failed: " + ex.Message); return null; }
        }

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            _ctpFactory = CTPFactoryInst;
        }

        private bool CheckInitReady()
        {
            if (string.IsNullOrEmpty(_initError)) return true;
            try
            {
                NativeBootstrap.EnsureInitialized();
                _initError = null;
                return true;
            }
            catch (Exception ex)
            {
                _initError = ex.Message;
                MessageBox.Show(
                    "增强搜索 Rust 核心加载失败：\r\n" + _initError + "\r\n\r\n诊断日志目录：" + DiagLog.LogDir,
                    "增强搜索初始化异常",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr window, uint flags);

        private string GetActiveWindowKey(out object activeWinObj)
        {
            activeWinObj = Type.Missing;
            try
            {
                dynamic app = _application;
                if (app != null && Convert.ToInt32(app.Windows.Count) > 0)
                {
                    dynamic win = app.ActiveWindow;
                    activeWinObj = win;
                    try
                    {
                        // WPS tabs have distinct child HWNDs but share the frame's docking area.
                        // Word SDI windows already return their own top-level HWND.
                        const uint GA_ROOT = 2;
                        IntPtr window = new IntPtr(Convert.ToInt32(win.Hwnd));
                        IntPtr frame = GetAncestor(window, GA_ROOT);
                        if (window != IntPtr.Zero) return "hwnd:" + (frame != IntPtr.Zero ? frame : window);
                    }
                    catch { }
                    try { return "cap:" + Convert.ToString(win.Caption); } catch { }
                }
            }
            catch { }
            return "default";
        }

        private void PruneDeadPanes()
        {
            var dead = new List<string>();
            foreach (var kv in _panesByWin)
            {
                try { var _ = kv.Value.TaskPane.Visible; }
                catch { dead.Add(kv.Key); }
            }
            foreach (string k in dead)
            {
                var e = _panesByWin[k];
                try { if (e.Control != null && !e.Control.IsDisposed) e.Control.Dispose(); } catch { }
                try { object tp = e.TaskPane; if (tp != null && Marshal.IsComObject(tp)) Marshal.ReleaseComObject(tp); } catch { }
                _panesByWin.Remove(k);
            }
        }

        private SearchPaneControl ShowPane(bool toggle, out bool isNowVisible)
        {
            isNowVisible = false;
            if (!CheckInitReady()) return null;

            PruneDeadPanes();
            object activeWin;
            string winKey = GetActiveWindowKey(out activeWin);

            if (_ctpFactory != null)
            {
                PaneEntry entry;
                if (_panesByWin.TryGetValue(winKey, out entry))
                {
                    try
                    {
                        bool cur = Convert.ToBoolean(entry.TaskPane.Visible);
                        bool target = toggle ? !cur : true;
                        entry.TaskPane.Visible = target;
                        isNowVisible = target;
                        return entry.Control;
                    }
                    catch
                    {
                        try { if (entry.Control != null && !entry.Control.IsDisposed) entry.Control.Dispose(); } catch { }
                        try { object tp = entry.TaskPane; if (tp != null && Marshal.IsComObject(tp)) Marshal.ReleaseComObject(tp); } catch { }
                        _panesByWin.Remove(winKey);
                    }
                }

                try
                {
                    // Bind CTP to the current SDI ActiveWindow (falls back to Type.Missing on WPS if needed)
                    DiagLog.Startup("CreateCTP begin");
                    dynamic ctp;
                    try { ctp = _ctpFactory.CreateCTP("EnhancedSearchAddIn.TaskPaneControl", "增强搜索", activeWin); }
                    catch { ctp = _ctpFactory.CreateCTP("EnhancedSearchAddIn.TaskPaneControl", "增强搜索", Type.Missing); }
                    var ctrl = ctp.ContentControl as SearchPaneControl;
                    DiagLog.Startup("CreateCTP end");
                    if (ctrl != null && _adapter != null) ctrl.AttachAdapter(_adapter);
                    DiagLog.Startup("preferences loaded");
                    ApplyComfortablePaneWidth(ctp, ctrl, 490);
                    DiagLog.Startup("pane shown");
                    _panesByWin[winKey] = new PaneEntry { TaskPane = ctp, Control = ctrl };
                    isNowVisible = true;
                    return ctrl;
                }
                catch (Exception ex)
                {
                    DiagLog.Warn("Connect", "CreateCTP failed, using floating tool window: " + ex.Message);
                }
            }

            if (_fallbackWindow == null || _fallbackWindow.IsDisposed)
            {
                _fallbackControl = new SearchPaneControl();
                if (_adapter != null) _fallbackControl.AttachAdapter(_adapter);
                int fw = UiDpi.RecommendedPaneWidthPx(450);
                int fh = Math.Min((int)(Screen.PrimaryScreen.WorkingArea.Height * 0.88), (int)Math.Round(760 * UiDpi.GetSystemScale()));
                _fallbackWindow = new Form
                {
                    Text = "增强搜索 [Rust Core]",
                    Width = fw,
                    Height = fh,
                    TopMost = true,
                    FormBorderStyle = FormBorderStyle.SizableToolWindow,
                    StartPosition = FormStartPosition.Manual,
                    Location = new Point(Math.Max(20, Screen.PrimaryScreen.WorkingArea.Right - fw - 20), 60)
                };
                _fallbackWindow.Controls.Add(_fallbackControl);
                _fallbackWindow.FormClosing += (s, e) =>
                {
                    if (e.CloseReason == CloseReason.UserClosing)
                    {
                        e.Cancel = true;
                        _fallbackWindow.Hide();
                    }
                };
            }
            if (toggle && _fallbackWindow.Visible)
            {
                _fallbackWindow.Hide();
                isNowVisible = false;
            }
            else
            {
                _fallbackWindow.Show();
                _fallbackWindow.BringToFront();
                isNowVisible = true;
            }
            return _fallbackControl;
        }

        private SearchPaneControl GetActiveControlOrNull()
        {
            object activeWin;
            string winKey = GetActiveWindowKey(out activeWin);
            PaneEntry entry;
            if (_panesByWin.TryGetValue(winKey, out entry)) return entry.Control;
            return _fallbackControl;
        }

        private static void ApplyComfortablePaneWidth(dynamic ctp, UserControl ctrl, int targetDip96)
        {
            int targetPx = UiDpi.RecommendedPaneWidthPx(targetDip96);
            try { ctp.Width = targetPx; } catch { }
            try { ctp.Visible = true; } catch { }
            // Set Width AGAIN after Visible=true because Word & WPS ignore Width set prior to first show!
            try { ctp.Width = targetPx; } catch { }

            if (ctrl != null && !ctrl.IsDisposed)
            {
                var timer = new System.Windows.Forms.Timer { Interval = 130 };
                timer.Tick += (s, e) =>
                {
                    timer.Stop();
                    timer.Dispose();
                    try
                    {
                        if (ctrl.IsDisposed) return;
                        int actualPx = ctrl.ClientSize.Width;
                        int desiredPx = UiDpi.RecommendedPaneWidthPx(targetDip96);
                        if (actualPx > 40 && actualPx < (int)(desiredPx * 0.84))
                        {
                            int curCtpW = 0;
                            try { curCtpW = Convert.ToInt32(ctp.Width); } catch { }
                            if (curCtpW < desiredPx - 20)
                            {
                                ctp.Width = desiredPx;
                            }
                            else
                            {
                                int maxCap = Math.Max(desiredPx, (int)(UiDpi.GetPhysicalScreenWidth() * 0.42));
                                int boosted = Math.Min(maxCap, (int)Math.Round(curCtpW * ((double)desiredPx / actualPx)));
                                if (boosted > curCtpW) ctp.Width = boosted;
                            }
                        }
                        else if (actualPx > (int)(desiredPx * 1.45))
                        {
                            ctp.Width = targetDip96;
                        }
                    }
                    catch { }
                };
                timer.Start();
            }
        }

        public void OnToggleSearchPane(IRibbonControl control)
        {
            DiagLog.Startup("ribbon callback");
            bool visible;
            var ctrl = ShowPane(true, out visible);
            // Only focus & auto-fill from selection when opening (never when hiding!)
            if (visible && ctrl != null) ctrl.FocusSearchInput();
        }

        public void OnOpenBatchClean(IRibbonControl control)
        {
            bool visible;
            var ctrl = ShowPane(false, out visible);
            if (ctrl != null) ctrl.SwitchToTab(1);
        }

        public void OnOpenRegexRef(IRibbonControl control)
        {
            bool visible;
            var ctrl = ShowPane(false, out visible);
            if (ctrl != null) ctrl.SwitchToTab(3);
        }

        public void OnClearHighlights(IRibbonControl control)
        {
            var ctrl = GetActiveControlOrNull();
            if (ctrl != null)
            {
                ctrl.ClearHighlights();
            }
            else if (_adapter != null)
            {
                try { _adapter.HandleRpc("doc.clearTempHighlights", null); }
                catch (Exception ex) { DiagLog.Warn("Ribbon", "Clear highlights failed: " + ex.Message); }
            }
        }
    }
}
