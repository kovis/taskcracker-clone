using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;
using TaskCracker.Addin.Services;
using TaskCracker.Addin.UI;

namespace TaskCracker.Addin
{
    // AutoDual is REQUIRED: ribbon onAction/onLoad are late-bound via IDispatch.
    // ClassInterface.None + ComDefaultInterface(IDTExtensibility2) hid OnView* from Outlook —
    // GetCustomUI still worked (IRibbonExtensibility QI), but button clicks never reached us.
    [ComVisible(true)]
    [Guid("c9e5a13b-2d6f-4c8e-9a0b-1f2e3d4c5b6a")]
    [ProgId("TaskCrackerClone.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        Outlook.Application _app;
        ICTPFactory _ctpFactory;
        CustomTaskPane _pane;
        MatrixPaneControl _control;
        OutlookTaskService _svc;
        OutlookStoreWatch _watch;
        IRibbonUI _ribbon;
        string _ribbonXml;
        Form _floatWindow;
        MatrixPaneControl _floatControl;
        Control _ui;
        Timer _updateTimer;
        bool _updateBusy;

        static Connect()
        {
            AddinLog.Always("static ctor OK asm=" + Assembly.GetExecutingAssembly().Location);
        }

        static void Log(string msg, Exception ex)
        {
            if (ex != null) AddinLog.Error(msg, ex);
            else AddinLog.Always(msg);
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                Log("OnConnection mode=" + connectMode, null);
                _app = (Outlook.Application)application;
                _svc = new OutlookTaskService(_app);
                WireStoreWatchHooks();
                _ribbonXml = LoadRibbonXml();
                StartStoreWatch();
                Log("OnConnection OK", null);
            }
            catch (Exception ex)
            {
                Log("OnConnection FAIL", ex);
                throw;
            }
        }

        string LoadRibbonXml()
        {
            try
            {
                Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("TaskCracker.Addin.Ribbon.xml");
                if (s != null)
                {
                    using (s)
                    using (StreamReader r = new StreamReader(s))
                        return r.ReadToEnd();
                }
            }
            catch (Exception ex)
            {
                Log("LoadRibbonXml", ex);
            }
            return DefaultRibbonXml();
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            Log("OnDisconnection " + removeMode, null);
            StopStoreWatch();
            StopUpdateChecks();
            try
            {
                if (_floatWindow != null && !_floatWindow.IsDisposed)
                {
                    _floatWindow.Close();
                    _floatWindow = null;
                }
            }
            catch { }
            _floatControl = null;
            try
            {
                if (_pane != null)
                {
                    _pane.Visible = false;
                    Marshal.FinalReleaseComObject(_pane);
                    _pane = null;
                }
            }
            catch (Exception ex) { Log("OnDisconnection pane", ex); }
            _control = null;
            _svc = null;
            _ctpFactory = null;
            _app = null;
        }

        void WireStoreWatchHooks()
        {
            if (_svc == null) return;
            _svc.SuspendWatch = () => { if (_watch != null) _watch.Suspend(); };
            _svc.ResumeWatch = () => { if (_watch != null) _watch.Resume(); };
        }

        void StartStoreWatch()
        {
            StopStoreWatch();
            if (_app == null) return;
            try
            {
                _watch = new OutlookStoreWatch(_app);
                _watch.Changed += OnStoreChanged;
                WireStoreWatchHooks();
                Log("StoreWatch started", null);
            }
            catch (Exception ex) { Log("StoreWatch FAIL", ex); }
        }

        void StopStoreWatch()
        {
            if (_watch == null) return;
            try { _watch.Changed -= OnStoreChanged; _watch.Dispose(); } catch { }
            _watch = null;
        }

        void OnStoreChanged()
        {
            // Outlook COM events → refresh matrix (debounced in watch)
            try
            {
                ReloadPane(_control);
                // When floated, _control == _floatControl — do not Reload twice
                if (_floatControl != null && !object.ReferenceEquals(_floatControl, _control))
                    ReloadPane(_floatControl);
                if (MatrixPaneControl.Active != null
                    && !object.ReferenceEquals(MatrixPaneControl.Active, _control)
                    && !object.ReferenceEquals(MatrixPaneControl.Active, _floatControl))
                    ReloadPane(MatrixPaneControl.Active);
            }
            catch (Exception ex) { Log("OnStoreChanged", ex); }
        }

        static void ReloadPane(MatrixPaneControl pane)
        {
            if (pane == null || pane.IsDisposed) return;
            try
            {
                if (pane.IsHandleCreated && pane.InvokeRequired)
                    pane.BeginInvoke(new Action(pane.Reload));
                else
                    pane.Reload();
            }
            catch (Exception ex) { AddinLog.Error("ReloadPane", ex); }
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                Log("OnStartupComplete", null);
                // HideNavigationButton = skip auto-show; ribbon still opens the pane
                EnsurePane(!AppSettings.Inst.HideNavigationButton);
            }
            catch (Exception ex)
            {
                Log("OnStartupComplete FAIL", ex);
            }
            StartUpdateChecks();
        }

        void StartUpdateChecks()
        {
            try
            {
                _ui = new Control();
                IntPtr handle = _ui.Handle;
                UpdateCheck.KnownChanged += OnKnownUpdateChanged;
                _updateTimer = new Timer();
                _updateTimer.Interval = 30000;
                _updateTimer.Tick += OnUpdateTick;
                _updateTimer.Start();
            }
            catch (Exception ex) { Log("StartUpdateChecks", ex); }
        }

        void StopUpdateChecks()
        {
            UpdateCheck.KnownChanged -= OnKnownUpdateChanged;
            try { if (_updateTimer != null) { _updateTimer.Stop(); _updateTimer.Dispose(); } } catch { }
            try { if (_ui != null) _ui.Dispose(); } catch { }
            _updateTimer = null;
            _ui = null;
        }

        void OnUpdateTick(object sender, EventArgs e)
        {
            _updateTimer.Interval = 60 * 60 * 1000;
            if (_updateBusy || !UpdateCheck.Due()) return;
            _updateBusy = true;
            UpdateCheck.CheckAsync(_ui, delegate(UpdateInfo info, Exception error)
            {
                _updateBusy = false;
                if (info == null || UpdateCheck.IsSkipped(info)) return;
                Log("Update available " + UpdateCheck.Show(info.Version), null);
                UpdateCheck.Known = info;
                UpdateForm.Offer(info);
            });
        }

        void OnKnownUpdateChanged()
        {
            try { if (_ribbon != null) _ribbon.InvalidateControl("btnUpdate"); }
            catch (Exception ex) { Log("Ribbon invalidate btnUpdate", ex); }
        }

        public bool GetUpdateVisible(IRibbonControl control)
        {
            return UpdateCheck.Known != null;
        }

        public string GetUpdateLabel(IRibbonControl control)
        {
            UpdateInfo info = UpdateCheck.Known;
            return info == null ? I18n.UpdateCheckLink : string.Format(I18n.UpdateRibbon, UpdateCheck.Show(info.Version));
        }

        public void OnUpdate(IRibbonControl control)
        {
            Log("Ribbon OnUpdate", null);
            UpdateForm.Offer(UpdateCheck.Known);
        }

        public void OnBeginShutdown(ref Array custom)
        {
            try
            {
                if (_pane != null) _pane.Visible = false;
            }
            catch { }
        }

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            Log("CTPFactoryAvailable", null);
            _ctpFactory = CTPFactoryInst;
        }

        public string GetCustomUI(string ribbonID)
        {
            Log("GetCustomUI " + ribbonID, null);
            // Outlook calls GetCustomUI for Explorer AND every inspector type.
            // Returning explorer <tab> XML for Mail.Compose/Task/etc. can make Office
            // drop ALL ribbon customizations from this add-in (tab missing, pane still works).
            if (!string.Equals(ribbonID, "Microsoft.Outlook.Explorer", StringComparison.OrdinalIgnoreCase))
            {
                Log("GetCustomUI skip — ribbon only for Explorer", null);
                return null;
            }
            if (string.IsNullOrEmpty(_ribbonXml)) _ribbonXml = DefaultRibbonXml();
            return _ribbonXml;
        }

        public void Ribbon_Load(IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
            Log("Ribbon_Load", null);
        }

        public void OnOpenPane(IRibbonControl control)
        {
            Log("Ribbon OnOpenPane", null);
            // Prefer existing float window if user already popped out
            if (_floatWindow != null && !_floatWindow.IsDisposed)
            {
                _floatWindow.Visible = true;
                _floatWindow.Activate();
                if (_floatControl != null) _floatControl.Reload();
                return;
            }
            bool hadControl = _control != null && !_control.IsDisposed;
            EnsurePane(true);
            // Attach() already Reloads on first create — only refresh an existing pane
            if (hadControl && _control != null) _control.Reload();
        }

        public void OnPopOut(IRibbonControl control)
        {
            Log("Ribbon OnPopOut", null);
            ShowFloatWindow();
        }
        public void OnRefresh(IRibbonControl control)
        {
            Log("Ribbon OnRefresh", null);
            bool hadControl = _control != null && !_control.IsDisposed;
            EnsurePane(true);
            if (_control == null) return;
            // Fresh Attach already Reloaded; existing pane needs an explicit refresh
            if (hadControl) _control.Reload();
        }
        public void OnViewTaskCracker(IRibbonControl control)
        {
            Log("Ribbon OnViewTaskCracker", null);
            EnsurePane(true);
            ApplyView(ViewType.TaskCracker);
        }
        public void OnViewToday(IRibbonControl control)
        {
            Log("Ribbon OnViewToday", null);
            EnsurePane(true);
            ApplyView(ViewType.Today);
        }
        public void OnViewWorkWeek(IRibbonControl control)
        {
            Log("Ribbon OnViewWorkWeek", null);
            EnsurePane(true);
            ApplyView(ViewType.WorkWeek);
        }
        public void OnViewWeek(IRibbonControl control)
        {
            Log("Ribbon OnViewWeek", null);
            EnsurePane(true);
            ApplyView(ViewType.Week);
        }
        public void OnViewStatus(IRibbonControl control)
        {
            Log("Ribbon OnViewStatus", null);
            EnsurePane(true);
            ApplyView(ViewType.Status);
        }

        public void OnViewEisenhower(IRibbonControl control)
        {
            Log("Ribbon OnViewEisenhower", null);
            EnsurePane(true);
            ApplyView(ViewType.Eisenhower);
        }

        public void OnMailToMatrix(IRibbonControl control)
        {
            Log("Ribbon OnMailToMatrix", null);
            try
            {
                EnsurePane(true);
                if (_control == null && MatrixPaneControl.Active != null && !MatrixPaneControl.Active.IsDisposed)
                    _control = MatrixPaneControl.Active;
                int n = 0;
                if (_control != null)
                    n = _control.AddSelectedMailToMatrix();
                else if (_svc != null)
                {
                    n = _svc.AddSelectedMailToMatrix();
                    EnsurePane(true);
                    if (_control != null) _control.Reload();
                }
                if (n <= 0)
                    System.Windows.Forms.MessageBox.Show(I18n.MailToMatrixNone, "TaskCracker",
                        System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                else
                    Log("OnMailToMatrix added=" + n, null);
            }
            catch (Exception ex)
            {
                Log("OnMailToMatrix EX", ex);
            }
        }

        void ApplyView(ViewType view)
        {
            try
            {
                if (_floatControl != null && _floatWindow != null && !_floatWindow.IsDisposed)
                    _control = _floatControl;
                if (_control == null && _pane != null)
                    _control = ResolvePaneControl(_pane.ContentControl);
                if (_control == null && MatrixPaneControl.Active != null && !MatrixPaneControl.Active.IsDisposed)
                    _control = MatrixPaneControl.Active;
                if (_control == null)
                {
                    Log("ApplyView — _control null, ensuring pane", null);
                    EnsurePane(true);
                }
                if (_control == null && MatrixPaneControl.Active != null && !MatrixPaneControl.Active.IsDisposed)
                    _control = MatrixPaneControl.Active;
                if (_control == null)
                {
                    Log("ApplyView FAIL — still null after EnsurePane", null);
                    ShowFloatWindow();
                }
                if (_control != null)
                {
                    Log("ApplyView " + view + " cols-before=" + _control.GridColumnCount, null);
                    _control.SetView(view);
                    Log("ApplyView done view=" + _control.CurrentView + " cols=" + _control.GridColumnCount, null);
                }
            }
            catch (Exception ex)
            {
                Log("ApplyView EX", ex);
            }
        }
        public void OnSettings(IRibbonControl control)
        {
            EnsurePane(true);
            if (_control != null) _control.OpenSettings();
            else
            {
                using (var dlg = new SettingsForm(AppSettings.Inst))
                    dlg.ShowDialog();
            }
        }

        void EnsurePane(bool show)
        {
            if (_app == null) return;
            try
            {
                if (_ctpFactory != null)
                {
                    if (_pane == null)
                    {
                        Log("CreateCTP…", null);
                        _pane = _ctpFactory.CreateCTP("TaskCrackerClone.MatrixPane", I18n.AppName, Type.Missing);
                        _pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                        try { _pane.Width = 1100; } catch { }
                        try { _pane.DockPositionRestrict = MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNone; } catch { }
                        _control = ResolvePaneControl(_pane.ContentControl);
                        if (_control != null)
                        {
                            _control.Attach(_svc);
                            WirePopOut(_control);
                        }
                        else Log("CTP ContentControl cast failed type=" + (_pane.ContentControl == null ? "null" : _pane.ContentControl.GetType().FullName), null);
                        Log("CTP created", null);
                    }
                    else if (_control == null || (_floatWindow != null && !_floatWindow.IsDisposed))
                    {
                        // Keep float as active target; still refresh CTP control ref when needed
                        var ctp = ResolvePaneControl(_pane.ContentControl);
                        if (ctp != null)
                        {
                            if (_floatWindow == null || _floatWindow.IsDisposed)
                            {
                                _control = ctp;
                                _control.Attach(_svc);
                            }
                            WirePopOut(ctp);
                        }
                    }
                    // Hide docked pane while floating window is open
                    if (_floatWindow != null && !_floatWindow.IsDisposed)
                    {
                        try { _pane.Visible = false; } catch { }
                        return;
                    }
                    if (show) _pane.Visible = true;
                    // Do NOT Reload here on every ribbon click — SetView/OpenSettings own refresh.
                    // Reload only when pane was just shown empty.
                    if (_control != null && _control.IsHandleCreated)
                    {
                        /* keep */;
                    }
                    return;
                }
                Log("CTPFactory null — fallback form", null);
            }
            catch (Exception ex)
            {
                Log("EnsurePane CTP FAIL", ex);
            }
            ShowFloatWindow();
        }

        void WirePopOut(MatrixPaneControl pane)
        {
            if (pane == null) return;
            pane.PopOutRequested -= OnPanePopOutRequested;
            pane.PopOutRequested += OnPanePopOutRequested;
        }

        void OnPanePopOutRequested()
        {
            ShowFloatWindow();
        }

        /// <summary>
        /// True top-level window — can sit on a second monitor and stay usable while switching apps.
        /// (Outlook CTP «Move» only undocks inside Outlook chrome.)
        /// </summary>
        void ShowFloatWindow()
        {
            try
            {
                if (_floatWindow != null && !_floatWindow.IsDisposed)
                {
                    _floatWindow.Visible = true;
                    _floatWindow.WindowState = FormWindowState.Normal;
                    _floatWindow.Activate();
                    if (_floatControl != null) _floatControl.Reload();
                    return;
                }

                if (_svc == null && _app != null)
                    _svc = new OutlookTaskService(_app);
                WireStoreWatchHooks();

                try { if (_pane != null) _pane.Visible = false; } catch { }

                _floatWindow = new Form
                {
                    Text = I18n.AppName + " — " + I18n.PopOutWindow,
                    Width = 1100,
                    Height = 800,
                    StartPosition = FormStartPosition.Manual,
                    MinimizeBox = true,
                    MaximizeBox = true,
                    ShowInTaskbar = true,
                    FormBorderStyle = FormBorderStyle.Sizable
                };
                AppIcon.Apply(_floatWindow);
                PlaceOnBestScreen(_floatWindow);

                _floatControl = new MatrixPaneControl();
                _floatControl.Dock = DockStyle.Fill;
                _floatControl.Attach(_svc);
                WirePopOut(_floatControl);
                _floatControl.SetFloatingMode(true);
                _floatWindow.Controls.Add(_floatControl);

                _floatWindow.FormClosed += (s, e) =>
                {
                    AddinLog.Always("FloatWindow closed");
                    _floatControl = null;
                    _floatWindow = null;
                    try
                    {
                        if (_pane != null)
                        {
                            _control = ResolvePaneControl(_pane.ContentControl);
                            if (_control != null)
                            {
                                _control.Attach(_svc);
                                WirePopOut(_control);
                                _control.SetFloatingMode(false);
                            }
                            _pane.Visible = true;
                            // Attach() already Reloads
                        }
                    }
                    catch (Exception ex) { Log("FloatWindow restore CTP", ex); }
                };

                _control = _floatControl;
                _floatWindow.Show();
                // Attach() already Reloads — skip second pass
                AddinLog.Always("FloatWindow shown");
            }
            catch (Exception ex)
            {
                Log("ShowFloatWindow FAIL", ex);
            }
        }

        static void PlaceOnBestScreen(Form form)
        {
            try
            {
                Screen target = null;
                foreach (Screen s in Screen.AllScreens)
                {
                    if (!s.Primary) { target = s; break; }
                }
                if (target == null) target = Screen.PrimaryScreen;
                Rectangle wa = target.WorkingArea;
                int w = Math.Min(form.Width, Math.Max(640, wa.Width - 80));
                int h = Math.Min(form.Height, Math.Max(480, wa.Height - 80));
                form.Size = new Size(w, h);
                form.Location = new Point(wa.Left + (wa.Width - w) / 2, wa.Top + (wa.Height - h) / 2);
            }
            catch
            {
                form.StartPosition = FormStartPosition.CenterScreen;
            }
        }

        static MatrixPaneControl ResolvePaneControl(object content)
        {
            var direct = content as MatrixPaneControl;
            if (direct != null) return direct;
            var ctrl = content as Control;
            if (ctrl == null) return null;
            if (ctrl is MatrixPaneControl) return (MatrixPaneControl)ctrl;
            foreach (Control child in ctrl.Controls)
            {
                var found = ResolvePaneControl(child);
                if (found != null) return found;
            }
            return null;
        }

        static string DefaultRibbonXml()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_Load\">" +
                "<ribbon><tabs><tab id=\"tabTaskCracker\" label=\"TASKCRACKER\">" +
                "<group id=\"grpOpen\" label=\"Pane\">" +
                "<button id=\"btnOpen\" label=\"TaskCracker\" size=\"large\" onAction=\"OnOpenPane\" imageMso=\"NewTask\"/>" +
                "<button id=\"btnPopOut\" label=\"In a separate window\" size=\"large\" onAction=\"OnPopOut\" imageMso=\"WindowNew\"/>" +
                "</group><group id=\"grpDates\" label=\"By due date\">" +
                "<button id=\"btnViewTc\" label=\"Matrix\" onAction=\"OnViewTaskCracker\" imageMso=\"TableExcelSpreadsheetInsert\"/>" +
                "<button id=\"btnViewToday\" label=\"Today\" onAction=\"OnViewToday\" imageMso=\"CalendarToolToday\"/>" +
                "<button id=\"btnViewWorkWeek\" label=\"Work Week\" onAction=\"OnViewWorkWeek\" imageMso=\"MeetingsToolWorkWeek\"/>" +
                "<button id=\"btnViewWeek\" label=\"Week\" onAction=\"OnViewWeek\" imageMso=\"MeetingsToolViewByWeek\"/>" +
                "</group><group id=\"grpBoards\" label=\"Boards\">" +
                "<button id=\"btnViewStatus\" label=\"Kanban\" onAction=\"OnViewStatus\" imageMso=\"ColumnInsert\"/>" +
                "<button id=\"btnViewEisenhower\" label=\"Eisenhower\" onAction=\"OnViewEisenhower\" imageMso=\"TableDesign\"/>" +
                "</group><group id=\"grpMail\" label=\"Mail\">" +
                "<button id=\"btnMailToMatrix\" label=\"To matrix\" size=\"large\" onAction=\"OnMailToMatrix\" imageMso=\"FlagMessage\"/>" +
                "</group><group id=\"grpTools\" label=\"Tools\">" +
                "<button id=\"btnRefresh\" label=\"Refresh\" size=\"large\" onAction=\"OnRefresh\" imageMso=\"Refresh\"/>" +
                "<button id=\"btnSettings\" label=\"Settings\" size=\"large\" onAction=\"OnSettings\" imageMso=\"PropertySheet\"/>" +
                "<button id=\"btnUpdate\" getLabel=\"GetUpdateLabel\" getVisible=\"GetUpdateVisible\" size=\"large\" onAction=\"OnUpdate\" imageMso=\"UpgradeDocument\"/>" +
                "</group></tab></tabs></ribbon></customUI>";
        }
    }
}
