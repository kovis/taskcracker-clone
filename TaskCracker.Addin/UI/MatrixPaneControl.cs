using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    [ComVisible(true)]
    [Guid("B8D4F02A-1C5E-4A9B-8F3D-7E6C5B4A3921")]
    [ProgId("TaskCrackerClone.MatrixPane")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class MatrixPaneControl : UserControl
    {
        /// <summary>Last attached pane — ribbon callbacks use this if CTP ContentControl cast fails.</summary>
        public static MatrixPaneControl Active { get; private set; }

        OutlookTaskService _svc;
        readonly FilterPanel _filterPanel;
        readonly MatrixGrid _grid;
        readonly Button _btnPrev;
        readonly Button _btnNext;
        readonly Button _btnThisWeek;
        readonly Label _rangeLabel;
        readonly Panel _dateSwitcher;
        readonly TextBox _search;
        readonly Button _btnFunnel;
        readonly Button _btnPopOut;
        readonly FlowLayoutPanel _viewBar;
        readonly Button _btnViewTc;
        readonly Button _btnViewToday;
        readonly Button _btnViewWork;
        readonly Button _btnViewWeek;
        readonly Button _btnViewStatus;
        readonly Button _btnViewEisenhower;
        readonly Panel _chrome;
        readonly Panel _footer;
        readonly Label _statusLabel;
        readonly List<TaskItem> _all = new List<TaskItem>();
        ViewType _view = ViewType.TaskCracker;
        int _weekOffset;
        bool _filtersVisible;
        bool _attachedSettings;
        bool _floatingMode;

        /// <summary>Request open matrix in a top-level window (second monitor).</summary>
        public event Action PopOutRequested;

        public MatrixPaneControl()
        {
            UiDpi.DisableAutoScale(this);
            Dock = DockStyle.Fill;
            BackColor = MatrixColors.PaneBack;
            Font = new Font("Segoe UI", 9f);

            _chrome = new Panel
            {
                Dock = DockStyle.Top,
                Height = 32,
                BackColor = MatrixColors.ChromeBack,
                Padding = new Padding(4, 3, 6, 3)
            };

            _btnFunnel = new Button
            {
                Width = 26,
                Height = 24,
                FlatStyle = FlatStyle.Flat,
                Location = new Point(4, 4),
                Cursor = Cursors.Hand,
                BackColor = MatrixColors.FunnelIdle,
                ImageAlign = ContentAlignment.MiddleCenter
            };
            _btnFunnel.FlatAppearance.BorderColor = MatrixColors.ButtonBorder;
            _btnFunnel.FlatAppearance.BorderSize = 1;
            try
            {
                Image funnel = LoadFunnelImage();
                if (funnel != null) _btnFunnel.Image = funnel;
                else _btnFunnel.Text = "▽";
            }
            catch { _btnFunnel.Text = "▽"; }
            _btnFunnel.Click += (s, e) => ToggleFilters();

            _btnPopOut = new Button
            {
                Width = 26,
                Height = 24,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                BackColor = MatrixColors.FunnelIdle,
                ImageAlign = ContentAlignment.MiddleCenter,
                Text = "",
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                AccessibleName = I18n.PopOutWindow
            };
            _btnPopOut.FlatAppearance.BorderColor = MatrixColors.ButtonBorder;
            _btnPopOut.FlatAppearance.BorderSize = 1;
            try { _btnPopOut.Image = CreatePopOutIcon(16); }
            catch { _btnPopOut.Text = "⧉"; }
            try
            {
                var tip = new ToolTip { ShowAlways = true };
                tip.SetToolTip(_btnPopOut, I18n.PopOutTip);
            }
            catch { }
            _btnPopOut.Click += (s, e) =>
            {
                if (PopOutRequested != null) PopOutRequested();
            };

            _dateSwitcher = new Panel
            {
                Width = 300,
                Height = 26,
                Location = new Point(34, 3),
                Visible = false,
                BackColor = Color.Transparent
            };

            _btnPrev = MkNav("◀");
            _btnPrev.Location = new Point(0, 1);
            _btnPrev.Click += (s, e) => { _weekOffset--; ApplyFilter(); };

            _btnNext = MkNav("▶");
            _btnNext.Location = new Point(26, 1);
            _btnNext.Click += (s, e) => { _weekOffset++; ApplyFilter(); };

            // Compact jump-home for week views — short label + tooltip
            _btnThisWeek = MkNav(I18n.GoCurrentWeek);
            _btnThisWeek.Location = new Point(52, 1);
            _btnThisWeek.AutoSize = true;
            _btnThisWeek.MinimumSize = new Size(44, 22);
            _btnThisWeek.Padding = new Padding(4, 0, 4, 0);
            _btnThisWeek.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
            _btnThisWeek.AccessibleName = I18n.GoCurrentWeekTip;
            try
            {
                var tip = new ToolTip { ShowAlways = true };
                tip.SetToolTip(_btnThisWeek, I18n.GoCurrentWeekTip);
            }
            catch { }
            _btnThisWeek.Click += (s, e) =>
            {
                if (_weekOffset == 0) return;
                _weekOffset = 0;
                ApplyFilter();
            };

            _rangeLabel = new Label
            {
                AutoSize = true,
                Location = new Point(110, 5),
                Font = new Font("Segoe UI", 9f),
                ForeColor = MatrixColors.Text
            };

            _dateSwitcher.Controls.Add(_btnPrev);
            _dateSwitcher.Controls.Add(_btnNext);
            _dateSwitcher.Controls.Add(_btnThisWeek);
            _dateSwitcher.Controls.Add(_rangeLabel);

            _search = new TextBox
            {
                Width = 200,
                Height = 22,
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                BorderStyle = BorderStyle.FixedSingle
            };
            try { TextBoxPlaceholder.SetPlaceholder(_search, I18n.Search); } catch { }
            try
            {
                var searchTip = new ToolTip { ShowAlways = true };
                searchTip.SetToolTip(_search, I18n.SearchTip);
            }
            catch { }
            _search.TextChanged += (s, e) =>
            {
                _filterPanel.State.Search = _search.Text ?? "";
                ApplyFilter();
            };
            _search.KeyDown += Search_KeyDown;

            // Placement toggled by AppSettings.ViewSwitcherInFooter (default: footer)
            _viewBar = new FlowLayoutPanel
            {
                AutoSize = true,
                WrapContents = false,
                Height = 26,
                Padding = new Padding(4, 2, 4, 2),
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };
            _btnViewTc = MkViewBtn(I18n.ViewTaskCracker, ViewType.TaskCracker);
            _btnViewToday = MkViewBtn(I18n.ViewToday, ViewType.Today);
            _btnViewWork = MkViewBtn(I18n.ViewWorkWeek, ViewType.WorkWeek);
            _btnViewWeek = MkViewBtn(I18n.ViewWeek, ViewType.Week);
            _btnViewStatus = MkViewBtn(I18n.ViewStatus, ViewType.Status);
            _btnViewEisenhower = MkViewBtn(I18n.ViewEisenhower, ViewType.Eisenhower);
            _viewBar.Controls.Add(_btnViewTc);
            _viewBar.Controls.Add(_btnViewToday);
            _viewBar.Controls.Add(_btnViewWork);
            _viewBar.Controls.Add(_btnViewWeek);
            _viewBar.Controls.Add(_btnViewStatus);
            _viewBar.Controls.Add(_btnViewEisenhower);

            _chrome.Controls.Add(_btnFunnel);
            _chrome.Controls.Add(_dateSwitcher);
            _chrome.Controls.Add(_search);
            _chrome.Controls.Add(_btnPopOut);
            _chrome.Resize += (s, e) => LayoutChrome();

            // Docked left panel — FilterForm popup dies in Outlook CTP (no WinForms Form parent / deactivate)
            _filtersVisible = false;
            _filterPanel = new FilterPanel
            {
                Dock = DockStyle.Left,
                Width = 230,
                Visible = false
            };
            _filterPanel.Changed += () =>
            {
                // Meetings / completed are not in _all unless filter was on at last Reload.
                // Sticky flags stop empty-calendar / empty-lookback from re-queuing Reload forever.
                bool needMeetings = _filterPanel.State.Meetings && !_meetingsLoadAttempted &&
                    !_all.Exists(t => t.Kind == ItemKind.Meeting);
                bool needCompleted = _filterPanel.State.Completed && !_completedLoadAttempted &&
                    !_all.Exists(t => t.Complete || t.State == TaskState.Completed);
                if (!_filterPanel.State.Meetings) _meetingsLoadAttempted = false;
                if (!_filterPanel.State.Completed) _completedLoadAttempted = false;
                if (needMeetings || needCompleted) Reload();
                else ApplyFilter();
            };

            _grid = new MatrixGrid { Dock = DockStyle.Fill };
            _grid.CanAcceptOutlookMail = () => _svc != null && _svc.HasSelectedMail();
            _grid.OutlookMailDropped += (imp, col) => AcceptOutlookMailDrop(imp, col);
            _grid.NeedBodyPreview += task =>
            {
                try { if (_svc != null) _svc.EnsureBodyPreview(task); }
                catch (Exception ex) { AddinLog.Error("NeedBodyPreview", ex); }
            };
            _grid.TaskMoved += (task, imp, col) =>
            {
                try
                {
                    if (_svc == null || task == null || col == null) return false;
                    if (col.IsStatusColumn)
                    {
                        if (!_svc.SetState(task, col.Status)) return false;
                        if (col.Status == TaskState.Waiting && AppSettings.Inst.EnableWaitingFollowUp
                            && (!task.AskAfter.HasValue || task.AskAfter.Value.Date < DateTime.Today))
                            _svc.SetAskAfter(task, DateTime.Today.AddDays(3));
                        // Importance Move may fail after status saved — still treat as success so UI Reloads
                        if (task.Importance != imp)
                            _svc.Move(task, imp, task.DueDate);
                        return true;
                    }
                    if (col.IsEisenhowerColumn)
                    {
                        // Column = A–D + due; row = importance as the user dropped it (no forced High/Low)
                        _svc.EnsureEisenhowerCategories();
                        char letter = MatrixModel.LetterForEisenhowerPeriod(col.Period);
                        string cat = MatrixModel.FindAbcdCategoryName(_svc.ListCategories(), letter);
                        if (!string.IsNullOrEmpty(cat))
                        {
                            string next = ReplaceAbcdInCategories(task.Categories, cat);
                            _svc.SetCategories(task, next);
                        }
                        DateTime? due = MatrixModel.DueForColumn(col, DateTime.Now);
                        return _svc.Move(task, imp, due);
                    }
                    return _svc.Move(task, imp, MatrixModel.DueForColumn(col, DateTime.Now));
                }
                catch (Exception ex) { Warn(ex); return false; }
            };
            _grid.TaskReordered += ordered =>
            {
                try
                {
                    if (_svc == null || ordered == null) return;
                    _svc.ApplySortOrder(ordered);
                    Reload();
                }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskSetState += (task, state) =>
            {
                try
                {
                    if (!_svc.SetState(task, state)) return;
                    if (state == TaskState.Waiting && AppSettings.Inst.EnableWaitingFollowUp
                        && (!task.AskAfter.HasValue || task.AskAfter.Value.Date < DateTime.Today))
                    {
                        // Default follow-up: +3 days when entering Waiting
                        _svc.SetAskAfter(task, DateTime.Today.AddDays(3));
                    }
                    Reload();
                }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskToggleMit += (task, on) =>
            {
                try
                {
                    if (on)
                    {
                        int n = 0;
                        foreach (var t in _all) if (t.IsMit) n++;
                        if (!task.IsMit && n >= AppSettings.MitMaxCount)
                        {
                            MessageBox.Show(this, I18n.MitFull, "TaskCracker",
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                    }
                    _svc.SetMit(task, on);
                    Reload();
                }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskSetAskAfter += (task, date) =>
            {
                try
                {
                    if (AppSettings.Inst.EnableWaitingFollowUp
                        && MatrixModel.EffectiveState(task) != TaskState.Waiting
                        && date.HasValue
                        && !_svc.SetState(task, TaskState.Waiting))
                        return;
                    _svc.SetAskAfter(task, date);
                    Reload();
                }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskSnooze += (task, due) =>
            {
                try { _svc.Snooze(task, due); Reload(); } catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskComplete += task => { try { _svc.Complete(task); Reload(); } catch (Exception ex) { Warn(ex); } };
            _grid.TaskDelete += task =>
            {
                if (MessageBox.Show(this, I18n.ConfirmDelete, "TaskCracker",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                try { _svc.Delete(task); Reload(); } catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskOpen += task => { try { _svc.Open(task); } catch (Exception ex) { Warn(ex); } };
            _grid.TaskRename += (task, name) =>
            {
                try
                {
                    if (_svc.Rename(task, name)) Reload();
                }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskCreate += (imp, col, subject) =>
            {
                try { CreateInColumn(imp, col); }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskSetCategory += (task, cats) =>
            {
                try { _svc.SetCategories(task, cats); Reload(); } catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskCreateAbove += (imp, col, subject) =>
            {
                try { CreateInColumn(imp, col); }
                catch (Exception ex) { Warn(ex); }
            };
            _grid.TaskMoveToPeriod += (task, period) =>
            {
                try
                {
                    DateTime? due = DueForQuickMove(period);
                    if (_svc.Move(task, task.Importance, due)) Reload();
                }
                catch (Exception ex) { Warn(ex); }
            };

            _footer = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 30, // scaled in ApplyDpiChrome after handle create
                BackColor = MatrixColors.ChromeBack,
                Padding = new Padding(2, 2, 6, 2)
            };
            _statusLabel = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                Text = I18n.Ready,
                Font = new Font("Segoe UI", 8.25f),
                ForeColor = MatrixColors.StatusText,
                Padding = new Padding(8, 0, 4, 0)
            };
            _footer.Controls.Add(_statusLabel);

            // Z-order: Fill first, then Left, then Top, then Bottom
            Controls.Add(_grid);
            Controls.Add(_filterPanel);
            Controls.Add(_chrome);
            Controls.Add(_footer);
            ApplyViewSwitcherPlacement();
            ApplyTheme();
            HandleCreated += (s, e) => ApplyDpiChrome();
        }

        protected override void WndProc(ref Message m)
        {
            if (UiDpi.IsDpiChanged(ref m))
                ApplyDpiChrome();
            base.WndProc(ref m);
        }

        /// <summary>Ctrl+E focuses search, matching the placeholder the pane already shows.</summary>
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.E))
            {
                FocusSearch();
                return true;
            }
            if (keyData == Keys.Escape && SearchIsActive())
            {
                ClearSearchAndReturnToGrid();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        void Search_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                ClearSearchAndReturnToGrid();
            }
        }

        bool SearchIsActive()
        {
            if (_search == null) return false;
            if (_search.Focused) return true;
            return !string.IsNullOrEmpty(_search.Text);
        }

        /// <summary>Focus the matrix search box and select any existing query.</summary>
        public void FocusSearch()
        {
            if (_search == null || !_search.IsHandleCreated) return;
            try
            {
                _search.Focus();
                _search.SelectAll();
            }
            catch { }
        }

        public void ClearSearchAndReturnToGrid()
        {
            if (_search != null && _search.TextLength > 0)
                _search.Clear();
            try { if (_grid != null) _grid.Focus(); }
            catch { }
        }

        public bool SearchHasFocus
        {
            get { return _search != null && _search.Focused; }
        }

        public string SearchBoxText
        {
            get { return _search == null ? "" : (_search.Text ?? ""); }
            set
            {
                if (_search == null) return;
                _search.Text = value ?? "";
            }
        }

        /// <summary>Smoke helper: run the same Ctrl+E path the pane uses at runtime.</summary>
        public bool TestHandleSearchShortcut()
        {
            Message msg = new Message();
            return ProcessCmdKey(ref msg, Keys.Control | Keys.E);
        }

        /// <summary>Smoke helper: run the same Escape path the pane uses at runtime.</summary>
        public bool TestHandleSearchEscape()
        {
            Message msg = new Message();
            return ProcessCmdKey(ref msg, Keys.Escape);
        }

        /// <summary>Scale chrome/footer/filter widths for 125%/150%/200% displays.</summary>
        void ApplyDpiChrome()
        {
            try
            {
                float s = UiDpi.ScaleOf(this);
                if (s < 1.01f) return;
                _chrome.Height = (int)Math.Round(32 * s);
                _footer.Height = (int)Math.Round(30 * s);
                _btnFunnel.Width = (int)Math.Round(26 * s);
                _btnFunnel.Height = (int)Math.Round(24 * s);
                _btnPopOut.Width = (int)Math.Round(26 * s);
                _btnPopOut.Height = (int)Math.Round(24 * s);
                _search.Height = (int)Math.Round(22 * s);
                if (_filterPanel != null)
                {
                    _filterPanel.Width = (int)Math.Round(230 * s);
                    _filterPanel.ApplyDpi();
                }
                LayoutChrome();
                PerformLayout();
            }
            catch { }
        }

        public void ApplyTheme()
        {
            BackColor = MatrixColors.PaneBack;
            _chrome.BackColor = MatrixColors.ChromeBack;
            _footer.BackColor = MatrixColors.ChromeBack;
            _statusLabel.ForeColor = MatrixColors.StatusText;
            _rangeLabel.ForeColor = MatrixColors.Text;
            _btnPrev.ForeColor = MatrixColors.StatusText;
            _btnNext.ForeColor = MatrixColors.StatusText;
            RefreshThisWeekButton();
            _search.BackColor = MatrixColors.SearchBack;
            _search.ForeColor = MatrixColors.Text;
            _btnFunnel.BackColor = _filtersVisible ? MatrixColors.FunnelActive : MatrixColors.FunnelIdle;
            _btnFunnel.FlatAppearance.BorderColor = MatrixColors.ButtonBorder;
            _btnPopOut.BackColor = MatrixColors.FunnelIdle;
            _btnPopOut.FlatAppearance.BorderColor = MatrixColors.ButtonBorder;
            _btnPopOut.ForeColor = MatrixColors.Text;
            try
            {
                Image old = _btnPopOut.Image;
                _btnPopOut.Image = CreatePopOutIcon(16);
                if (old != null) old.Dispose();
            }
            catch { }
            StyleViewBtnHover(_btnViewTc);
            StyleViewBtnHover(_btnViewToday);
            StyleViewBtnHover(_btnViewWork);
            StyleViewBtnHover(_btnViewWeek);
            StyleViewBtnHover(_btnViewStatus);
            StyleViewBtnHover(_btnViewEisenhower);
            RefreshViewButtons();
            _filterPanel.ApplyTheme();
            _grid.ApplyTheme();
        }

        static void StyleViewBtnHover(Button b)
        {
            if (b == null) return;
            b.FlatAppearance.MouseOverBackColor = MatrixColors.ViewBtnHover;
            b.FlatAppearance.MouseDownBackColor = MatrixColors.ViewBtnDown;
        }

        void ApplyViewSwitcherPlacement()
        {
            bool footer = AppSettings.Inst.ViewSwitcherInFooter;
            if (_viewBar.Parent != null)
                _viewBar.Parent.Controls.Remove(_viewBar);

            if (footer)
            {
                _viewBar.Dock = DockStyle.Left;
                _viewBar.Anchor = AnchorStyles.Top | AnchorStyles.Left;
                _viewBar.Location = new Point(0, 0);
                // Fill status first, then Left view bar
                if (!_footer.Controls.Contains(_statusLabel))
                    _footer.Controls.Add(_statusLabel);
                _footer.Controls.Add(_viewBar);
                _viewBar.BringToFront();
            }
            else
            {
                _viewBar.Dock = DockStyle.None;
                _viewBar.Anchor = AnchorStyles.Top | AnchorStyles.Left;
                _viewBar.Location = new Point(34, 3);
                _chrome.Controls.Add(_viewBar);
                _viewBar.BringToFront();
            }
            LayoutChrome();
        }

        void LayoutChrome()
        {
            _btnPopOut.Visible = !_floatingMode;
            int right = 8;
            if (_btnPopOut.Visible)
            {
                _btnPopOut.Left = Math.Max(120, _chrome.Width - _btnPopOut.Width - right);
                _btnPopOut.Top = 4;
                right = _chrome.Width - _btnPopOut.Left + 6;
            }
            _search.Width = 180;
            _search.Left = Math.Max(200, _chrome.Width - _search.Width - right);
            _search.Top = 5;
            bool week = MatrixModel.DateSwitcherVisible(_view);
            _dateSwitcher.Visible = week;
            _dateSwitcher.Left = 34;
            bool footer = AppSettings.Inst.ViewSwitcherInFooter;
            if (!footer)
            {
                _viewBar.Visible = true;
                _viewBar.Left = week ? 34 + _dateSwitcher.Width + 8 : 34;
                _viewBar.Top = 3;
                _viewBar.BringToFront();
            }
            if (week) _dateSwitcher.BringToFront();
            _btnFunnel.BringToFront();
            _search.BringToFront();
            if (_btnPopOut.Visible) _btnPopOut.BringToFront();
        }

        public void SetFloatingMode(bool floating)
        {
            _floatingMode = floating;
            if (_btnPopOut != null) _btnPopOut.Visible = !floating;
            LayoutChrome();
        }

        /// <summary>Compact "open in new window" — window frame + arrow out top-right.</summary>
        static Image CreatePopOutIcon(int size)
        {
            var bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                Color ink = MatrixColors.StatusText;
                using (var pen = new Pen(ink, 1f))
                using (var brush = new SolidBrush(ink))
                {
                    // Window body (leave corner open for arrow)
                    g.DrawLine(pen, 2, 4, 2, 13);   // left
                    g.DrawLine(pen, 2, 13, 12, 13);  // bottom
                    g.DrawLine(pen, 12, 13, 12, 8);  // right (partial)
                    g.DrawLine(pen, 2, 4, 7, 4);     // top (partial)
                    g.FillRectangle(brush, 2, 4, 6, 2); // title bar stub
                    // Arrow out (↗)
                    g.DrawLine(pen, 8, 9, 13, 4);
                    g.DrawLine(pen, 9, 4, 13, 4);
                    g.DrawLine(pen, 13, 4, 13, 8);
                }
            }
            return bmp;
        }

        static Image LoadFunnelImage()
        {
            string[] candidates =
            {
                Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "", "filter.png"),
                Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "", "bitmaps", "filter.png"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TaskCrackerClone", "filter.png"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TaskCrackerClone", "bitmaps", "filter.png"),
                @"H:\Dev\TaskCracker for Outlook\_extract\ui-dump\bitmaps\filter.png"
            };
            foreach (string p in candidates)
            {
                try
                {
                    if (File.Exists(p))
                        return Image.FromFile(p);
                }
                catch { }
            }
            var bmp = new Bitmap(16, 16);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                using (Pen pen = new Pen(Color.FromArgb(90, 90, 90), 1.4f))
                {
                    g.DrawLine(pen, 2, 3, 13, 3);
                    g.DrawLine(pen, 2, 3, 7, 9);
                    g.DrawLine(pen, 13, 3, 8, 9);
                    g.DrawLine(pen, 7, 9, 7, 13);
                    g.DrawLine(pen, 8, 9, 8, 11);
                }
            }
            return bmp;
        }

        static Button MkNav(string text)
        {
            var b = new Button
            {
                Text = text,
                Width = 24,
                Height = 22,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                ForeColor = Color.FromArgb(90, 90, 90)
            };
            b.FlatAppearance.BorderSize = 0;
            return b;
        }

        Button MkViewBtn(string text, ViewType view)
        {
            var b = new Button
            {
                Text = text,
                AutoSize = true,
                Height = 22,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 4, 0),
                Padding = new Padding(6, 0, 6, 0),
                Cursor = Cursors.Hand,
                Tag = view,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular),
                // Outlook CTP theme forces white button text — override explicitly
                ForeColor = MatrixColors.Text,
                BackColor = MatrixColors.ViewBtnOff,
                UseVisualStyleBackColor = false
            };
            b.FlatAppearance.BorderColor = MatrixColors.ViewBtnBorderOff;
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.MouseOverBackColor = MatrixColors.ViewBtnHover;
            b.FlatAppearance.MouseDownBackColor = MatrixColors.ViewBtnDown;
            b.Click += (s, e) => SetView(view);
            return b;
        }

        void RefreshViewButtons()
        {
            StyleViewBtn(_btnViewTc, _view == ViewType.TaskCracker);
            StyleViewBtn(_btnViewToday, _view == ViewType.Today);
            StyleViewBtn(_btnViewWork, _view == ViewType.WorkWeek);
            StyleViewBtn(_btnViewWeek, _view == ViewType.Week);
            StyleViewBtn(_btnViewStatus, _view == ViewType.Status);
            StyleViewBtn(_btnViewEisenhower, _view == ViewType.Eisenhower);
        }

        static string ReplaceAbcdInCategories(string current, string abcdCategory)
        {
            if (string.IsNullOrWhiteSpace(abcdCategory)) return current ?? "";
            var kept = new List<string>();
            foreach (string c in MatrixModel.SplitCategories(current))
            {
                char L = MatrixModel.AbcdLetter(c);
                if (L >= 'A' && L <= 'D') continue;
                kept.Add(c);
            }
            kept.Insert(0, abcdCategory.Trim());
            return string.Join(", ", kept.ToArray());
        }

        static readonly Font ViewBtnFont = new Font("Segoe UI", 8.25f, FontStyle.Regular);
        static readonly Font ViewBtnFontBold = new Font("Segoe UI", 8.25f, FontStyle.Bold);

        static void StyleViewBtn(Button b, bool on)
        {
            if (b == null) return;
            b.UseVisualStyleBackColor = false;
            b.ForeColor = MatrixColors.Text;
            b.BackColor = on ? MatrixColors.ViewBtnOn : MatrixColors.ViewBtnOff;
            b.FlatAppearance.BorderColor = on ? MatrixColors.ViewBtnBorderOn : MatrixColors.ViewBtnBorderOff;
            b.FlatAppearance.BorderSize = 1;
            b.Font = on ? ViewBtnFontBold : ViewBtnFont;
        }

        void Warn(Exception ex)
        {
            AddinLog.Error("UI", ex);
            MessageBox.Show(this, ex.Message, "TaskCracker", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        void ToggleFilters()
        {
            _filtersVisible = !_filtersVisible;
            _filterPanel.Visible = _filtersVisible;
            _btnFunnel.BackColor = _filtersVisible
                ? MatrixColors.FunnelActive
                : MatrixColors.FunnelIdle;
            // Force layout so grid shrinks/grows with sidebar
            PerformLayout();
            _grid.Invalidate();
            AddinLog.Info("FiltersVisible=" + _filtersVisible);
        }

        public void Attach(OutlookTaskService svc)
        {
            _svc = svc;
            Active = this;
            _view = AppSettings.Inst.ViewType;
            try
            {
                string preset = AppSettings.Inst.FilterPreset;
                if (!string.IsNullOrEmpty(preset) && !string.Equals(preset, "all", StringComparison.OrdinalIgnoreCase))
                    _filterPanel.ApplyPreset(preset, false);
            }
            catch { }
            if (!_attachedSettings)
            {
                _attachedSettings = true;
                AppSettings.Inst.Changed += () =>
                {
                    Action apply = () =>
                    {
                        ApplyTheme();
                        ApplyViewSwitcherPlacement();
                        ApplyFilter();
                    };
                    if (IsHandleCreated) BeginInvoke(apply);
                    else apply();
                };
            }
            Reload();
        }

        void CreateInColumn(ImportanceLevel imp, MatrixColumn col)
        {
            // Native Outlook task form — pre-fill importance, due, status / Eisenhower category
            ImportanceLevel useImp = imp;
            DateTime? due = null;
            TaskState? state = null;
            if (col != null && col.IsStatusColumn)
                state = col.Status;
            else if (col != null && col.IsEisenhowerColumn)
            {
                due = MatrixModel.DueForColumn(col, DateTime.Now);
                try { _svc.EnsureEisenhowerCategories(); } catch { }
            }
            else if (col != null)
                due = MatrixModel.DueForColumn(col, DateTime.Now);

            TaskItem created = _svc.CreateViaInspector(useImp, due, state);
            if (created != null && col != null && col.IsEisenhowerColumn)
            {
                try
                {
                    char letter = MatrixModel.LetterForEisenhowerPeriod(col.Period);
                    string cat = MatrixModel.FindAbcdCategoryName(_svc.ListCategories(), letter);
                    if (!string.IsNullOrEmpty(cat))
                        _svc.SetCategories(created, ReplaceAbcdInCategories(created.Categories, cat));
                }
                catch (Exception ex) { Warn(ex); }
            }
            Reload();
        }

        /// <summary>Ribbon / in-pane Вид → ColumnsManager*.</summary>
        public void SetView(ViewType view)
        {
            _view = view;
            if (!MatrixModel.DateSwitcherVisible(view))
                _weekOffset = 0;
            try
            {
                AppSettings.Inst.ViewType = view;
                AppSettings.Inst.Save(false); // no Changed → no re-entrant ApplyFilter
            }
            catch { }
            // Status board needs completed items in the last column
            if (MatrixModel.IsStatusBoard(view))
            {
                _filterPanel.EnsureCompletedVisible(true);
                Reload();
                RefreshViewButtons();
                return;
            }
            if (MatrixModel.IsEisenhowerBoard(view) && _svc != null)
            {
                try { _svc.EnsureEisenhowerCategories(); }
                catch (Exception ex) { Warn(ex); }
            }
            RefreshViewButtons();
            ApplyFilter();
        }

        /// <summary>Ribbon: flag selected mail into the matrix.</summary>
        public int AddSelectedMailToMatrix()
        {
            if (_svc == null) return 0;
            int n = _svc.AddSelectedMailToMatrix();
            AfterMailAddedToMatrix(n);
            return n;
        }

        /// <summary>Drag from Outlook explorer onto a matrix cell.</summary>
        int AcceptOutlookMailDrop(ImportanceLevel rowImp, MatrixColumn col)
        {
            if (_svc == null || col == null) return 0;
            ImportanceLevel imp = rowImp;
            DateTime? due = null;
            char letter = '\0';
            TaskState? state = null;

            if (col.IsStatusColumn)
            {
                state = col.Status;
                due = MatrixModel.StartOfDay(DateTime.Now);
            }
            else if (col.IsEisenhowerColumn)
            {
                try { _svc.EnsureEisenhowerCategories(); } catch { }
                due = MatrixModel.DueForColumn(col, DateTime.Now);
                letter = MatrixModel.LetterForEisenhowerPeriod(col.Period);
            }
            else
            {
                due = MatrixModel.DueForColumn(col, DateTime.Now);
            }

            int n = _svc.AddSelectedMailToMatrix(imp, due, letter, state);
            AfterMailAddedToMatrix(n);
            return n;
        }

        void AfterMailAddedToMatrix(int n)
        {
            if (n <= 0) return;
            // Ensure mail objects filter is on so new flags are visible
            if (!_filterPanel.State.Mail)
            {
                try { _filterPanel.ApplyPreset("mail", false); }
                catch { }
                _filterPanel.State.Mail = true;
            }
            Reload();
        }

        public void OpenSettings()
        {
            using (var dlg = new SettingsForm(AppSettings.Inst))
            {
                if (dlg.ShowDialog(FindForm()) == DialogResult.OK)
                {
                    AddinLog.Always("Settings OK EnableLog=" + AppSettings.Inst.EnableLog +
                        " lookback=" + AppSettings.Inst.CompletedLookbackDays +
                        " flagIcon=" + AppSettings.Inst.ShowTaskFlagIcon +
                        " cats=" + AppSettings.Inst.ShowCategories);
                    // Lookback / display options need a full reload from Outlook
                    Reload();
                }
            }
        }

        bool _reloadRunning;
        bool _reloadQueued;
        /// <summary>Sticky: after a full load with Meetings/Completed on, do not re-Reload just because _all has zero matches.</summary>
        bool _meetingsLoadAttempted;
        bool _completedLoadAttempted;

        public void Reload()
        {
            if (_svc == null) return;
            // Coalesce overlapping Reloads (watch + local action) into one extra pass max
            if (_reloadRunning)
            {
                _reloadQueued = true;
                return;
            }
            _reloadRunning = true;
            if (_svc.SuspendWatch != null) _svc.SuspendWatch();
            try
            {
                do
                {
                    _reloadQueued = false;
                    ReloadCore();
                } while (_reloadQueued);
            }
            finally
            {
                if (_svc.ResumeWatch != null) _svc.ResumeWatch();
                _reloadRunning = false;
            }
        }

        void ReloadCore()
        {
            try
            {
                _statusLabel.Text = I18n.Loading;
                var sw = System.Diagnostics.Stopwatch.StartNew();
                _all.Clear();
                // Pass current filter so calendar meetings are not loaded unless user enabled them
                _all.AddRange(_svc.LoadOpenItems(_filterPanel.State));
                if (_filterPanel.State.Meetings) _meetingsLoadAttempted = true;
                if (_filterPanel.State.Completed) _completedLoadAttempted = true;
                var stores = _svc.ListMailStores();
                _filterPanel.SetMailStores(stores, raiseChanged: false);
                var cats = _svc.ListCategories();
                _filterPanel.SetCategories(cats, raiseChanged: false);
                sw.Stop();
                int nTask = 0, nMail = 0, nMeet = 0;
                foreach (var t in _all)
                {
                    if (t.Kind == ItemKind.Mail) nMail++;
                    else if (t.Kind == ItemKind.Meeting) nMeet++;
                    else nTask++;
                }
                AddinLog.Info(string.Format(
                    "Reload ms={0} total={1} task={2} mail={3} meet={4} cats={5} view={6} filter tasks={7} mail={8} meet={9}",
                    sw.ElapsedMilliseconds, _all.Count, nTask, nMail, nMeet,
                    cats != null ? cats.Count : 0, _view,
                    _filterPanel.State.Tasks, _filterPanel.State.Mail, _filterPanel.State.Meetings));
                ApplyFilter();
            }
            catch (Exception ex)
            {
                AddinLog.Error("Reload", ex);
                _statusLabel.Text = ex.Message;
            }
        }

        /// <summary>Exposed for automated tests / host diagnostics.</summary>
        public ViewType CurrentView { get { return _view; } }
        public bool FiltersVisible { get { return _filtersVisible; } }
        public int LoadedCount { get { return _all.Count; } }
        public int GridColumnCount { get { return _grid.ColumnCount; } }
        public void ShowFilters(bool show)
        {
            if (_filtersVisible == show) return;
            ToggleFilters();
        }
        public bool TestSimulateDrop(TaskItem task, ImportanceLevel imp, int colIndex)
        {
            bool ok = _grid.SimulateDrop(task, imp, colIndex);
            Reload();
            return ok;
        }
        public FilterState TestFilterState { get { return _filterPanel.State; } }

        void ApplyFilter()
        {
            if (_svc == null) return;
            var items = _all.Where(t => _filterPanel.State.Passes(t)).ToList();
            LayoutChrome();
            UpdateRangeLabel();
            RefreshViewButtons();
            _grid.SetData(_view, items, _filterPanel.State, _weekOffset);
            _statusLabel.Text = string.Format(I18n.StatusCount, items.Count) + " · " + ViewCaption(_view);
            var s = AppSettings.Inst;
            AddinLog.Info(string.Format(
                "ApplyFilter view={0} shown={1}/{2} cols={3} weekOff={4} flagIcon={5} cats={6} folder={7} progress={8}",
                _view, items.Count, _all.Count, _grid.ColumnCount, _weekOffset,
                s.ShowTaskFlagIcon, s.ShowCategories, s.ShowFolderName, s.ShowTaskProgress));
        }

        static string ViewCaption(ViewType v)
        {
            switch (v)
            {
                case ViewType.Today: return I18n.ViewToday;
                case ViewType.WorkWeek: return I18n.ViewWorkWeek;
                case ViewType.Week: return I18n.ViewWeek;
                case ViewType.Status: return I18n.ViewStatus;
                case ViewType.Eisenhower: return I18n.ViewEisenhower;
                default: return I18n.ViewTaskCracker;
            }
        }

        void UpdateRangeLabel()
        {
            var locale = CultureInfo.CurrentCulture;
            if (_view == ViewType.Today)
            {
                _rangeLabel.Text = DateTime.Today.ToString("dd.MM.yyyy", locale);
                RefreshThisWeekButton();
                return;
            }
            if (_view == ViewType.WorkWeek || _view == ViewType.Week)
            {
                var w = MatrixModel.GetWeek(DateTime.Now, _weekOffset);
                DateTime end = _view == ViewType.WorkWeek ? w.LastWorkDay : w.LastWeekDay;
                _rangeLabel.Text = w.FirstWeekDay.ToString("dd.MM.yyyy", locale) + " – " +
                                   end.ToString("d MMMM yyyy", locale);
                RefreshThisWeekButton();
                return;
            }
            _rangeLabel.Text = DateTime.Now.ToString("MMMM yyyy", locale);
            RefreshThisWeekButton();
        }

        void RefreshThisWeekButton()
        {
            if (_btnThisWeek == null) return;
            bool weekView = _view == ViewType.WorkWeek || _view == ViewType.Week;
            bool away = _weekOffset != 0;
            _btnThisWeek.Visible = weekView;
            _btnThisWeek.Enabled = weekView && away;
            // Active (accent) when you can jump home; muted when already here
            _btnThisWeek.ForeColor = away
                ? MatrixColors.SelectionBorder
                : MatrixColors.StatusText;
            if (weekView)
            {
                _rangeLabel.Left = _btnThisWeek.Right + 6;
                int need = _rangeLabel.Right + 8;
                if (_dateSwitcher.Width < need)
                    _dateSwitcher.Width = Math.Max(300, need);
            }
        }

        static DateTime? DueForQuickMove(PeriodType period)
        {
            var w = MatrixModel.GetWeek(DateTime.Now, 0);
            switch (period)
            {
                case PeriodType.Today: return w.Today;
                case PeriodType.Tomorrow: return w.Tomorrow;
                case PeriodType.ThisWeek: return w.LastWorkDay;
                case PeriodType.NextWeek: return w.LastWorkingDayNextWeek;
                case PeriodType.ExactDate:
                    return w.LastWorkDay;
                default: return w.Today;
            }
        }
    }

    internal static class TextBoxPlaceholder
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        public static void SetPlaceholder(TextBox tb, string text)
        {
            const int EM_SETCUEBANNER = 0x1501;
            SendMessage(tb.Handle, EM_SETCUEBANNER, (IntPtr)1, text ?? "");
        }
    }
}
