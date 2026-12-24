using System;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    /// <summary>Clone of ADXTaskCracker.SettingsForm — Appearance / Performance / Advanced / About.</summary>
    public sealed class SettingsForm : Form
    {
        const string PublisherUrl = "https://kovis.app/";
        const string SupportEmail = "hello@kovis.app";
        const string GitHubUrl = "https://github.com/kovis/taskcracker-clone";
        const string DonateUrl = "https://pay.cloudtips.ru/p/93c9f42e";

        readonly AppSettings _s;
        readonly Panel _nav;
        readonly Panel _panelAppearance;
        readonly Panel _panelPerf;
        readonly Panel _panelAdvanced;
        readonly Panel _panelAbout;
        readonly Button _navAppearance;
        readonly Button _navPerf;
        readonly Button _navAdvanced;
        readonly Button _navAbout;
        readonly FormScaler _dpi;

        CheckBox _showFlag, _showPercent, _showFolder, _showReminders, _showCats, _showRecur, _showAssignee, _showState;
        CheckBox _autoHide, _darkTheme, _hideNav, _viewInFooter, _limitItems, _enableLog, _showPst;
        ComboBox _lang;
        ComboBox _completedLookback;
        NumericUpDown _wipInProgress, _wipWaiting, _wipDoFirst;

        public SettingsForm(AppSettings settings)
        {
            _s = settings ?? AppSettings.Inst;
            Text = I18n.SettingsCaption;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(560, 520);
            Font = UiDpi.LogicalFont("Segoe UI", 9f);
            BackColor = Color.White;
            AppIcon.Apply(this);

            _nav = new Panel
            {
                Dock = DockStyle.Left,
                Width = 150,
                BackColor = Color.FromArgb(245, 245, 245),
                Padding = new Padding(0, 8, 0, 0)
            };
            _navAppearance = MkNav(I18n.SettingsAppearance, 0);
            _navPerf = MkNav(I18n.SettingsPerformance, 1);
            _navAdvanced = MkNav(I18n.SettingsAdvanced, 2);
            _navAbout = MkNav(I18n.SettingsAbout, 3);
            _nav.Controls.Add(_navAppearance);
            _nav.Controls.Add(_navPerf);
            _nav.Controls.Add(_navAdvanced);
            _nav.Controls.Add(_navAbout);

            var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 8, 12, 8) };
            _panelAppearance = BuildAppearance();
            _panelPerf = BuildPerf();
            _panelAdvanced = BuildAdvanced();
            _panelAbout = BuildAbout();
            _panelAppearance.Dock = DockStyle.Fill;
            _panelPerf.Dock = DockStyle.Fill;
            _panelAdvanced.Dock = DockStyle.Fill;
            _panelAbout.Dock = DockStyle.Fill;
            _panelPerf.Visible = false;
            _panelAdvanced.Visible = false;
            _panelAbout.Visible = false;
            body.Controls.Add(_panelAppearance);
            body.Controls.Add(_panelPerf);
            body.Controls.Add(_panelAdvanced);
            body.Controls.Add(_panelAbout);

            var bottom = new Panel { Dock = DockStyle.Bottom, Height = 48, Padding = new Padding(8) };
            var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Width = 88, Height = 28, Anchor = AnchorStyles.Right | AnchorStyles.Top };
            var cancel = new Button { Text = I18n.Cancel, DialogResult = DialogResult.Cancel, Width = 88, Height = 28, Anchor = AnchorStyles.Right | AnchorStyles.Top };
            bottom.Controls.Add(ok);
            bottom.Controls.Add(cancel);
            bottom.Resize += (s, e) =>
            {
                cancel.Left = bottom.Width - cancel.Width - Px(12);
                ok.Left = cancel.Left - ok.Width - Px(8);
                ok.Top = cancel.Top = Px(10);
            };

            Controls.Add(body);
            Controls.Add(bottom);
            Controls.Add(_nav);
            AcceptButton = ok;
            CancelButton = cancel;

            SelectNav(0);
            LoadFromSettings();
            FormClosing += (s, e) =>
            {
                if (DialogResult == DialogResult.OK) ApplyToSettings();
            };

            _dpi = new FormScaler(this);
            _dpi.Apply(UiDpi.ScaleAt(Cursor.Position));
        }

        int Px(int value)
        {
            return _dpi == null ? value : _dpi.Px(value);
        }

        protected override void WndProc(ref Message m)
        {
            if (_dpi != null && UiDpi.IsDpiChanged(ref m))
            {
                _dpi.OnDpiChanged(ref m);
                return;
            }
            base.WndProc(ref m);
        }

        Button MkNav(string text, int index)
        {
            var b = new Button
            {
                Text = text,
                FlatStyle = FlatStyle.Flat,
                TextAlign = ContentAlignment.MiddleLeft,
                Height = 36,
                Width = 150,
                Top = 8 + index * 40,
                Left = 0,
                Padding = new Padding(12, 0, 0, 0),
                BackColor = Color.FromArgb(245, 245, 245),
                ForeColor = Color.Black,
                Cursor = Cursors.Hand,
                Tag = index
            };
            b.FlatAppearance.BorderSize = 0;
            b.Click += (s, e) => SelectNav(index);
            return b;
        }

        void SelectNav(int index)
        {
            StyleNav(_navAppearance, index == 0);
            StyleNav(_navPerf, index == 1);
            StyleNav(_navAdvanced, index == 2);
            StyleNav(_navAbout, index == 3);
            _panelAppearance.Visible = index == 0;
            _panelPerf.Visible = index == 1;
            _panelAdvanced.Visible = index == 2;
            _panelAbout.Visible = index == 3;
            if (index == 0) _panelAppearance.BringToFront();
            else if (index == 1) _panelPerf.BringToFront();
            else if (index == 2) _panelAdvanced.BringToFront();
            else _panelAbout.BringToFront();
        }

        static void StyleNav(Button b, bool active)
        {
            if (active)
            {
                b.BackColor = Color.FromArgb(255, 242, 157);
                b.FlatAppearance.BorderSize = 1;
                b.FlatAppearance.BorderColor = Color.FromArgb(230, 160, 40);
            }
            else
            {
                b.BackColor = Color.FromArgb(245, 245, 245);
                b.FlatAppearance.BorderSize = 0;
            }
        }

        Panel BuildAppearance()
        {
            var p = new Panel { AutoScroll = true };
            int y = 4;
            y = AddSection(p, I18n.SettingsLanguage, y);
            _lang = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Left = 8,
                Top = y,
                Width = 220,
                Height = 24
            };
            // UI strings exist only for ru / en (I18n.IsRu)
            _lang.Items.AddRange(new object[] { I18n.LangRu, I18n.LangEn });
            p.Controls.Add(_lang);
            y += 36;

            y = AddSection(p, I18n.SettingsDisplay, y);
            _showFlag = AddCheck(p, I18n.SettingsShowFlag, ref y);
            _showPercent = AddCheck(p, I18n.SettingsShowPercent, ref y);
            _showFolder = AddCheck(p, I18n.SettingsShowFolder, ref y);
            _showReminders = AddCheck(p, I18n.SettingsShowReminders, ref y);
            _showCats = AddCheck(p, I18n.SettingsShowCategories, ref y);
            _showRecur = AddCheck(p, I18n.SettingsShowRecurrence, ref y);
            _showAssignee = AddCheck(p, I18n.SettingsShowAssignee, ref y);
            _showState = AddCheck(p, I18n.SettingsShowState, ref y);
            y += 8;

            y = AddSection(p, I18n.SettingsTheme, y);
            _darkTheme = AddCheck(p, I18n.SettingsDarkTheme, ref y);
            y += 8;

            y = AddSection(p, I18n.SettingsOther, y);
            _autoHide = AddCheck(p, I18n.SettingsAutoHideOverdue, ref y);
            _hideNav = AddCheck(p, I18n.SettingsHideNav, ref y);
            _viewInFooter = AddCheck(p, I18n.SettingsViewInFooter, ref y);
            return p;
        }

        Panel BuildPerf()
        {
            var p = new Panel { AutoScroll = true };
            int y = 4;
            y = AddSection(p, I18n.SettingsPerformance, y);
            _limitItems = AddCheck(p, I18n.SettingsLimitItems, ref y);
            y += 8;
            var lbl = new Label
            {
                Text = I18n.SettingsCompletedLookback,
                Left = 8,
                Top = y,
                AutoSize = true,
                MaximumSize = new Size(360, 0)
            };
            p.Controls.Add(lbl);
            y += Math.Max(22, lbl.PreferredSize.Height + 4);
            _completedLookback = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Left = 8,
                Top = y,
                Width = 220,
                Height = 24
            };
            _completedLookback.Items.Add(I18n.SettingsCompletedWeek);      // 7
            _completedLookback.Items.Add(I18n.SettingsCompletedTwoWeeks);  // 14
            _completedLookback.Items.Add(I18n.SettingsCompletedUnlimited); // 0
            p.Controls.Add(_completedLookback);
            y += 36;
            y = AddSection(p, I18n.SettingsWip, y);
            _wipInProgress = AddWip(p, I18n.SettingsWipInProgress, ref y);
            _wipWaiting = AddWip(p, I18n.SettingsWipWaiting, ref y);
            _wipDoFirst = AddWip(p, I18n.SettingsWipDoFirst, ref y);
            return p;
        }

        static NumericUpDown AddWip(Panel p, string caption, ref int y)
        {
            var lbl = new Label
            {
                Text = caption,
                Left = 8,
                Top = y + 2,
                AutoSize = true,
                MaximumSize = new Size(260, 0)
            };
            p.Controls.Add(lbl);
            var num = new NumericUpDown
            {
                Left = 280,
                Top = y,
                Width = 60,
                Minimum = 0,
                Maximum = 99,
                Value = 0
            };
            p.Controls.Add(num);
            y += 28;
            return num;
        }

        Panel BuildAdvanced()
        {
            var p = new Panel { AutoScroll = true };
            int y = 4;
            y = AddSection(p, I18n.SettingsLogging, y);
            _enableLog = AddCheck(p, I18n.SettingsEnableLog, ref y);
            y += 8;
            y = AddSection(p, I18n.SettingsWarnings, y);
            _showPst = AddCheck(p, I18n.SettingsShowPst, ref y);
            return p;
        }

        Panel BuildAbout()
        {
            var p = new Panel { AutoScroll = true };
            int y = 4;
            y = AddSection(p, I18n.SettingsAbout, y);

            string ver = "1.0.0";
            try
            {
                var asm = Assembly.GetExecutingAssembly();
                var info = asm.GetName().Version;
                if (info != null)
                    ver = info.ToString(3);
            }
            catch { }

            y = AddAboutLabel(p, I18n.AboutAppName, y, true);
            y = AddAboutLabel(p, string.Format(I18n.AboutVersion, ver), y, false);
            y = AddUpdateCheck(p, y);
            y = AddAboutLabel(p, I18n.AboutVersionLineage, y, false);
            y = AddAboutLabel(p, I18n.AboutPublisher, y, false);
            y = AddAboutLabel(p, "© 2026 Kovis · MIT License", y, false);
            y += 8;
            y = AddAboutLabel(p, I18n.AboutDisclaimer, y, false);
            y += 16;

            y = AddAboutLabel(p, I18n.AboutWebsite + ":", y, false);
            y = AddLink(p, "https://kovis.app", PublisherUrl, y);
            y += 4;
            y = AddAboutLabel(p, "GitHub:", y, false);
            y = AddLink(p, "github.com/kovis/taskcracker-clone", GitHubUrl, y);
            y += 4;
            y = AddAboutLabel(p, I18n.AboutEmail + ":", y, false);
            y = AddLink(p, SupportEmail, "mailto:" + SupportEmail, y);
            y += 12;
            y = AddLink(p, I18n.AboutDonate, DonateUrl, y);
            return p;
        }

        int AddUpdateCheck(Panel p, int y)
        {
            var check = new LinkLabel
            {
                Text = I18n.UpdateCheckLink,
                Left = 8,
                Top = y,
                AutoSize = true,
                LinkColor = Color.FromArgb(0, 102, 204),
                ActiveLinkColor = Color.FromArgb(0, 70, 140),
                Font = UiDpi.LogicalFont("Segoe UI", 9f)
            };
            var status = new Label
            {
                Left = 8,
                Top = y + 22,
                AutoSize = true,
                MaximumSize = new Size(360, 0),
                ForeColor = Color.FromArgb(90, 90, 90),
                Font = UiDpi.LogicalFont("Segoe UI", 9f),
                UseMnemonic = false
            };
            check.LinkClicked += delegate
            {
                check.Enabled = false;
                status.Text = I18n.UpdateChecking;
                UpdateCheck.CheckAsync(this, delegate(UpdateInfo info, Exception error)
                {
                    if (IsDisposed) return;
                    check.Enabled = true;
                    if (error != null)
                        status.Text = string.Format(I18n.UpdateCheckFailed, error.Message);
                    else if (info == null)
                        status.Text = string.Format(I18n.UpdateLatest, UpdateCheck.Show(UpdateCheck.Current));
                    else
                    {
                        status.Text = string.Format(I18n.UpdateAvailable, UpdateCheck.Show(info.Version));
                        UpdateCheck.Known = info;
                        UpdateForm.Offer(info);
                    }
                });
            };
            p.Controls.Add(check);
            p.Controls.Add(status);
            return y + 48;
        }

        static int AddAboutLabel(Panel p, string text, int y, bool bold)
        {
            var lbl = new Label
            {
                Text = text ?? "",
                Left = 8,
                Top = y,
                AutoSize = true,
                MaximumSize = new Size(360, 0),
                Font = bold ? UiDpi.LogicalFont("Segoe UI Semibold", 11f) : UiDpi.LogicalFont("Segoe UI", 9f),
                ForeColor = Color.FromArgb(40, 40, 40)
            };
            p.Controls.Add(lbl);
            return y + Math.Max(22, lbl.PreferredHeight + 4);
        }

        static int AddLink(Panel p, string text, string url, int y)
        {
            var link = new LinkLabel
            {
                Text = text,
                Left = 8,
                Top = y,
                AutoSize = true,
                LinkColor = Color.FromArgb(0, 102, 204),
                ActiveLinkColor = Color.FromArgb(0, 70, 140),
                Font = UiDpi.LogicalFont("Segoe UI", 9f),
                Tag = url
            };
            link.LinkClicked += (s, e) =>
            {
                try
                {
                    string u = (link.Tag as string) ?? url;
                    Process.Start(new ProcessStartInfo { FileName = u, UseShellExecute = true });
                }
                catch { }
            };
            p.Controls.Add(link);
            return y + Math.Max(22, link.PreferredHeight + 4);
        }

        static int AddSection(Panel p, string title, int y)
        {
            var hdr = new Label
            {
                Text = title,
                Left = 0,
                Top = y,
                Width = 380,
                Height = 24,
                BackColor = Color.FromArgb(236, 236, 236),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(8, 0, 0, 0),
                Font = UiDpi.LogicalFont("Segoe UI Semibold", 9f)
            };
            p.Controls.Add(hdr);
            return y + 28;
        }

        static CheckBox AddCheck(Panel p, string text, ref int y)
        {
            var c = new CheckBox
            {
                Text = text,
                Left = 8,
                Top = y,
                AutoSize = true,
                MaximumSize = new Size(360, 0)
            };
            p.Controls.Add(c);
            y += Math.Max(24, c.PreferredSize.Height + 4);
            return c;
        }

        void LoadFromSettings()
        {
            _showFlag.Checked = _s.ShowTaskFlagIcon;
            _showPercent.Checked = _s.ShowTaskProgress;
            _showFolder.Checked = _s.ShowFolderName;
            _showReminders.Checked = _s.ShowReminders;
            _showCats.Checked = _s.ShowCategories;
            _showRecur.Checked = _s.ShowRecurrence;
            _showAssignee.Checked = _s.ShowAssignee;
            _showState.Checked = _s.ShowTaskState;
            _autoHide.Checked = _s.AutoHideOverdueColumn;
            _darkTheme.Checked = _s.UseDarkTheme;
            _hideNav.Checked = _s.HideNavigationButton;
            _viewInFooter.Checked = _s.ViewSwitcherInFooter;
            _limitItems.Checked = _s.LimitItems;
            _enableLog.Checked = _s.EnableLog;
            _showPst.Checked = _s.ShowPstWarnings;
            if (_s.CompletedLookbackDays == 14) _completedLookback.SelectedIndex = 1;
            else if (_s.CompletedLookbackDays <= 0) _completedLookback.SelectedIndex = 2;
            else _completedLookback.SelectedIndex = 0;
            if (_wipInProgress != null) _wipInProgress.Value = Math.Max(0, Math.Min(99, _s.WipInProgress));
            if (_wipWaiting != null) _wipWaiting.Value = Math.Max(0, Math.Min(99, _s.WipWaiting));
            if (_wipDoFirst != null) _wipDoFirst.Value = Math.Max(0, Math.Min(99, _s.WipDoFirst));
            string lang = (_s.Language ?? "ru").ToLowerInvariant();
            // Unknown / unsupported codes (de, fr, …) fall back to English in I18n — show EN here too
            _lang.SelectedIndex = lang.StartsWith("ru") ? 0 : 1;
        }

        void ApplyToSettings()
        {
            _s.ShowTaskFlagIcon = _showFlag.Checked;
            _s.ShowTaskProgress = _showPercent.Checked;
            _s.ShowFolderName = _showFolder.Checked;
            _s.ShowReminders = _showReminders.Checked;
            _s.ShowCategories = _showCats.Checked;
            _s.ShowRecurrence = _showRecur.Checked;
            _s.ShowAssignee = _showAssignee.Checked;
            _s.ShowTaskState = _showState.Checked;
            _s.AutoHideOverdueColumn = _autoHide.Checked;
            _s.UseDarkTheme = _darkTheme.Checked;
            _s.HideNavigationButton = _hideNav.Checked;
            _s.ViewSwitcherInFooter = _viewInFooter.Checked;
            _s.LimitItems = _limitItems.Checked;
            _s.EnableLog = _enableLog.Checked;
            _s.ShowPstWarnings = _showPst.Checked;
            switch (_completedLookback.SelectedIndex)
            {
                case 1: _s.CompletedLookbackDays = 14; break;
                case 2: _s.CompletedLookbackDays = 0; break;
                default: _s.CompletedLookbackDays = 7; break;
            }
            if (_wipInProgress != null) _s.WipInProgress = (int)_wipInProgress.Value;
            if (_wipWaiting != null) _s.WipWaiting = (int)_wipWaiting.Value;
            if (_wipDoFirst != null) _s.WipDoFirst = (int)_wipDoFirst.Value;
            _s.Language = _lang.SelectedIndex == 1 ? "en" : "ru";
            _s.Save();
            if (_s.EnableLog)
                AddinLog.Always("EnableLog ON — detail logging active → " + AddinLog.PathFile);
            else
                AddinLog.Always("EnableLog OFF — only ERR + lifecycle");
        }
    }
}
