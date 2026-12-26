using System;
using System.Diagnostics;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// «Доступна версия …». «Обновить» downloads Setup.exe from GitHub and starts it;
    /// Setup itself waits until Outlook exits.
    /// </summary>
    public sealed class UpdateForm : Form
    {
        static UpdateForm _open;

        readonly UpdateInfo _info;
        readonly Label _hint;
        readonly LinkLabel _notes;
        readonly Button _update;
        readonly Button _later;
        readonly Button _skip;
        readonly FormScaler _dpi;
        bool _failed;
        bool _started;

        /// <summary>Shows the offer, or brings the open one forward.</summary>
        public static void Offer(UpdateInfo info)
        {
            if (info == null) return;
            if (_open != null && !_open.IsDisposed)
            {
                _open.Activate();
                return;
            }
            _open = new UpdateForm(info);
            _open.FormClosed += delegate { _open = null; };
            _open.Show();
        }

        UpdateForm(UpdateInfo info)
        {
            _info = info;
            Text = I18n.AppName;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(420, 168);
            Font = UiDpi.LogicalFont("Segoe UI", 9f);
            BackColor = Color.White;
            AppIcon.Apply(this);

            var title = new Label
            {
                Text = string.Format(I18n.UpdateAvailable, UpdateCheck.Show(info.Version)),
                Font = UiDpi.LogicalFont("Segoe UI Semibold", 11f),
                UseMnemonic = false,
                Location = new Point(16, 14),
                Size = new Size(388, 24)
            };

            _hint = new Label
            {
                Text = string.Format(I18n.UpdateCurrent, UpdateCheck.Show(UpdateCheck.Current)) + " "
                    + (UpdateCheck.OutlookRunning() ? I18n.UpdateAfterOutlook : I18n.UpdateNow),
                ForeColor = Color.FromArgb(90, 90, 90),
                UseMnemonic = false,
                Location = new Point(16, 44),
                Size = new Size(388, 40)
            };

            _notes = new LinkLabel
            {
                Text = I18n.UpdateWhatsNew,
                LinkColor = Color.FromArgb(0, 102, 204),
                ActiveLinkColor = Color.FromArgb(0, 70, 140),
                Location = new Point(16, 88),
                Size = new Size(240, 20)
            };
            _notes.LinkClicked += delegate { OpenPage(); };

            _update = new Button { Text = I18n.UpdateInstall, Location = new Point(16, 124), Size = new Size(120, 28) };
            _update.Click += delegate { OnUpdate(); };
            _later = new Button { Text = I18n.UpdateLater, Location = new Point(144, 124), Size = new Size(100, 28) };
            _later.Click += delegate { Close(); };
            _skip = new Button { Text = I18n.UpdateSkip, Location = new Point(252, 124), Size = new Size(152, 28) };
            _skip.Click += delegate
            {
                UpdateCheck.Skip(_info);
                Close();
            };

            Controls.Add(title);
            Controls.Add(_hint);
            Controls.Add(_notes);
            Controls.Add(_update);
            Controls.Add(_later);
            Controls.Add(_skip);
            AcceptButton = _update;
            CancelButton = _later;

            _dpi = new FormScaler(this);
            _dpi.Apply(UiDpi.ScaleAt(Cursor.Position));
            FitHint();
        }

        /// <summary>The error text is longer than the offer, so the hint grows and the buttons move down.</summary>
        void FitHint()
        {
            if (_dpi == null || _hint == null) return;
            int width = Math.Max(_dpi.Px(200), _hint.Width);
            Size need = TextRenderer.MeasureText(_hint.Text ?? "", _hint.Font,
                new Size(width, int.MaxValue), TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl);
            int hintH = Math.Max(_dpi.Px(40), need.Height + _dpi.Px(4));
            _hint.Height = hintH;
            _notes.Top = _hint.Bottom + _dpi.Px(4);
            int btnTop = _notes.Bottom + _dpi.Px(16);
            _update.Top = btnTop;
            _later.Top = btnTop;
            _skip.Top = btnTop;
            ClientSize = new Size(ClientSize.Width, btnTop + _update.Height + _dpi.Px(16));
        }

        void SetHint(string text)
        {
            _hint.Text = text;
            FitHint();
        }

        void OnUpdate()
        {
            if (_started)
            {
                Close();
                return;
            }
            if (_failed)
            {
                OpenPage();
                Close();
                return;
            }
            if (UpdateCheck.SetupRunning())
            {
                ShowWaiting(UpdateCheck.OutlookRunning() ? I18n.UpdateAlreadyRunning : I18n.UpdateStarted);
                return;
            }
            _update.Enabled = false;
            _later.Enabled = false;
            _skip.Enabled = false;
            SetHint(string.Format(I18n.UpdateDownloading, UpdateCheck.Show(_info.Version)));
            ThreadPool.QueueUserWorkItem(delegate
            {
                string path = null;
                Exception error = null;
                try { path = UpdateCheck.Download(_info); }
                catch (Exception ex) { error = ex; }
                try { BeginInvoke(new Action(delegate { OnDownloaded(path, error); })); }
                catch (InvalidOperationException) { }
            });
        }

        void OnDownloaded(string path, Exception error)
        {
            if (IsDisposed) return;
            if (error == null)
            {
                try
                {
                    if (!UpdateCheck.SetupRunning())
                        UpdateCheck.RunInstaller(path);
                    ShowWaiting(UpdateCheck.OutlookRunning() ? I18n.UpdateStartedWaiting : I18n.UpdateStarted);
                    return;
                }
                catch (Exception ex) { error = ex; }
            }
            AddinLog.Error("Update download", error);
            _failed = true;
            SetHint(string.Format(I18n.UpdateFailed, error.Message));
            _update.Text = I18n.UpdatePage;
            _update.Enabled = true;
            _later.Enabled = true;
        }

        void ShowWaiting(string hint)
        {
            _started = true;
            SetHint(hint);
            _update.Text = "OK";
            _update.Enabled = true;
            _later.Visible = false;
            _skip.Visible = false;
        }

        void OpenPage()
        {
            try { Process.Start(new ProcessStartInfo { FileName = _info.PageUrl, UseShellExecute = true }); }
            catch { }
        }

        protected override void WndProc(ref Message m)
        {
            if (_dpi != null && UiDpi.IsDpiChanged(ref m))
            {
                _dpi.OnDpiChanged(ref m);
                FitHint();
                return;
            }
            base.WndProc(ref m);
        }
    }
}
