using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    /// <summary>Clone of ADXTaskCracker.Forms.FilterForm — floating popup with drop shadow.</summary>
    internal sealed class FilterForm : Form
    {
        const int CS_DROPSHADOW = 0x00020000;
        readonly FilterPanel _panel;
        bool _suppressDeactivate;

        public event Action Changed;
        public event Action ClosedByUser;
        public FilterPanel Panel { get { return _panel; } }

        public FilterForm()
        {
            Text = I18n.Filters;
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Width = 248;
            Height = 540;
            BackColor = Color.FromArgb(250, 250, 250);
            TopMost = false;

            _panel = new FilterPanel
            {
                Dock = DockStyle.Fill,
                Visible = true
            };
            _panel.Changed += () => { if (Changed != null) Changed(); };
            Controls.Add(_panel);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
                return cp;
            }
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (_suppressDeactivate) return;
            // Keep open while interacting with checkboxes inside; hide when focus leaves the popup.
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed || !Visible) return;
                if (ContainsFocus || (_panel != null && _panel.ContainsFocus)) return;
                Hide();
                if (ClosedByUser != null) ClosedByUser();
            }));
        }

        public void ShowNear(Control anchor)
        {
            if (anchor == null || anchor.IsDisposed) { Show(); return; }
            _suppressDeactivate = true;
            try
            {
                Point screen = anchor.PointToScreen(new Point(0, anchor.Height));
                Location = new Point(screen.X, screen.Y + 2);
                if (!Visible) Show(anchor.FindForm());
                else Activate();
                BringToFront();
            }
            finally
            {
                _suppressDeactivate = false;
            }
        }
    }
}
