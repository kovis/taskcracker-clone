using System;
using System.Drawing;
using System.Windows.Forms;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// Fixed-size task preview card (replaces WinForms ToolTip which sized randomly on long bodies).
    /// Title bold + body regular — matches original CellItem tooltip.
    /// Sizes are 96-DPI units, scaled to the monitor under the cursor.
    /// </summary>
    internal sealed class TaskHoverForm : Form
    {
        public const int TipWidth = 360;
        public const int TipHeight = 240;

        readonly Label _title;
        readonly Label _body;
        readonly FormScaler _dpi;

        public TaskHoverForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            ControlBox = false;
            MaximizeBox = false;
            MinimizeBox = false;
            Text = "";
            Font = UiDpi.LogicalFont("Segoe UI", 9f);
            ClientSize = new Size(TipWidth, TipHeight);
            BackColor = Color.FromArgb(255, 255, 225);
            Padding = new Padding(1);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);

            _title = new Label
            {
                Dock = DockStyle.Top,
                AutoSize = false,
                Height = 42,
                BackColor = Color.FromArgb(255, 255, 225),
                ForeColor = Color.Black,
                Font = UiDpi.LogicalFont("Segoe UI", 9f, FontStyle.Bold),
                Padding = new Padding(10, 8, 10, 2),
                TextAlign = ContentAlignment.TopLeft,
                UseMnemonic = false
            };
            _body = new Label
            {
                Dock = DockStyle.Fill,
                AutoSize = false,
                BackColor = Color.FromArgb(255, 255, 225),
                ForeColor = Color.Black,
                Font = UiDpi.LogicalFont("Segoe UI", 9f),
                Padding = new Padding(10, 2, 10, 8),
                TextAlign = ContentAlignment.TopLeft,
                UseMnemonic = false
            };
            Controls.Add(_body);
            Controls.Add(_title);
            Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(160, 160, 160)))
                    e.Graphics.DrawRectangle(p, 0, 0, Width - 1, Height - 1);
            };
            _dpi = new FormScaler(this);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                cp.ExStyle |= 0x00000008; // WS_EX_TOPMOST
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (UiDpi.IsDpiChanged(ref m))
            {
                _dpi.OnDpiChanged(ref m);
                return;
            }
            base.WndProc(ref m);
        }

        public void ShowTip(string title, string details, Point screenNear)
        {
            float scale = UiDpi.ScaleAt(screenNear);
            if (Math.Abs(scale - _dpi.Factor) > 0.01f) _dpi.Apply(scale);

            int tipW = _dpi.Px(TipWidth);
            int tipH = _dpi.Px(TipHeight);
            _title.Text = title ?? "";
            _body.Text = details ?? "";
            // Fit title height to wrapped bold text (cap so body still has room)
            int titleH = TextRenderer.MeasureText(
                _title.Text,
                _title.Font,
                new Size(tipW - _dpi.Px(20), tipH / 2),
                TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl).Height + _dpi.Px(14);
            _title.Height = Math.Max(_dpi.Px(28), Math.Min(_dpi.Px(72), titleH));
            ClientSize = new Size(tipW, tipH);

            Rectangle wa = Screen.FromPoint(screenNear).WorkingArea;
            int x = screenNear.X + _dpi.Px(16);
            int y = screenNear.Y + _dpi.Px(18);
            if (x + tipW > wa.Right) x = wa.Right - tipW - _dpi.Px(4);
            if (y + tipH > wa.Bottom) y = screenNear.Y - tipH - _dpi.Px(8);
            if (x < wa.Left) x = wa.Left + _dpi.Px(4);
            if (y < wa.Top) y = wa.Top + _dpi.Px(4);

            Location = new Point(x, y);
            if (!Visible) Show();
            else
            {
                Location = new Point(x, y);
                Invalidate();
            }
        }

        public void HideTip()
        {
            if (Visible) Hide();
            _title.Text = "";
            _body.Text = "";
        }
    }
}
