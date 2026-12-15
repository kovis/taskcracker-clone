using System;
using System.Drawing;
using System.Windows.Forms;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// Fixed-size task preview card (replaces WinForms ToolTip which sized randomly on long bodies).
    /// Title bold + body regular — matches original CellItem tooltip.
    /// </summary>
    internal sealed class TaskHoverForm : Form
    {
        public const int TipWidth = 360;
        public const int TipHeight = 240;

        readonly Label _title;
        readonly Label _body;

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
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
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
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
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

        public void ShowTip(string title, string details, Point screenNear)
        {
            _title.Text = title ?? "";
            _body.Text = details ?? "";
            // Fit title height to wrapped bold text (cap so body still has room)
            int titleH = TextRenderer.MeasureText(
                _title.Text,
                _title.Font,
                new Size(TipWidth - 20, TipHeight / 2),
                TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl).Height + 14;
            _title.Height = Math.Max(28, Math.Min(72, titleH));
            ClientSize = new Size(TipWidth, TipHeight);

            Rectangle wa = Screen.FromPoint(screenNear).WorkingArea;
            int x = screenNear.X + 16;
            int y = screenNear.Y + 18;
            if (x + TipWidth > wa.Right) x = wa.Right - TipWidth - 4;
            if (y + TipHeight > wa.Bottom) y = screenNear.Y - TipHeight - 8;
            if (x < wa.Left) x = wa.Left + 4;
            if (y < wa.Top) y = wa.Top + 4;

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
