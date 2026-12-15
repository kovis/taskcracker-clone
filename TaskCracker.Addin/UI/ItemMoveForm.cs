using System;
using System.Drawing;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// Clone of MatrixViewControl.ItemMoveForm — semi-transparent chip that follows the cursor while dragging.
    /// </summary>
    internal sealed class ItemMoveForm : Form
    {
        string _text = "";
        string _cats = "";
        Color _back = MatrixColors.NormalItem;
        Color _border = MatrixColors.NormalItemBorder;
        Color _strip = Color.FromArgb(200, 160, 80);
        bool _showCat;

        public ItemMoveForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Opacity = 0.78;
            BackColor = _back;
            Size = new Size(180, 22);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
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

        public void Bind(string subject, Color back, Color border, Color category, string categories = null)
        {
            _text = subject ?? "";
            _cats = categories ?? "";
            _back = back;
            _border = border;
            _showCat = AppSettings.Inst.ShowCategories &&
                (!string.IsNullOrWhiteSpace(_cats) || !category.IsEmpty);
            _strip = category.IsEmpty ? Color.FromArgb(200, 160, 80) : category;
            BackColor = _back;

            int w;
            using (var g = CreateGraphics())
            using (var font = new Font("Segoe UI", 8.25f))
            {
                Size sz = TextRenderer.MeasureText(g, _text, font, new Size(320, 22),
                    TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
                w = Math.Min(280, Math.Max(80, sz.Width + 16 + (_showCat ? 10 : 0)));
            }
            Size = new Size(w, 22);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            Rectangle r = ClientRectangle;
            using (SolidBrush b = new SolidBrush(_back))
                g.FillRectangle(b, r);
            using (Pen p = new Pen(_border))
                g.DrawRectangle(p, 0, 0, r.Width - 1, r.Height - 1);

            int rightPad = 4;
            if (_showCat)
            {
                const int mark = 5; // CATEGORY_MARK_WIDTH — full 5px of colour
                Color[] marks = MatrixModel.ColorsForCategories(_cats);
                if (marks.Length == 0) marks = new[] { _strip };
                // Match Office2013: X = Right - mark - i*mark (i=0 at right edge)
                var oldSmooth = g.SmoothingMode;
                var oldPixel = g.PixelOffsetMode;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.None;
                try
                {
                    for (int i = 0; i < marks.Length; i++)
                    {
                        int x = r.Width - mark - i * mark;
                        using (SolidBrush sb = new SolidBrush(marks[i]))
                            g.FillRectangle(sb, x, 0, mark, r.Height);
                    }
                    using (Pen border = new Pen(Color.FromArgb(128, 128, 128)))
                    {
                        for (int i = 1; i < marks.Length; i++)
                        {
                            int x = r.Width - i * mark;
                            g.DrawLine(border, x, 0, x, r.Height - 1);
                        }
                    }
                }
                finally
                {
                    g.SmoothingMode = oldSmooth;
                    g.PixelOffsetMode = oldPixel;
                }
                rightPad = marks.Length * mark + 4;
            }

            using (Font font = new Font("Segoe UI", 8.25f))
            {
                TextRenderer.DrawText(g, _text, font,
                    new Rectangle(4, 0, r.Width - 4 - rightPad, r.Height),
                    MatrixColors.Text,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
        }
    }
}
