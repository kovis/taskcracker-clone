using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TaskCracker.Addin.UI
{
    /// <summary>
    /// Scale WinForms custom-paint metrics for high DPI (e.g. 2560×1600 @ 150%).
    /// Point-sized Fonts already scale via GDI; pixel constants (row height, icons) do not.
    /// </summary>
    internal static class UiDpi
    {
        const int WM_DPICHANGED = 0x02E0;

        [DllImport("user32.dll")]
        static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

        [DllImport("shcore.dll")]
        static extern int GetDpiForMonitor(IntPtr hmonitor, int dpiType, out uint dpiX, out uint dpiY);

        [DllImport("user32.dll")]
        static extern IntPtr GetThreadDpiAwarenessContext();

        [DllImport("user32.dll")]
        static extern int GetAwarenessFromDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll")]
        static extern IntPtr MonitorFromPoint(Point pt, uint flags);

        /// <summary>Scale for a not-yet-created window that will appear at <paramref name="screenPoint"/>.</summary>
        public static float ScaleAt(Point screenPoint)
        {
            int dpi = 0;
            try
            {
                int awareness = GetAwarenessFromDpiAwarenessContext(GetThreadDpiAwarenessContext());
                if (awareness == 0) return 1f;
                if (awareness == 2)
                {
                    IntPtr mon = MonitorFromPoint(screenPoint, 2 /* MONITOR_DEFAULTTONEAREST */);
                    uint x, y;
                    if (GetDpiForMonitor(mon, 0, out x, out y) == 0) dpi = (int)x;
                }
            }
            catch (EntryPointNotFoundException) { }
            catch (DllNotFoundException) { }
            if (dpi <= 0)
            {
                try
                {
                    using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
                        dpi = (int)Math.Round(g.DpiX);
                }
                catch { }
            }
            return dpi >= 96 ? dpi / 96f : 1f;
        }

        /// <summary>
        /// Pixel font sized for 96 DPI. Popups are laid out at 96 DPI and scaled by <see cref="FormScaler"/>;
        /// point fonts would already be system-DPI sized and get scaled twice.
        /// </summary>
        public static Font LogicalFont(string family, float points, FontStyle style = FontStyle.Regular)
        {
            return new Font(family, points * 96f / 72f, style, GraphicsUnit.Pixel);
        }

        public static Font ScaleFont(Font logical, float scale)
        {
            float px = logical.Unit == GraphicsUnit.Pixel ? logical.Size : logical.SizeInPoints * 96f / 72f;
            return new Font(logical.FontFamily, px * scale, logical.Style, GraphicsUnit.Pixel);
        }

        public static float ScaleOf(Control c)
        {
            if (c == null) return 1f;
            try
            {
                if (c.IsHandleCreated)
                {
                    try
                    {
                        uint dpi = GetDpiForWindow(c.Handle);
                        if (dpi >= 96) return dpi / 96f;
                    }
                    catch { }
                    try
                    {
                        IntPtr mon = MonitorFromWindow(c.Handle, 2 /* MONITOR_DEFAULTTONEAREST */);
                        uint x, y;
                        if (GetDpiForMonitor(mon, 0, out x, out y) == 0 && x >= 96)
                            return x / 96f;
                    }
                    catch { }
                    using (Graphics g = c.CreateGraphics())
                        return Math.Max(1f, g.DpiX / 96f);
                }
            }
            catch { }
            return 1f;
        }

        public static int Px(Control c, int designPx)
        {
            return (int)Math.Round(designPx * ScaleOf(c));
        }

        public static bool IsDpiChanged(ref Message m)
        {
            return m.Msg == WM_DPICHANGED;
        }

        /// <summary>Disable Font autoscaling so Dock.Fill + custom paint are not double-scaled in Outlook CTP.</summary>
        public static void DisableAutoScale(ContainerControl c)
        {
            if (c == null) return;
            try
            {
                c.AutoScaleMode = AutoScaleMode.None;
            }
            catch { }
        }
    }

    /// <summary>
    /// Scales a form built in 96-DPI units: bounds, padding, margins, min/max sizes and fonts.
    /// Always scales from the captured 96-DPI originals, so repeated DPI changes do not drift.
    /// </summary>
    internal sealed class FormScaler
    {
        readonly Form _form;
        readonly Size _client;
        readonly Font _formFont;
        readonly List<Entry> _entries = new List<Entry>();

        public float Factor { get; private set; }

        public FormScaler(Form form)
        {
            _form = form;
            _form.AutoScaleMode = AutoScaleMode.None;
            _client = form.ClientSize;
            _formFont = form.Font;
            Factor = 1f;
            Capture(form);
        }

        void Capture(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                _entries.Add(new Entry
                {
                    Control = c,
                    Bounds = c.Bounds,
                    Padding = c.Padding,
                    Margin = c.Margin,
                    MinimumSize = c.MinimumSize,
                    MaximumSize = c.MaximumSize,
                    Font = c.Font
                });
                Capture(c);
            }
        }

        public int Px(int value)
        {
            return (int)Math.Round(value * Factor);
        }

        public void Apply(float scale)
        {
            if (scale <= 0f) scale = 1f;
            Factor = scale;
            _form.SuspendLayout();
            try
            {
                _form.Font = UiDpi.ScaleFont(_formFont, scale);
                _form.ClientSize = new Size(Px(_client.Width), Px(_client.Height));
                foreach (Entry e in _entries)
                {
                    Control c = e.Control;
                    c.Font = UiDpi.ScaleFont(e.Font, scale);
                    c.MaximumSize = Size.Empty;
                    c.MinimumSize = ScaleSize(e.MinimumSize);
                    c.MaximumSize = ScaleSize(e.MaximumSize);
                    c.Padding = ScalePadding(e.Padding);
                    c.Margin = ScalePadding(e.Margin);
                    c.Bounds = new Rectangle(Px(e.Bounds.X), Px(e.Bounds.Y), Px(e.Bounds.Width), Px(e.Bounds.Height));
                }
            }
            finally
            {
                _form.ResumeLayout(true);
            }
            _form.Invalidate(true);
        }

        /// <summary>WM_DPICHANGED: rescale and take the position Windows suggests for the new monitor.</summary>
        public void OnDpiChanged(ref Message m)
        {
            int dpi = (int)((long)m.WParam & 0xFFFF);
            if (dpi < 96) return;
            Apply(dpi / 96f);
            var r = (RECT)Marshal.PtrToStructure(m.LParam, typeof(RECT));
            _form.Location = new Point(r.Left, r.Top);
        }

        Size ScaleSize(Size s)
        {
            return new Size(Px(s.Width), Px(s.Height));
        }

        Padding ScalePadding(Padding p)
        {
            return new Padding(Px(p.Left), Px(p.Top), Px(p.Right), Px(p.Bottom));
        }

        sealed class Entry
        {
            public Control Control;
            public Rectangle Bounds;
            public Padding Padding;
            public Padding Margin;
            public Size MinimumSize;
            public Size MaximumSize;
            public Font Font;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }
    }
}
