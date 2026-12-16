using System;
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
}
