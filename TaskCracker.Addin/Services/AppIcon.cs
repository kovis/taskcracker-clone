using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace TaskCracker.Addin.Services
{
    /// <summary>TaskCracker brand icon for floating window / host / dialogs.</summary>
    internal static class AppIcon
    {
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool DestroyIcon(IntPtr hIcon);

        static Icon _cached;
        static bool _tried;

        public static Icon Get()
        {
            if (_tried) return _cached;
            _tried = true;
            try
            {
                // Embedded resource (preferred)
                Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("TaskCracker.Addin.TaskCracker.ico");
                if (s != null)
                {
                    using (s)
                        _cached = new Icon(s);
                    return _cached;
                }

                string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "";
                string[] candidates =
                {
                    Path.Combine(dir, "TaskCracker.ico"),
                    Path.Combine(dir, "bitmaps", "TaskCracker.ico"),
                    Path.Combine(dir, "taskcracker_icon_32_96dpi.png"),
                    Path.Combine(dir, "bitmaps", "taskcracker_icon_32_96dpi.png"),
                    Path.Combine(dir, "icon32.png")
                };
                foreach (string p in candidates)
                {
                    if (!File.Exists(p)) continue;
                    if (p.EndsWith(".ico", StringComparison.OrdinalIgnoreCase))
                    {
                        _cached = new Icon(p);
                        return _cached;
                    }
                    using (var bmp = new Bitmap(p))
                    {
                        IntPtr h = bmp.GetHicon();
                        try
                        {
                            using (Icon tmp = Icon.FromHandle(h))
                                _cached = (Icon)tmp.Clone();
                        }
                        finally { DestroyIcon(h); }
                        return _cached;
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("AppIcon.Get", ex);
            }
            return null;
        }

        public static void Apply(Form form)
        {
            if (form == null) return;
            Icon ico = Get();
            if (ico != null)
            {
                form.Icon = ico;
                form.ShowIcon = true;
            }
        }
    }
}
