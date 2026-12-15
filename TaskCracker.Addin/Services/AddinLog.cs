using System;
using System.IO;
using System.Text;

namespace TaskCracker.Addin.Services
{
    /// <summary>
    /// File logger → %LOCALAPPDATA%\TaskCrackerClone\addin.log
    /// Always: errors + lifecycle. Detail (Info): only when AppSettings.EnableLog.
    /// </summary>
    public static class AddinLog
    {
        const long MaxBytes = 2 * 1024 * 1024; // 2 MB then rotate
        static readonly object Gate = new object();
        static readonly string Dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "TaskCrackerClone");
        public static readonly string PathFile = Path.Combine(Dir, "addin.log");

        public static bool DetailEnabled
        {
            get
            {
                try { return AppSettings.Inst != null && AppSettings.Inst.EnableLog; }
                catch { return false; }
            }
        }

        /// <summary>Lifecycle / always-on (startup, ribbon, view switch).</summary>
        public static void Always(string msg)
        {
            Write("INF", msg, null, force: true);
        }

        /// <summary>Detailed diagnostics — only when EnableLog is on.</summary>
        public static void Info(string msg)
        {
            Write("DBG", msg, null, force: false);
        }

        /// <summary>Errors always written (even if EnableLog is off).</summary>
        public static void Error(string msg, Exception ex)
        {
            Write("ERR", msg, ex, force: true);
        }

        public static void Error(Exception ex)
        {
            Error(ex != null ? ex.GetType().Name : "Error", ex);
        }

        static void Write(string level, string msg, Exception ex, bool force)
        {
            if (!force && !DetailEnabled) return;
            try
            {
                lock (Gate)
                {
                    if (!Directory.Exists(Dir)) Directory.CreateDirectory(Dir);
                    RotateIfNeeded();
                    var sb = new StringBuilder(256);
                    sb.Append(DateTime.Now.ToString("s"));
                    sb.Append(' ');
                    sb.Append(level);
                    sb.Append(' ');
                    sb.Append(msg ?? "");
                    if (ex != null)
                    {
                        sb.Append(" :: ");
                        sb.Append(ex.GetType().FullName);
                        sb.Append(": ");
                        sb.Append(ex.Message);
                        if (DetailEnabled && ex.StackTrace != null)
                        {
                            sb.AppendLine();
                            sb.Append(ex.StackTrace);
                        }
                    }
                    sb.AppendLine();
                    File.AppendAllText(PathFile, sb.ToString(), Encoding.UTF8);
                }
            }
            catch { }
        }

        static void RotateIfNeeded()
        {
            try
            {
                if (!File.Exists(PathFile)) return;
                var fi = new FileInfo(PathFile);
                if (fi.Length < MaxBytes) return;
                string bak = PathFile + ".old";
                if (File.Exists(bak)) File.Delete(bak);
                File.Move(PathFile, bak);
            }
            catch { }
        }
    }
}
