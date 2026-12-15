using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;
using TaskCracker.Addin.Services;
using TaskCracker.Addin.UI;

namespace TaskCracker.Addin
{
    /// <summary>
    /// Desktop host — same matrix UI, talks to running Classic Outlook via COM automation.
    /// Use when the in-process COM add-in cannot load under company Outlook policies.
    /// TaskCracker.exe --smoke  → headless automated tests (no Outlook required).
    /// </summary>
    public static class HostProgram
    {
        [DllImport("kernel32.dll")]
        static extern bool AllocConsole();

        [STAThread]
        public static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            if (args != null && args.Length > 0 &&
                string.Equals(args[0], "--smoke", StringComparison.OrdinalIgnoreCase))
            {
                try { AllocConsole(); } catch { }
                int code = SmokeTest.Run();
                string outPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "TaskCrackerClone", "smoke-result.txt");
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(outPath));
                    File.WriteAllText(outPath, "exit=" + code + " at " + DateTime.Now.ToString("s") + Environment.NewLine);
                }
                catch { }
                Environment.Exit(code);
                return;
            }

            Outlook.Application app = null;
            try
            {
                app = (Outlook.Application)Marshal.GetActiveObject("Outlook.Application");
            }
            catch
            {
                try
                {
                    app = new Outlook.Application();
                    app.Session.Logon(Type.Missing, Type.Missing, false, true);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        "Не удалось подключиться к Outlook.\nЗапустите Classic Outlook и повторите.\n\n" + ex.Message,
                        "TaskCracker",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return;
                }
            }

            Form form = new Form();
            form.Text = "TaskCracker";
            form.Width = 1400;
            form.Height = 860;
            form.WindowState = FormWindowState.Maximized;
            form.StartPosition = FormStartPosition.CenterScreen;
            form.Font = new System.Drawing.Font("Segoe UI", 9f);
            AppIcon.Apply(form);

            MatrixPaneControl pane = new MatrixPaneControl();
            pane.Dock = DockStyle.Fill;
            pane.Attach(new OutlookTaskService(app));
            form.Controls.Add(pane);

            Application.Run(form);
        }
    }
}
