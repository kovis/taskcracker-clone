using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace TaskCracker.Addin.Services
{
    public sealed class UpdateInfo
    {
        public Version Version;
        public string Tag;
        public string AssetName;
        public string DownloadUrl;
        public long Size;
        public string PageUrl;
    }

    /// <summary>
    /// Asks GitHub for the latest release at most once a day and downloads its Setup.exe.
    /// Setup runs with /UPDATE: it waits until Outlook exits, because Outlook keeps the add-in DLL locked.
    /// </summary>
    public static class UpdateCheck
    {
        public const string Repo = "kovis/taskcracker";
        public const string ReleasesUrl = "https://github.com/" + Repo + "/releases";
        const string ApiUrl = "https://api.github.com/repos/" + Repo + "/releases/latest";
        // Installed copies must keep finding updates if the repo or Setup file is renamed later:
        // GitHub redirects the API of a renamed repo, so accept any kovis repo and both Setup names.
        static readonly Regex AssetPattern = new Regex(@"^TaskCracker(Clone)?-Setup-[0-9.]+\.exe$", RegexOptions.IgnoreCase);
        static readonly Regex DownloadPattern = new Regex(@"^https://github\.com/kovis/[A-Za-z0-9._-]+/releases/download/", RegexOptions.IgnoreCase);
        static readonly TimeSpan Interval = TimeSpan.FromHours(24);

        static UpdateInfo _known;

        /// <summary>Newer release found this session and not skipped; drives the ribbon button.</summary>
        public static UpdateInfo Known
        {
            get { return _known; }
            set
            {
                _known = value;
                if (KnownChanged != null) KnownChanged();
            }
        }

        public static event Action KnownChanged;

        static string StampPath
        {
            get { return Path.Combine(Path.GetDirectoryName(AddinLog.PathFile), "update.txt"); }
        }

        public static Version Current
        {
            get
            {
                try
                {
                    string text = FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).ProductVersion;
                    Version v = ParseVersion(text);
                    if (v != null) return v;
                }
                catch { }
                return new Version(0, 0, 0);
            }
        }

        public static Version ParseVersion(string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            text = text.Trim();
            if (text.StartsWith("v", StringComparison.OrdinalIgnoreCase)) text = text.Substring(1);
            int cut = text.IndexOfAny(new[] { '-', '+', ' ' });
            if (cut > 0) text = text.Substring(0, cut);
            Version v;
            if (!Version.TryParse(text, out v)) return null;
            return new Version(v.Major, v.Minor, Math.Max(0, v.Build));
        }

        public static string Show(Version v)
        {
            return v == null ? "" : v.Major + "." + v.Minor + "." + Math.Max(0, v.Build);
        }

        /// <summary>Latest release from the GitHub API JSON, or null when it has no Setup.exe.</summary>
        public static UpdateInfo ParseRelease(string json)
        {
            var root = new JavaScriptSerializer().DeserializeObject(json) as Dictionary<string, object>;
            if (root == null) return null;
            object tagValue;
            if (!root.TryGetValue("tag_name", out tagValue)) return null;
            string tag = tagValue as string;
            Version version = ParseVersion(tag);
            if (version == null) return null;
            object assetsValue;
            if (!root.TryGetValue("assets", out assetsValue)) return null;
            var assets = assetsValue as IEnumerable;
            if (assets == null) return null;
            foreach (object raw in assets)
            {
                var asset = raw as Dictionary<string, object>;
                if (asset == null) continue;
                object nameValue;
                if (!asset.TryGetValue("name", out nameValue)) continue;
                string name = nameValue as string;
                if (name == null || !AssetPattern.IsMatch(name)) continue;
                object url;
                if (!asset.TryGetValue("browser_download_url", out url)) continue;
                string link = url as string;
                if (link == null || !DownloadPattern.IsMatch(link)) continue;
                object size;
                asset.TryGetValue("size", out size);
                var info = new UpdateInfo();
                info.Version = version;
                info.Tag = tag;
                info.AssetName = name;
                info.DownloadUrl = link;
                info.Size = size == null ? 0 : Convert.ToInt64(size, CultureInfo.InvariantCulture);
                object page;
                string pageUrl = root.TryGetValue("html_url", out page) ? page as string : null;
                info.PageUrl = pageUrl != null && pageUrl.StartsWith("https://github.com/kovis/", StringComparison.OrdinalIgnoreCase)
                    ? pageUrl
                    : ReleasesUrl + "/tag/" + tag;
                return info;
            }
            return null;
        }

        /// <summary>Newer release than the installed one, or null. Throws when GitHub cannot be reached.</summary>
        public static UpdateInfo FetchNewer()
        {
            string json;
            using (WebClient web = Client())
                json = web.DownloadString(ApiUrl);
            MarkChecked();
            UpdateInfo info = ParseRelease(json);
            if (info == null || info.Version <= Current) return null;
            return info;
        }

        /// <summary>Asks GitHub on a worker thread and calls <paramref name="done"/> on the UI thread of <paramref name="ui"/>.</summary>
        public static void CheckAsync(Control ui, Action<UpdateInfo, Exception> done)
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                UpdateInfo info = null;
                Exception error = null;
                try { info = FetchNewer(); }
                catch (Exception ex)
                {
                    error = ex;
                    AddinLog.Error("Update check", ex);
                }
                try { ui.BeginInvoke(new Action(delegate { done(info, error); })); }
                catch (InvalidOperationException) { }
            });
        }

        public static bool Due()
        {
            DateTime last = ParseTime(ReadStamp("Checked"));
            return DateTime.UtcNow - last >= Interval;
        }

        public static bool IsSkipped(UpdateInfo info)
        {
            Version skipped = ParseVersion(ReadStamp("Skip"));
            return skipped != null && info != null && info.Version <= skipped;
        }

        public static void Skip(UpdateInfo info)
        {
            WriteStamp("Skip", Show(info.Version));
            Known = null;
        }

        static void MarkChecked()
        {
            WriteStamp("Checked", DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture));
        }

        /// <summary>Downloads Setup.exe to %TEMP% and checks its size and version.</summary>
        public static string Download(UpdateInfo info)
        {
            string dir = Path.Combine(Path.GetTempPath(), "TaskCrackerClone-" + Show(info.Version));
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, info.AssetName);
            // A previous «Обновить» may still be running this Setup. Windows then locks the exe,
            // and replacing it fails with access denied even though the update is already underway.
            if (SetupReady(path, info)) return path;
            string part = path + ".part";
            using (WebClient web = Client())
                web.DownloadFile(info.DownloadUrl, part);
            long length = new FileInfo(part).Length;
            if (info.Size > 0 && length != info.Size)
                throw new InvalidDataException(string.Format(
                    I18n.T("The download is incomplete: {0} of {1} bytes.", "Файл скачался не полностью: {0} из {1} байт."),
                    length, info.Size));
            Version got = ParseVersion(FileVersionInfo.GetVersionInfo(part).ProductVersion);
            if (got != info.Version)
                throw new InvalidDataException(string.Format(
                    I18n.T("The downloaded file is version {0} instead of {1}.", "В скачанном файле версия {0} вместо {1}."),
                    Show(got), Show(info.Version)));
            return PlaceSetup(part, path);
        }

        /// <summary>True when this Setup file is already downloaded and matches the release.</summary>
        internal static bool SetupReady(string path, UpdateInfo info)
        {
            try
            {
                if (info == null || string.IsNullOrEmpty(path) || !File.Exists(path)) return false;
                if (info.Size > 0 && new FileInfo(path).Length != info.Size) return false;
                Version got = ParseVersion(FileVersionInfo.GetVersionInfo(path).ProductVersion);
                return got != null && got == info.Version;
            }
            catch { return false; }
        }

        /// <summary>
        /// Moves the finished download onto the Setup path.
        /// If that exe is locked by a Setup that is already running, keep the existing file.
        /// </summary>
        internal static string PlaceSetup(string part, string path)
        {
            if (File.Exists(path))
            {
                try { File.Delete(path); }
                catch (IOException)
                {
                    return KeepLockedSetup(part, path);
                }
                catch (UnauthorizedAccessException)
                {
                    return KeepLockedSetup(part, path);
                }
            }
            File.Move(part, path);
            return path;
        }

        static string KeepLockedSetup(string part, string path)
        {
            try { File.Delete(part); } catch { }
            if (File.Exists(path)) return path;
            throw new IOException(path);
        }

        /// <summary>True while the downloaded Setup is waiting for Outlook or installing.</summary>
        public static bool SetupRunning()
        {
            try
            {
                Process[] all = Process.GetProcesses();
                bool running = false;
                foreach (Process p in all)
                {
                    try
                    {
                        string name = p.ProcessName;
                        if (name != null && name.StartsWith("TaskCracker-Setup", StringComparison.OrdinalIgnoreCase))
                            running = true;
                    }
                    catch { }
                    p.Dispose();
                }
                return running;
            }
            catch { return false; }
        }

        public static void RunInstaller(string path)
        {
            var start = new ProcessStartInfo();
            start.FileName = path;
            start.Arguments = "/SILENT /UPDATE";
            start.WorkingDirectory = Path.GetDirectoryName(path);
            start.UseShellExecute = true;
            Process.Start(start);
        }

        public static bool OutlookRunning()
        {
            try
            {
                Process[] found = Process.GetProcessesByName("OUTLOOK");
                bool running = found.Length > 0;
                foreach (Process p in found) p.Dispose();
                return running;
            }
            catch { return false; }
        }

        static WebClient Client()
        {
            ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; // TLS 1.2
            var web = new WebClient();
            web.Encoding = Encoding.UTF8;
            web.Headers[HttpRequestHeader.UserAgent] = "TaskCrackerClone/" + Show(Current);
            web.Headers[HttpRequestHeader.Accept] = "application/vnd.github+json";
            return web;
        }

        static DateTime ParseTime(string text)
        {
            DateTime t;
            if (string.IsNullOrEmpty(text)) return DateTime.MinValue;
            return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out t)
                ? t.ToUniversalTime()
                : DateTime.MinValue;
        }

        static string ReadStamp(string key)
        {
            try
            {
                if (!File.Exists(StampPath)) return null;
                foreach (string line in File.ReadAllLines(StampPath))
                {
                    int eq = line.IndexOf('=');
                    if (eq > 0 && line.Substring(0, eq).Trim() == key) return line.Substring(eq + 1).Trim();
                }
            }
            catch { }
            return null;
        }

        static void WriteStamp(string key, string value)
        {
            try
            {
                var lines = new List<string>();
                if (File.Exists(StampPath))
                {
                    foreach (string line in File.ReadAllLines(StampPath))
                    {
                        int eq = line.IndexOf('=');
                        if (eq > 0 && line.Substring(0, eq).Trim() == key) continue;
                        if (line.Trim().Length > 0) lines.Add(line);
                    }
                }
                lines.Add(key + "=" + value);
                string dir = Path.GetDirectoryName(StampPath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.WriteAllLines(StampPath, lines.ToArray(), Encoding.UTF8);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Update stamp", ex);
            }
        }
    }
}
