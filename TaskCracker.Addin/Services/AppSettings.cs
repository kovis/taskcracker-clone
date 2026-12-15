using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace TaskCracker.Addin.Services
{
    /// <summary>Mirrors ADXTaskCracker.TaskCrackerSettings (registry keys → JSON file).</summary>
    public sealed class AppSettings
    {
        static readonly string PathFile = System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "TaskCrackerClone", "settings.json");

        static AppSettings _inst;
        public static AppSettings Inst
        {
            get
            {
                if (_inst == null) _inst = Load();
                return _inst;
            }
        }

        // Display — defaults match original screenshots (green task squares; no state/assignee glyphs)
        public bool ShowTaskFlagIcon = true;
        public bool ShowTaskProgress = false;
        public bool ShowFolderName = false;
        public bool ShowReminders = false;
        public bool ShowCategories = true;
        public bool ShowRecurrence = false;
        public bool ShowAssignee = false;
        public bool ShowTaskState = false;
        public bool AutoHideOverdueColumn = true;
        /// <summary>Dark pane theme matching Classic Outlook dark gray chrome.</summary>
        public bool UseDarkTheme = false;
        public bool HideNavigationButton = false;
        /// <summary>View switcher in pane footer (default). False = top chrome like classic TaskCracker.</summary>
        public bool ViewSwitcherInFooter = true;
        public bool LimitItems = false;
        public bool EnableLog = false;
        public bool ShowPstWarnings = true;
        public string Language = "ru";
        public ViewType ViewType = ViewType.TaskCracker;
        public float HighRowHeight = 0.28f;
        public float NormalRowHeight = 0.44f;
        public float LowRowHeight = 0.28f;
        /// <summary>
        /// How far back to load completed items when the Completed filter is on.
        /// 7 = 1 week, 14 = 2 weeks, 0 = unlimited (count-capped only).
        /// </summary>
        public int CompletedLookbackDays = 7;
        /// <summary>MIT / Focus — always on (no settings toggle).</summary>
        public bool EnableMitFocus = true;
        /// <summary>Waiting-for «ask after» — always on.</summary>
        public bool EnableWaitingFollowUp = true;
        /// <summary>Snooze — always on.</summary>
        public bool EnableSnooze = true;
        public const int MitMaxCount = 3;
        /// <summary>WIP soft limit for Status «In progress» (0 = off).</summary>
        public int WipInProgress = 5;
        /// <summary>WIP soft limit for Status «Waiting» (0 = off).</summary>
        public int WipWaiting = 0;
        /// <summary>WIP soft limit for Eisenhower «Do First» (0 = off).</summary>
        public int WipDoFirst = 5;
        /// <summary>Last filter preset id: all | focus | mit | waiting | mail.</summary>
        public string FilterPreset = "all";

        public DateTime? CompletedSinceUtc
        {
            get
            {
                if (CompletedLookbackDays <= 0) return null;
                return DateTime.Now.Date.AddDays(-CompletedLookbackDays);
            }
        }

        public event Action Changed;

        public void RaiseChanged()
        {
            if (Changed != null) Changed();
        }

        public static AppSettings Load()
        {
            var s = new AppSettings();
            try
            {
                if (!File.Exists(PathFile)) return s;
                string json = File.ReadAllText(PathFile, Encoding.UTF8);
                s.ShowTaskFlagIcon = ReadBool(json, "ShowTaskFlagIcon", s.ShowTaskFlagIcon);
                s.ShowTaskProgress = ReadBool(json, "ShowTaskProgress", s.ShowTaskProgress);
                s.ShowFolderName = ReadBool(json, "ShowFolderName", s.ShowFolderName);
                s.ShowReminders = ReadBool(json, "ShowReminders", s.ShowReminders);
                s.ShowCategories = ReadBool(json, "ShowCategories", s.ShowCategories);
                s.ShowRecurrence = ReadBool(json, "ShowRecurrence", s.ShowRecurrence);
                s.ShowAssignee = ReadBool(json, "ShowAssignee", s.ShowAssignee);
                s.ShowTaskState = ReadBool(json, "ShowTaskState", s.ShowTaskState);
                s.AutoHideOverdueColumn = ReadBool(json, "AutoHideOverdueColumn", s.AutoHideOverdueColumn);
                s.UseDarkTheme = ReadBool(json, "UseDarkTheme", s.UseDarkTheme);
                s.HideNavigationButton = ReadBool(json, "HideNavigationButton", s.HideNavigationButton);
                s.ViewSwitcherInFooter = ReadBool(json, "ViewSwitcherInFooter", s.ViewSwitcherInFooter);
                s.LimitItems = ReadBool(json, "LimitItems", s.LimitItems);
                s.EnableLog = ReadBool(json, "EnableLog", s.EnableLog);
                s.ShowPstWarnings = ReadBool(json, "ShowPstWarnings", s.ShowPstWarnings);
                s.Language = ReadString(json, "Language", s.Language);
                int vt = ReadInt(json, "ViewType", (int)s.ViewType);
                if (vt >= 0 && vt <= 5) s.ViewType = (ViewType)vt;
                s.HighRowHeight = ReadFloat(json, "HighRowHeight", s.HighRowHeight);
                s.NormalRowHeight = ReadFloat(json, "NormalRowHeight", s.NormalRowHeight);
                s.LowRowHeight = ReadFloat(json, "LowRowHeight", s.LowRowHeight);
                int lookback = ReadInt(json, "CompletedLookbackDays", s.CompletedLookbackDays);
                if (lookback == 0 || lookback == 7 || lookback == 14) s.CompletedLookbackDays = lookback;
                // Workflow features are always on — ignore stale settings.json flags
                s.EnableMitFocus = true;
                s.EnableWaitingFollowUp = true;
                s.EnableSnooze = true;
                s.WipInProgress = ReadInt(json, "WipInProgress", s.WipInProgress);
                s.WipWaiting = ReadInt(json, "WipWaiting", s.WipWaiting);
                s.WipDoFirst = ReadInt(json, "WipDoFirst", s.WipDoFirst);
                s.FilterPreset = ReadString(json, "FilterPreset", s.FilterPreset);
            }
            catch { }
            return s;
        }

        public void Save()
        {
            Save(true);
        }

        /// <summary>Persist settings. Pass raiseChanged=false from SetView to avoid re-entrant ApplyFilter races.</summary>
        public void Save(bool raiseChanged)
        {
            try
            {
                string dir = System.IO.Path.GetDirectoryName(PathFile);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                var sb = new StringBuilder();
                sb.AppendLine("{");
                Write(sb, "ShowTaskFlagIcon", ShowTaskFlagIcon, false);
                Write(sb, "ShowTaskProgress", ShowTaskProgress, false);
                Write(sb, "ShowFolderName", ShowFolderName, false);
                Write(sb, "ShowReminders", ShowReminders, false);
                Write(sb, "ShowCategories", ShowCategories, false);
                Write(sb, "ShowRecurrence", ShowRecurrence, false);
                Write(sb, "ShowAssignee", ShowAssignee, false);
                Write(sb, "ShowTaskState", ShowTaskState, false);
                Write(sb, "AutoHideOverdueColumn", AutoHideOverdueColumn, false);
                Write(sb, "UseDarkTheme", UseDarkTheme, false);
                Write(sb, "HideNavigationButton", HideNavigationButton, false);
                Write(sb, "ViewSwitcherInFooter", ViewSwitcherInFooter, false);
                Write(sb, "LimitItems", LimitItems, false);
                Write(sb, "EnableLog", EnableLog, false);
                Write(sb, "ShowPstWarnings", ShowPstWarnings, false);
                Write(sb, "Language", Language, false);
                Write(sb, "ViewType", (int)ViewType, false);
                Write(sb, "HighRowHeight", HighRowHeight, false);
                Write(sb, "NormalRowHeight", NormalRowHeight, false);
                Write(sb, "LowRowHeight", LowRowHeight, false);
                Write(sb, "CompletedLookbackDays", CompletedLookbackDays, false);
                Write(sb, "EnableMitFocus", EnableMitFocus, false);
                Write(sb, "EnableWaitingFollowUp", EnableWaitingFollowUp, false);
                Write(sb, "EnableSnooze", EnableSnooze, false);
                Write(sb, "WipInProgress", WipInProgress, false);
                Write(sb, "WipWaiting", WipWaiting, false);
                Write(sb, "WipDoFirst", WipDoFirst, false);
                Write(sb, "FilterPreset", FilterPreset ?? "all", true);
                sb.AppendLine("}");
                File.WriteAllText(PathFile, sb.ToString(), Encoding.UTF8);
            }
            catch { }
            if (raiseChanged) RaiseChanged();
        }

        static void Write(StringBuilder sb, string key, bool v, bool last)
        {
            sb.Append("  \"").Append(key).Append("\": ").Append(v ? "true" : "false");
            sb.AppendLine(last ? "" : ",");
        }
        static void Write(StringBuilder sb, string key, int v, bool last)
        {
            sb.Append("  \"").Append(key).Append("\": ").Append(v);
            sb.AppendLine(last ? "" : ",");
        }
        static void Write(StringBuilder sb, string key, float v, bool last)
        {
            sb.Append("  \"").Append(key).Append("\": ").Append(v.ToString(CultureInfo.InvariantCulture));
            sb.AppendLine(last ? "" : ",");
        }
        static void Write(StringBuilder sb, string key, string v, bool last)
        {
            sb.Append("  \"").Append(key).Append("\": \"").Append((v ?? "").Replace("\"", "\\\"")).Append("\"");
            sb.AppendLine(last ? "" : ",");
        }

        static bool ReadBool(string json, string key, bool def)
        {
            string t = Extract(json, key);
            if (t == null) return def;
            if (t == "true") return true;
            if (t == "false") return false;
            return def;
        }
        static int ReadInt(string json, string key, int def)
        {
            string t = Extract(json, key);
            int v;
            return int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : def;
        }
        static float ReadFloat(string json, string key, float def)
        {
            string t = Extract(json, key);
            float v;
            return float.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : def;
        }
        static string ReadString(string json, string key, string def)
        {
            string t = Extract(json, key);
            if (t == null) return def;
            return t.Trim('"');
        }
        static string Extract(string json, string key)
        {
            string needle = "\"" + key + "\"";
            int i = json.IndexOf(needle, StringComparison.Ordinal);
            if (i < 0) return null;
            i = json.IndexOf(':', i);
            if (i < 0) return null;
            i++;
            while (i < json.Length && char.IsWhiteSpace(json[i])) i++;
            if (i >= json.Length) return null;
            if (json[i] == '"')
            {
                int j = json.IndexOf('"', i + 1);
                return j > i ? json.Substring(i, j - i + 1) : null;
            }
            int k = i;
            while (k < json.Length && ",}\r\n ".IndexOf(json[k]) < 0) k++;
            return json.Substring(i, k - i).Trim();
        }
    }
}
