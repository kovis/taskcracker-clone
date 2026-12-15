using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;

namespace TaskCracker.Addin.Services
{
    /// <summary>
    /// Mirrors ADXTaskCracker.ViewType / ColumnsManager* from TaskCrackerForOutlook.dll v2.3.
    /// Ribbon switcher → getColumnsManager():
    ///   Today     → ColumnsManagerToday (Overdue?, Today); DateSwitcher hidden
    ///   WorkWeek  → ColumnsManagerWeek(workingDaysOnly=true); DateSwitcher week±1
    ///   Week      → ColumnsManagerWeek(workingDaysOnly=false); DateSwitcher week±1
    ///   TaskCracker / else → ColumnsManagerTC (Overdue?, Today, Tomorrow, ThisWeek, NextWeek, Later)
    /// </summary>
    public enum ViewType
    {
        TaskCracker = 0,
        Today = 1,
        WorkWeek = 2,
        Week = 3,
        Eisenhower = 4,
        /// <summary>Kanban by Outlook task status (incl. flagged mail TaskStatus).</summary>
        Status = 5
    }

    public enum PeriodType
    {
        Overdue = 0,
        EarlierWeek = 1,
        Today = 2,
        Tomorrow = 3,
        Weekend = 4,
        ThisWeek = 5,
        FirstDayAfterWeekend = 6,
        NextWeek = 7,
        Later = 8,
        ExactDate = 9,
        StateNotStarted = 20,
        StateInProgress = 21,
        StateWaiting = 22,
        StateDeferred = 23,
        StateCompleted = 24,
        /// <summary>Eisenhower: Do First (urgent + important).</summary>
        EisenhowerDo = 30,
        /// <summary>Eisenhower: Schedule (important, not urgent).</summary>
        EisenhowerSchedule = 31,
        /// <summary>Eisenhower: Delegate (urgent, not important).</summary>
        EisenhowerDelegate = 32,
        /// <summary>Eisenhower: Eliminate (neither).</summary>
        EisenhowerEliminate = 33
    }

    public enum ImportanceLevel
    {
        High,
        Normal,
        Low
    }

    public enum ItemKind
    {
        Task,
        Mail,
        Meeting,
        Contact,
        Note,
        Rss
    }

    public enum TaskState
    {
        NotStarted,
        InProgress,
        Completed,
        Waiting,
        Deferred
    }

    public sealed class MatrixColumn
    {
        public string Id;
        public PeriodType Period;
        public string Title;
        public string Tip;
        public DateTime Start;
        public DateTime End;
        public bool IsToday;
        public bool IsStatusColumn;
        public TaskState Status;
        public bool IsEisenhowerColumn;
        /// <summary>0 = unlimited. Soft WIP cap for status / Eisenhower boards.</summary>
        public int WipLimit;
    }

    public sealed class MatrixRow
    {
        public ImportanceLevel Importance;
        public string Title;
        public float HeightFactor;
    }

    /// <summary>One Outlook store/mailbox row for the accounts filter.</summary>
    public sealed class MailStoreInfo
    {
        public string StoreId;
        public string DisplayName;
    }

    public sealed class TaskItem
    {
        public string EntryId;
        public string StoreId;
        public string Subject;
        public ImportanceLevel Importance;
        public DateTime? DueDate;
        public bool Complete;
        public string Categories;
        public Color CategoryColor;
        public int PercentComplete;
        public bool HasReminder;
        public bool IsRecurring;
        public bool IsDelegated;
        public string FolderName;
        public ItemKind Kind;
        public TaskState State;
        public object OutlookItem;
        /// <summary>Plain-text body preview for hover tooltip; null until lazy-loaded.</summary>
        public string BodyPreview;
        /// <summary>MIT / Focus pin for today (UserProperty TC.MIT).</summary>
        public bool IsMit;
        /// <summary>Waiting-for follow-up date (UserProperty TC.AskAfter).</summary>
        public DateTime? AskAfter;
        /// <summary>Manual order inside a matrix cell (UserProperty TC.Sort).</summary>
        public int SortOrder;
    }

    public sealed class FilterState
    {
        public bool Tasks = true;
        public bool Mail = true;
        // Calendar appointments off by default — TaskCracker is a task board; meetings flood it.
        public bool Meetings = false;
        public bool Contacts = false;
        public bool Notes = false;
        public bool Rss = false;
        public bool Mine = true;
        public bool Delegated = true;
        public bool NotStarted = true;
        public bool InProgress = true;
        public bool Waiting = true;
        public bool Deferred = true;
        /// <summary>Off by default — completed tasks are not loaded unless user enables this.</summary>
        public bool Completed = false;
        public HashSet<string> Categories = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public bool IncludeUncategorized = true;
        public string Search = "";
        /// <summary>When true (and MIT feature on), only IsMit items pass.</summary>
        public bool MitOnly = false;
        /// <summary>
        /// Selected Outlook store IDs (original SwitchedOnStores).
        /// Null = do not filter by mailbox; empty = none selected (show nothing with a StoreId).
        /// </summary>
        public HashSet<string> SelectedStoreIds;

        public bool Passes(TaskItem t)
        {
            if (t == null) return false;
            if (MitOnly && !t.IsMit) return false;
            if (SelectedStoreIds != null)
            {
                if (string.IsNullOrEmpty(t.StoreId))
                {
                    // Keep items without StoreId only when at least one mailbox is selected.
                    if (SelectedStoreIds.Count == 0) return false;
                }
                else if (!SelectedStoreIds.Contains(t.StoreId))
                    return false;
            }
            switch (t.Kind)
            {
                case ItemKind.Task: if (!Tasks) return false; break;
                case ItemKind.Mail: if (!Mail) return false; break;
                case ItemKind.Meeting: if (!Meetings) return false; break;
                case ItemKind.Contact: if (!Contacts) return false; break;
                case ItemKind.Note: if (!Notes) return false; break;
                case ItemKind.Rss: if (!Rss) return false; break;
            }
            if (t.IsDelegated && !Delegated) return false;
            if (!t.IsDelegated && !Mine) return false;
            if (t.Complete || t.State == TaskState.Completed)
            {
                if (!Completed) return false;
            }
            else
            {
                switch (t.State)
                {
                    case TaskState.NotStarted: if (!NotStarted) return false; break;
                    case TaskState.InProgress: if (!InProgress) return false; break;
                    case TaskState.Waiting: if (!Waiting) return false; break;
                    case TaskState.Deferred: if (!Deferred) return false; break;
                }
            }
            // Category filter: empty selection (UI «Ничего») = show nothing for categorized items.
            // IncludeUncategorized gates items with no category. Both off → empty board.
            string cats = t.Categories ?? "";
            if (string.IsNullOrWhiteSpace(cats))
            {
                if (!IncludeUncategorized) return false;
            }
            else
            {
                if (Categories == null || Categories.Count == 0)
                    return false;
                bool any = false;
                foreach (string c in cats.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    if (Categories.Contains(c.Trim())) { any = true; break; }
                }
                if (!any) return false;
            }
            if (!string.IsNullOrEmpty(Search))
            {
                string f = Search.ToLowerInvariant();
                string subj = (t.Subject ?? "").ToLowerInvariant();
                string cat = cats.ToLowerInvariant();
                if (subj.IndexOf(f) < 0 && cat.IndexOf(f) < 0) return false;
            }
            return true;
        }
    }

    public static class MatrixModel
    {
        public static DateTime StartOfDay(DateTime d)
        {
            return new DateTime(d.Year, d.Month, d.Day);
        }

        public static DateTime AddDays(DateTime d, int n)
        {
            return StartOfDay(d).AddDays(n);
        }

        public static WeekBounds GetWeek(DateTime now, int weekOffset = 0)
        {
            // Original: Week = Now.Date.AddDays(form.Week * 7), then derive Mon–Sun around that anchor.
            DateTime anchor = AddDays(StartOfDay(now), weekOffset * 7);
            int dow = (int)anchor.DayOfWeek; // Sun=0
            int mondayOffset = dow == 0 ? -6 : 1 - dow;
            DateTime first = AddDays(anchor, mondayOffset);
            DateTime today = StartOfDay(now);
            return new WeekBounds
            {
                Anchor = anchor,
                Today = today,
                Tomorrow = AddDays(today, 1),
                DayAfterTomorrow = AddDays(today, 2),
                FirstWeekDay = first,
                LastWeekDay = AddDays(first, 6),
                LastWorkDay = AddDays(first, 4),
                NextWeekStart = AddDays(first, 7),
                NextWeekEnd = AddDays(first, 14),
                LastWorkingDayNextWeek = AddDays(first, 11)
            };
        }

        public struct WeekBounds
        {
            public DateTime Anchor;
            public DateTime Today, Tomorrow, DayAfterTomorrow;
            public DateTime FirstWeekDay, LastWeekDay, LastWorkDay;
            public DateTime NextWeekStart, NextWeekEnd, LastWorkingDayNextWeek;
        }

        public static IList<MatrixRow> Rows()
        {
            var s = AppSettings.Inst;
            return new List<MatrixRow>
            {
                new MatrixRow { Importance = ImportanceLevel.High, Title = I18n.RowHigh, HeightFactor = s.HighRowHeight },
                new MatrixRow { Importance = ImportanceLevel.Normal, Title = I18n.RowMedium, HeightFactor = s.NormalRowHeight },
                new MatrixRow { Importance = ImportanceLevel.Low, Title = I18n.RowLow, HeightFactor = s.LowRowHeight }
            };
        }

        public static bool DateSwitcherVisible(ViewType view)
        {
            // Original getColumnsManager: DateSwitcher only for Week / WorkWeek
            return view == ViewType.Week || view == ViewType.WorkWeek;
        }

        public static bool IsStatusBoard(ViewType view)
        {
            return view == ViewType.Status;
        }

        public static bool IsEisenhowerBoard(ViewType view)
        {
            return view == ViewType.Eisenhower;
        }

        public static IList<MatrixColumn> BuildColumns(ViewType view, bool hasOverdue, bool autoHideOverdue, DateTime now, int weekOffset = 0)
        {
            bool hideOverdue = autoHideOverdue && !hasOverdue;
            var locale = CultureInfo.CurrentCulture;

            if (view == ViewType.Status)
                return BuildStatusBoard();

            if (view == ViewType.Eisenhower)
                return BuildEisenhowerBoard();

            if (view == ViewType.Today)
                return BuildToday(hideOverdue, now, locale);

            if (view == ViewType.WorkWeek || view == ViewType.Week)
                return BuildWeekView(view == ViewType.WorkWeek, hideOverdue, now, weekOffset, locale);

            return BuildTaskCracker(hideOverdue, now, locale);
        }

        static IList<MatrixColumn> BuildStatusBoard()
        {
            var s = AppSettings.Inst;
            // Kanban: Not started → In progress → Waiting → Deferred → Completed
            return new List<MatrixColumn>
            {
                StatusCol("st-ns", PeriodType.StateNotStarted, I18n.StNotStarted, TaskState.NotStarted, 0),
                StatusCol("st-ip", PeriodType.StateInProgress, I18n.StInProgress, TaskState.InProgress, s.WipInProgress),
                StatusCol("st-wait", PeriodType.StateWaiting, I18n.StWaiting, TaskState.Waiting, s.WipWaiting),
                StatusCol("st-def", PeriodType.StateDeferred, I18n.StDeferred, TaskState.Deferred, 0),
                StatusCol("st-done", PeriodType.StateCompleted, I18n.StCompleted, TaskState.Completed, 0)
            };
        }

        static IList<MatrixColumn> BuildEisenhowerBoard()
        {
            var s = AppSettings.Inst;
            return new List<MatrixColumn>
            {
                EisenhowerCol("ei-do", PeriodType.EisenhowerDo, I18n.EisenhowerDo, s.WipDoFirst),
                EisenhowerCol("ei-sch", PeriodType.EisenhowerSchedule, I18n.EisenhowerSchedule, 0),
                EisenhowerCol("ei-del", PeriodType.EisenhowerDelegate, I18n.EisenhowerDelegate, 0),
                EisenhowerCol("ei-elim", PeriodType.EisenhowerEliminate, I18n.EisenhowerEliminate, 0)
            };
        }

        static MatrixColumn StatusCol(string id, PeriodType p, string title, TaskState state, int wip)
        {
            return new MatrixColumn
            {
                Id = id,
                Period = p,
                Title = title,
                Tip = title,
                Start = DateTime.MinValue,
                End = DateTime.MaxValue,
                IsToday = false,
                IsStatusColumn = true,
                Status = state,
                WipLimit = wip
            };
        }

        static MatrixColumn EisenhowerCol(string id, PeriodType p, string title, int wip)
        {
            return new MatrixColumn
            {
                Id = id,
                Period = p,
                Title = title,
                Tip = title,
                Start = DateTime.MinValue,
                End = DateTime.MaxValue,
                IsEisenhowerColumn = true,
                WipLimit = wip
            };
        }

        /// <summary>0=Do, 1=Schedule, 2=Delegate, 3=Eliminate — category A–D first, else urgency×importance.</summary>
        public static int EisenhowerQuadrant(TaskItem task, DateTime now)
        {
            if (task == null) return 3;
            char letter = AbcdLetter(task.Categories);
            if (letter == 'A') return 0;
            if (letter == 'B') return 1;
            if (letter == 'C') return 2;
            if (letter == 'D') return 3;

            bool urgent = IsOverdue(task, now) ||
                (task.DueDate.HasValue && task.DueDate.Value.Date <= StartOfDay(now));
            bool important = task.Importance == ImportanceLevel.High;
            if (important && urgent) return 0;
            if (important && !urgent) return 1;
            if (!important && urgent) return 2;
            return 3;
        }

        public static char AbcdLetter(string categories)
        {
            foreach (string c in SplitCategories(categories))
            {
                string t = (c ?? "").Trim();
                if (t.Length == 0) continue;
                char ch = char.ToUpperInvariant(t[0]);
                if (ch >= 'A' && ch <= 'D') return ch;
                string low = t.ToLowerInvariant();
                if (low.Contains("сделать") || low.Contains("критич") || low.Contains("do now")) return 'A';
                if (low.Contains("запланир") || low.Contains("стратег") || low.Contains("schedule")) return 'B';
                if (low.Contains("делег") || low.Contains("контроль") || low.Contains("delegat")) return 'C';
                if (low.Contains("отлож") || low.Contains("исключ") || low.Contains("postpone")) return 'D';
            }
            return '\0';
        }

        public static string FindAbcdCategoryName(IList<string> master, char letter)
        {
            if (master != null)
            {
                foreach (string c in master)
                {
                    if (string.IsNullOrWhiteSpace(c)) continue;
                    string t = c.Trim();
                    if (t.Length > 0 && char.ToUpperInvariant(t[0]) == letter)
                        return t;
                }
            }
            switch (letter)
            {
                case 'A': return I18n.CatA;
                case 'B': return I18n.CatB;
                case 'C': return I18n.CatC;
                case 'D': return I18n.CatD;
                default: return null;
            }
        }

        public static char LetterForEisenhowerPeriod(PeriodType p)
        {
            switch (p)
            {
                case PeriodType.EisenhowerDo: return 'A';
                case PeriodType.EisenhowerSchedule: return 'B';
                case PeriodType.EisenhowerDelegate: return 'C';
                case PeriodType.EisenhowerEliminate: return 'D';
                default: return '\0';
            }
        }

        static IList<MatrixColumn> BuildToday(bool hideOverdue, DateTime now, CultureInfo locale)
        {
            var w = GetWeek(now, 0);
            var cols = new List<MatrixColumn>();
            if (!hideOverdue)
                cols.Add(Col("overdue", PeriodType.Overdue, I18n.ColOverdue,
                    string.Format(I18n.T("Earlier than {0}", "Раньше, чем {0}"), FormatShort(w.Today, locale)),
                    DateTime.MinValue, w.Today, false));
            cols.Add(Col("today", PeriodType.Today, I18n.ColToday,
                FormatShort(w.Today, locale) + " " + w.Today.Year,
                w.Today, w.Tomorrow, true));
            return cols;
        }

        static IList<MatrixColumn> BuildWeekView(bool workingDaysOnly, bool hideOverdue, DateTime now, int weekOffset, CultureInfo locale)
        {
            var w = GetWeek(now, weekOffset);
            var cols = new List<MatrixColumn>();
            if (!hideOverdue)
                cols.Add(Col("earlier", PeriodType.EarlierWeek, I18n.ColEarlier,
                    string.Format(I18n.T("Earlier than {0}", "Раньше, чем {0}"), FormatShort(w.FirstWeekDay, locale)),
                    DateTime.MinValue, w.FirstWeekDay, false));

            int days = workingDaysOnly ? 5 : 7;
            for (int i = 0; i < days; i++)
            {
                DateTime day = AddDays(w.FirstWeekDay, i);
                cols.Add(Col("d-" + day.ToString("yyyy-MM-dd"), PeriodType.ExactDate,
                    DayName(day.DayOfWeek),
                    FormatShort(day, locale) + " " + day.Year,
                    day, AddDays(day, 1), day == StartOfDay(now)));
            }
            return cols;
        }

        static IList<MatrixColumn> BuildTaskCracker(bool hideOverdue, DateTime now, CultureInfo locale)
        {
            // ColumnsManagerTC.CalculatePeriods — common workday path
            var w = GetWeek(now, 0);
            var cols = new List<MatrixColumn>();
            if (!hideOverdue)
                cols.Add(Col("overdue", PeriodType.Overdue, I18n.ColOverdue,
                    string.Format(I18n.T("Earlier than {0}", "Раньше, чем {0}"), FormatShort(w.Today, locale)),
                    DateTime.MinValue, w.Today, false));

            cols.Add(Col("today", PeriodType.Today, I18n.ColToday,
                FormatShort(w.Today, locale) + " " + w.Today.Year, w.Today, w.Tomorrow, true));

            // Tomorrow (single day). Weekend coalescing omitted — match FEATURES / weekday path.
            cols.Add(Col("tomorrow", PeriodType.Tomorrow, I18n.ColTomorrow,
                FormatShort(w.Tomorrow, locale) + " " + w.Tomorrow.Year, w.Tomorrow, w.DayAfterTomorrow, false));

            // ThisWeek: from day-after-tomorrow through end of this calendar week (exclusive NextWeekStart)
            if (w.DayAfterTomorrow < w.NextWeekStart)
            {
                cols.Add(Col("thisWeek", PeriodType.ThisWeek, I18n.ColThisWeek,
                    FormatRange(w.DayAfterTomorrow, w.NextWeekStart, locale),
                    w.DayAfterTomorrow, w.NextWeekStart, false));
            }

            cols.Add(Col("nextWeek", PeriodType.NextWeek, I18n.ColNextWeek,
                FormatRange(w.NextWeekStart, w.NextWeekEnd, locale),
                w.NextWeekStart, w.NextWeekEnd, false));

            cols.Add(Col("later", PeriodType.Later, I18n.ColLater,
                string.Format(I18n.T("Later than {0}", "Позже, чем {0}"), FormatShort(AddDays(w.NextWeekEnd, -1), locale)),
                w.NextWeekEnd, DateTime.MaxValue, false));
            return cols;
        }

        static MatrixColumn Col(string id, PeriodType p, string title, string tip, DateTime start, DateTime end, bool isToday)
        {
            return new MatrixColumn
            {
                Id = id,
                Period = p,
                Title = title,
                Tip = tip,
                Start = start,
                End = end,
                IsToday = isToday
            };
        }

        static string DayName(DayOfWeek d)
        {
            switch (d)
            {
                case DayOfWeek.Monday: return I18n.T("Monday", "Понедельник");
                case DayOfWeek.Tuesday: return I18n.T("Tuesday", "Вторник");
                case DayOfWeek.Wednesday: return I18n.T("Wednesday", "Среда");
                case DayOfWeek.Thursday: return I18n.T("Thursday", "Четверг");
                case DayOfWeek.Friday: return I18n.T("Friday", "Пятница");
                case DayOfWeek.Saturday: return I18n.T("Saturday", "Суббота");
                default: return I18n.T("Sunday", "Воскресенье");
            }
        }

        static string FormatShort(DateTime d, CultureInfo locale)
        {
            return d.ToString("d MMMM", locale);
        }

        static string FormatRange(DateTime a, DateTime endExclusive, CultureInfo locale)
        {
            var b = AddDays(endExclusive, -1);
            if (a == b) return a.ToString("d MMMM yyyy", locale);
            return a.ToString("d MMMM", locale) + " – " + b.ToString("d MMMM yyyy", locale);
        }

        public static bool IsOutlookNoDate(DateTime due)
        {
            return due.Year >= 4000;
        }

        public static DateTime? NormalizeDue(DateTime due)
        {
            if (IsOutlookNoDate(due)) return null;
            return StartOfDay(due);
        }

        public static TaskState EffectiveState(TaskItem task)
        {
            if (task == null) return TaskState.NotStarted;
            if (task.Complete || task.State == TaskState.Completed) return TaskState.Completed;
            return task.State;
        }

        public static string ColumnOf(TaskItem task, IList<MatrixColumn> columns, DateTime now)
        {
            if (columns == null || columns.Count == 0) return "";
            if (columns[0].IsStatusColumn)
            {
                TaskState st = EffectiveState(task);
                foreach (var c in columns)
                    if (c.IsStatusColumn && c.Status == st) return c.Id;
                return columns[0].Id;
            }
            if (columns[0].IsEisenhowerColumn)
            {
                int q = EisenhowerQuadrant(task, now);
                if (q >= 0 && q < columns.Count) return columns[q].Id;
                return columns[0].Id;
            }

            DateTime point = task.DueDate ?? DateTime.MaxValue.Date;
            // Later column uses MaxValue end — undated tasks go to Later / last column
            if (task.DueDate == null)
            {
                for (int i = 0; i < columns.Count; i++)
                    if (columns[i].Period == PeriodType.Later) return columns[i].Id;
                return columns[columns.Count - 1].Id;
            }
            foreach (var c in columns)
            {
                if (point >= c.Start && point < c.End) return c.Id;
            }
            return columns[columns.Count - 1].Id;
        }

        public static DateTime? DueForColumn(MatrixColumn column, DateTime now)
        {
            // Mirrors ColumnsManager*.DetermineDueDate
            switch (column.Period)
            {
                case PeriodType.Overdue:
                case PeriodType.EarlierWeek:
                    return AddDays(column.End, -1);
                case PeriodType.Today:
                case PeriodType.Tomorrow:
                case PeriodType.ExactDate:
                case PeriodType.Weekend:
                case PeriodType.FirstDayAfterWeekend:
                    return AddDays(column.End, -1);
                case PeriodType.ThisWeek:
                    // ColumnsManagerTC.DetermineDueDate → Period.LastWorkDayOnWeek
                    return GetWeek(now, 0).LastWorkDay;
                case PeriodType.NextWeek:
                    return GetWeek(now, 0).LastWorkingDayNextWeek;
                case PeriodType.Later:
                    return null; // Outlook 4501 sentinel
                case PeriodType.StateNotStarted:
                case PeriodType.StateInProgress:
                case PeriodType.StateWaiting:
                case PeriodType.StateDeferred:
                case PeriodType.StateCompleted:
                    return null; // status board — due date unchanged / undated
                case PeriodType.EisenhowerDo:
                case PeriodType.EisenhowerDelegate:
                    return StartOfDay(now); // urgent → today
                case PeriodType.EisenhowerSchedule:
                    return GetWeek(now, 0).LastWorkDay;
                case PeriodType.EisenhowerEliminate:
                    return null;
                default:
                    return AddDays(column.End, -1);
            }
        }

        public static ImportanceLevel ImportanceForEisenhower(PeriodType p)
        {
            switch (p)
            {
                case PeriodType.EisenhowerDo:
                case PeriodType.EisenhowerSchedule:
                    return ImportanceLevel.High;
                default:
                    return ImportanceLevel.Low;
            }
        }

        public static bool IsOverdue(TaskItem task, DateTime now)
        {
            if (task.DueDate == null) return false;
            return task.DueDate.Value < StartOfDay(now);
        }

        public static string[] SplitCategories(string categories)
        {
            if (string.IsNullOrWhiteSpace(categories)) return new string[0];
            string[] parts = categories.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
            var list = new List<string>();
            foreach (string p in parts)
            {
                string t = p.Trim();
                if (t.Length == 0) continue;
                bool dup = false;
                foreach (string x in list)
                    if (string.Equals(x, t, StringComparison.OrdinalIgnoreCase)) { dup = true; break; }
                if (!dup) list.Add(t);
            }
            return list.ToArray();
        }

        /// <summary>Toggle category in Outlook-style comma list (multi-category).</summary>
        public static string ToggleCategory(string current, string categoryName)
        {
            if (string.IsNullOrWhiteSpace(categoryName)) return current ?? "";
            var list = new List<string>(SplitCategories(current));
            int idx = -1;
            for (int i = 0; i < list.Count; i++)
                if (string.Equals(list[i], categoryName, StringComparison.OrdinalIgnoreCase)) { idx = i; break; }
            if (idx >= 0) list.RemoveAt(idx);
            else list.Add(categoryName.Trim());
            return string.Join(", ", list.ToArray());
        }

        public static bool HasCategory(string categories, string categoryName)
        {
            if (string.IsNullOrWhiteSpace(categoryName)) return false;
            foreach (string c in SplitCategories(categories))
                if (string.Equals(c, categoryName, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        public static Color[] ColorsForCategories(string categories)
        {
            string[] names = SplitCategories(categories);
            if (names.Length == 0) return new Color[0];
            var colors = new Color[names.Length];
            for (int i = 0; i < names.Length; i++)
                colors[i] = ColorForCategoryName(names[i]);
            return colors;
        }

        public static Color ColorForCategory(string categories)
        {
            string[] names = SplitCategories(categories);
            if (names.Length == 0) return Color.FromArgb(180, 180, 180);
            return ColorForCategoryName(names[0]);
        }

        static Color ColorForCategoryName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return Color.FromArgb(180, 180, 180);
            string n = name.Trim().ToLowerInvariant();
            // Original palette: A red, B yellow, C green, D blue, Projects purple
            if (n.StartsWith("a") || n.Contains("сделать") || n.Contains("critical") || n.Contains("do now") || n.Contains("критич"))
                return Color.FromArgb(220, 60, 60);
            if (n.StartsWith("b") || n.Contains("plan") || n.Contains("стратег") || n.Contains("запланир") || n.Contains("schedule"))
                return Color.FromArgb(230, 200, 40);
            if (n.StartsWith("c") || n.Contains("delegat") || n.Contains("делег") || n.Contains("контроль"))
                return Color.FromArgb(60, 160, 70);
            if (n.StartsWith("d") || n.Contains("postpone") || n.Contains("отлож") || n.Contains("исключ"))
                return Color.FromArgb(40, 120, 200);
            if (n.Contains("проект") || n.Contains("project"))
                return Color.FromArgb(140, 80, 180);
            int hash = name.GetHashCode();
            return Color.FromArgb(80 + (hash & 0x7F), 80 + ((hash >> 8) & 0x7F), 80 + ((hash >> 16) & 0x7F));
        }
    }
}
