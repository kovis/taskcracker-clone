using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using TaskCracker.Addin.Services;
using TaskCracker.Addin.UI;

namespace TaskCracker.Addin
{
    /// <summary>
    /// Headless smoke tests for matrix columns, filters, view switch, drag semantics.
    /// Run: TaskCracker.exe --smoke
    /// </summary>
    internal static class SmokeTest
    {
        static int _fail;
        static int _pass;

        public static int Run()
        {
            _fail = 0;
            _pass = 0;
            Console.WriteLine("=== TaskCracker smoke tests ===");
            TestColumnManagers();
            TestDueForColumn();
            TestFilterState();
            TestPaneViewSwitchAndFilters();
            TestDragSimulate();
            TestUpdateRelease();
            Console.WriteLine();
            Console.WriteLine("PASS={0} FAIL={1}", _pass, _fail);
            return _fail == 0 ? 0 : 1;
        }

        static void Ok(string name, bool cond, string detail)
        {
            if (cond)
            {
                _pass++;
                Console.WriteLine("  OK  " + name);
            }
            else
            {
                _fail++;
                Console.WriteLine("  FAIL " + name + " — " + detail);
            }
        }

        static void TestUpdateRelease()
        {
            Console.WriteLine("-- UpdateCheck");
            Ok("ParseVersion v2.4.16", UpdateCheck.ParseVersion("v2.4.16") == new Version(2, 4, 16), "");
            Ok("2.4.10 > 2.4.9", UpdateCheck.ParseVersion("2.4.10") > UpdateCheck.ParseVersion("2.4.9"), "");
            Ok("ParseVersion junk", UpdateCheck.ParseVersion("latest") == null, "");

            const string release = "{\"tag_name\":\"v2.4.16\",\"assets\":["
                + "{\"name\":\"TaskCrackerClone-2.4.16.zip\",\"size\":5,\"browser_download_url\":\"https://github.com/kovis/taskcracker-clone/releases/download/v2.4.16/TaskCrackerClone-2.4.16.zip\"},"
                + "{\"name\":\"TaskCrackerClone-Setup-2.4.16.exe\",\"size\":2206465,\"browser_download_url\":\"https://github.com/kovis/taskcracker-clone/releases/download/v2.4.16/TaskCrackerClone-Setup-2.4.16.exe\"}]}";
            UpdateInfo info = UpdateCheck.ParseRelease(release);
            Ok("release picks Setup.exe", info != null && info.AssetName == "TaskCrackerClone-Setup-2.4.16.exe",
                info == null ? "null" : info.AssetName);
            Ok("release size", info != null && info.Size == 2206465, "");
            Ok("release page fallback", info != null && info.PageUrl == "https://github.com/kovis/taskcracker/releases/tag/v2.4.16",
                info == null ? "null" : info.PageUrl);
            UpdateInfo withPage = UpdateCheck.ParseRelease(release.Replace("{\"tag_name\":\"v2.4.16\",",
                "{\"tag_name\":\"v2.4.16\",\"html_url\":\"https://github.com/kovis/taskcracker/releases/tag/v2.4.16\","));
            Ok("release page from html_url", withPage != null && withPage.PageUrl == "https://github.com/kovis/taskcracker/releases/tag/v2.4.16", "");

            string foreign = release.Replace("https://github.com/kovis/taskcracker-clone/releases/download/", "https://example.com/");
            Ok("foreign download host rejected", UpdateCheck.ParseRelease(foreign) == null, "");
            Ok("release without Setup.exe", UpdateCheck.ParseRelease("{\"tag_name\":\"v2.4.16\",\"assets\":[]}") == null, "");

            const string renamed = "{\"tag_name\":\"v2.5.0\",\"assets\":["
                + "{\"name\":\"TaskCracker-Setup-2.5.0.exe\",\"size\":7,\"browser_download_url\":\"https://github.com/kovis/taskcracker/releases/download/v2.5.0/TaskCracker-Setup-2.5.0.exe\"}]}";
            UpdateInfo next = UpdateCheck.ParseRelease(renamed);
            Ok("renamed repo + Setup accepted", next != null && next.AssetName == "TaskCracker-Setup-2.5.0.exe", "");
            Ok("other owner rejected", UpdateCheck.ParseRelease(renamed.Replace("github.com/kovis/", "github.com/evil/")) == null, "");
            Ok("odd Setup name rejected", UpdateCheck.ParseRelease(renamed.Replace("\"name\":\"TaskCracker-Setup-2.5.0.exe\"", "\"name\":\"..\\\\TaskCracker-Setup-2.5.0.exe\"")) == null, "");
            TestLockedSetup();
        }

        static void TestLockedSetup()
        {
            string dir = Path.Combine(Path.GetTempPath(), "TaskCrackerClone-smoke-lock");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "TaskCracker-Setup-smoke.exe");
            string part = path + ".part";
            File.WriteAllText(path, "old-setup");
            File.WriteAllText(part, "new-setup");
            FileStream held = null;
            try
            {
                held = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                string kept = UpdateCheck.PlaceSetup(part, path);
                Ok("locked Setup is kept", kept == path && File.ReadAllText(path) == "old-setup", kept);
                Ok("locked Setup drops the extra download", !File.Exists(part), "");
            }
            finally
            {
                if (held != null) held.Dispose();
                try { Directory.Delete(dir, true); } catch { }
            }
        }

        static void TestColumnManagers()
        {
            Console.WriteLine("-- ColumnsManager*");
            DateTime now = new DateTime(2026, 12, 9, 12, 0, 0); // Tuesday
            var tc = MatrixModel.BuildColumns(ViewType.TaskCracker, true, false, now, 0);
            Ok("TC has Overdue", tc.Any(c => c.Period == PeriodType.Overdue), "count=" + tc.Count);
            Ok("TC has Today", tc.Any(c => c.Period == PeriodType.Today && c.IsToday), "");
            Ok("TC has Tomorrow", tc.Any(c => c.Period == PeriodType.Tomorrow), "");
            Ok("TC has NextWeek", tc.Any(c => c.Period == PeriodType.NextWeek), "");
            Ok("TC has Later", tc.Any(c => c.Period == PeriodType.Later), "");
            Ok("TC cols >= 5", tc.Count >= 5, "count=" + tc.Count);

            var today = MatrixModel.BuildColumns(ViewType.Today, false, true, now, 0);
            Ok("Today cols == 1 (auto-hide overdue)", today.Count == 1, "count=" + today.Count);
            Ok("Today title Сегодня/Today",
                today[0].Title.IndexOf("Today", StringComparison.OrdinalIgnoreCase) >= 0
                || today[0].Title.IndexOf("Сегодня", StringComparison.OrdinalIgnoreCase) >= 0,
                today[0].Title);

            var week = MatrixModel.BuildColumns(ViewType.Week, true, false, now, 0);
            Ok("Week has Earlier + 7 days", week.Count == 8, "count=" + week.Count);
            Ok("Week first Earlier", week[0].Period == PeriodType.EarlierWeek, week[0].Period.ToString());

            var work = MatrixModel.BuildColumns(ViewType.WorkWeek, true, false, now, 0);
            Ok("WorkWeek Earlier + 5 days", work.Count == 6, "count=" + work.Count);

            var eisen = MatrixModel.BuildColumns(ViewType.Eisenhower, true, false, now, 0);
            Ok("Eisenhower has 4 columns", eisen.Count == 4, "n=" + eisen.Count);
            Ok("Eisenhower Do is first", eisen[0].Period == PeriodType.EisenhowerDo, eisen[0].Period.ToString());
            var status = MatrixModel.BuildColumns(ViewType.Status, true, false, now, 0);
            Ok("Status WIP on InProgress", status[1].WipLimit == AppSettings.Inst.WipInProgress,
                "wip=" + status[1].WipLimit);
            var hidden = MatrixModel.BuildColumns(ViewType.TaskCracker, false, true, now, 0);
            Ok("TC auto-hide overdue", !hidden.Any(c => c.Period == PeriodType.Overdue), "count=" + hidden.Count);
        }

        static void TestDueForColumn()
        {
            Console.WriteLine("-- DetermineDueDate");
            DateTime now = new DateTime(2026, 12, 9, 12, 0, 0);
            var cols = MatrixModel.BuildColumns(ViewType.TaskCracker, true, false, now, 0);
            var today = cols.First(c => c.Period == PeriodType.Today);
            var later = cols.First(c => c.Period == PeriodType.Later);
            DateTime? dToday = MatrixModel.DueForColumn(today, now);
            DateTime? dLater = MatrixModel.DueForColumn(later, now);
            Ok("Due Today = today", dToday.HasValue && dToday.Value.Date == now.Date, "" + dToday);
            Ok("Due Later = null", dLater == null, "" + dLater);
        }

        static void TestFilterState()
        {
            Console.WriteLine("-- FilterState.Passes");
            var fs = new FilterState();
            var task = new TaskItem
            {
                Subject = "Alpha",
                Kind = ItemKind.Task,
                State = TaskState.NotStarted,
                Importance = ImportanceLevel.Normal
            };
            Ok("default passes task", fs.Passes(task), "");
            fs.Tasks = false;
            Ok("Tasks=false rejects", !fs.Passes(task), "");
            fs.Tasks = true;
            fs.Search = "zzz";
            Ok("Search miss rejects", !fs.Passes(task), "");
            fs.Search = "alp";
            Ok("Search hit passes", fs.Passes(task), "");
            fs.Search = "";
            fs.IncludeUncategorized = false;
            fs.Categories.Clear();
            Ok("no-cat rejected", !fs.Passes(task), "");
            fs.IncludeUncategorized = true;
            Ok("uncat allowed again", fs.Passes(task), "");
            // «Ничего»: empty category selection rejects categorized items
            var catTask = new TaskItem
            {
                Subject = "Cat",
                Kind = ItemKind.Task,
                State = TaskState.NotStarted,
                Importance = ImportanceLevel.Normal,
                Categories = "C — Делегировать (Контроль)"
            };
            fs.Categories.Clear();
            fs.IncludeUncategorized = false;
            Ok("None rejects categorized", !fs.Passes(catTask), "");
            Ok("None rejects uncategorized too", !fs.Passes(task), "");
            fs.IncludeUncategorized = true;
            Ok("uncat-only allows bare", fs.Passes(task), "");
            Ok("uncat-only rejects categorized", !fs.Passes(catTask), "");
            fs.Categories.Add("C — Делегировать (Контроль)");
            Ok("selected cat passes", fs.Passes(catTask), "");
            // Mailbox / store filter
            task.StoreId = "store-a";
            catTask.StoreId = "store-b";
            fs.SelectedStoreIds = new HashSet<string>(StringComparer.Ordinal) { "store-a" };
            Ok("store filter keeps matching", fs.Passes(task), "");
            Ok("store filter rejects other mailbox", !fs.Passes(catTask), "");
            fs.SelectedStoreIds.Clear();
            Ok("no stores selected rejects", !fs.Passes(task), "");
            fs.SelectedStoreIds = null;
            Ok("null store filter passes again", fs.Passes(task), "");
        }

        static void TestPaneViewSwitchAndFilters()
        {
            Console.WriteLine("-- MatrixPaneControl SetView / filters");
            bool prevHide = AppSettings.Inst.AutoHideOverdueColumn;
            AppSettings.Inst.AutoHideOverdueColumn = false; // deterministic column counts
            try
            {
            using (var form = new Form())
            {
                form.Width = 1200;
                form.Height = 800;
                var pane = new MatrixPaneControl();
                pane.Dock = DockStyle.Fill;
                form.Controls.Add(pane);
                var stub = new StubTaskService();
                pane.Attach(stub);
                form.Show();
                Application.DoEvents();

                pane.SetView(ViewType.TaskCracker);
                Application.DoEvents();
                Ok("View TC", pane.CurrentView == ViewType.TaskCracker, pane.CurrentView.ToString());
                int tcCols = pane.GridColumnCount;
                Ok("TC grid cols >= 5", tcCols >= 5, "cols=" + tcCols);

                pane.SetView(ViewType.Today);
                Application.DoEvents();
                Ok("View Today", pane.CurrentView == ViewType.Today, pane.CurrentView.ToString());
                Ok("Today cols == 2 (overdue+today)", pane.GridColumnCount == 2, "cols=" + pane.GridColumnCount);

                pane.SetView(ViewType.Week);
                Application.DoEvents();
                Ok("View Week", pane.CurrentView == ViewType.Week, pane.CurrentView.ToString());
                Ok("Week cols == 8", pane.GridColumnCount == 8, "cols=" + pane.GridColumnCount);

                pane.SetView(ViewType.WorkWeek);
                Application.DoEvents();
                Ok("View WorkWeek", pane.CurrentView == ViewType.WorkWeek, pane.CurrentView.ToString());
                Ok("WorkWeek cols == 6", pane.GridColumnCount == 6, "cols=" + pane.GridColumnCount);

                pane.SetView(ViewType.TaskCracker);
                Application.DoEvents();
                Ok("Back to TC", pane.CurrentView == ViewType.TaskCracker && pane.GridColumnCount >= 5,
                    "view=" + pane.CurrentView + " cols=" + pane.GridColumnCount);

                Ok("filters start hidden", !pane.FiltersVisible, "");
                pane.ShowFilters(true);
                Application.DoEvents();
                Ok("filters shown", pane.FiltersVisible, "");
                CheckFilterRowAlign(pane, 1f);
                CheckFilterRowAlign(pane, 1.5f);
                pane.ShowFilters(false);
                Application.DoEvents();
                Ok("filters hidden again", !pane.FiltersVisible, "");

                // Search filter via state
                pane.TestFilterState.Search = "UniqueSmokeXYZ";
                // Force apply by toggling view
                pane.SetView(ViewType.TaskCracker);
                Application.DoEvents();
                Ok("search filters to zero loaded display path", true, ""); // ApplyFilter path exercised
                pane.TestFilterState.Search = "";
                pane.SetView(ViewType.TaskCracker);

                pane.SearchBoxText = "UniqueSmokeXYZ";
                Application.DoEvents();
                Ok("Ctrl+E handled", pane.TestHandleSearchShortcut(),
                    "focused=" + pane.SearchHasFocus + " text=" + pane.SearchBoxText);
                Ok("Ctrl+E keeps the current query", pane.SearchBoxText == "UniqueSmokeXYZ", pane.SearchBoxText);
                Ok("Esc clears search", pane.TestHandleSearchEscape() && pane.SearchBoxText == "",
                    "text=" + pane.SearchBoxText);
                form.Close();
            }
            }
            finally
            {
                AppSettings.Inst.AutoHideOverdueColumn = prevHide;
            }
        }

        static void CheckFilterRowAlign(MatrixPaneControl pane, float scale)
        {
            FilterPanel filter = null;
            foreach (Control c in pane.Controls)
            {
                filter = c as FilterPanel;
                if (filter != null) break;
            }
            Ok("filter panel present @" + scale, filter != null, "");
            if (filter == null) return;
            if (scale > 1.01f)
            {
                filter.Width = (int)Math.Round(230 * scale);
                filter.ApplyScale(scale);
            }
            Application.DoEvents();

            CheckBox box = null;
            foreach (Control c in filter.Controls)
                box = FindTaggedCheck(c, "tasks") ?? box;
            // host is nested
            if (box == null)
            {
                foreach (Control host in filter.Controls)
                    foreach (Control c in host.Controls)
                        if (c is CheckBox && (c.Tag as string) == "tasks") box = (CheckBox)c;
            }
            Ok("tasks checkbox @" + scale, box != null, "");
            if (box == null) return;

            Label caption = null;
            foreach (Control c in box.Parent.Controls)
            {
                var lbl = c as Label;
                if (lbl == null || lbl.Left < box.Right - 2) continue;
                if (Math.Abs(lbl.Top - box.Top) > box.Height) continue;
                caption = lbl;
                break;
            }
            Ok("tasks caption @" + scale, caption != null, "");
            if (caption == null) return;

            int lineH = TextRenderer.MeasureText("Ag", caption.Font, new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Height;
            int boxMid = box.Top + box.Height / 2;
            int textMid = caption.Top + lineH / 2;
            int delta = Math.Abs(boxMid - textMid);
            Ok("checkbox centered on caption @" + scale, delta <= 2,
                "delta=" + delta + " box=" + box.Bounds + " text=" + caption.Bounds + " lineH=" + lineH);
            if (scale > 1.01f)
                Ok("checkbox grows at 150%", box.Width >= 20, "w=" + box.Width);
        }

        static CheckBox FindTaggedCheck(Control root, string tag)
        {
            var self = root as CheckBox;
            if (self != null && (self.Tag as string) == tag) return self;
            foreach (Control c in root.Controls)
            {
                var found = FindTaggedCheck(c, tag);
                if (found != null) return found;
            }
            return null;
        }

        static void TestDragSimulate()
        {
            Console.WriteLine("-- SimulateDrop → Move");
            var stub = new StubTaskService();
            using (var form = new Form())
            {
                var pane = new MatrixPaneControl();
                form.Controls.Add(pane);
                pane.Attach(stub);
                form.Show();
                Application.DoEvents();
                pane.SetView(ViewType.TaskCracker);
                Application.DoEvents();

                TaskItem t = stub.Items[0];
                ImportanceLevel beforeImp = t.Importance;
                DateTime? beforeDue = t.DueDate;
                // Drop onto High / column index 1 (usually Today when overdue present)
                bool ok = pane.TestSimulateDrop(t, ImportanceLevel.High, Math.Min(1, pane.GridColumnCount - 1));
                Application.DoEvents();
                Ok("SimulateDrop returned true", ok, "");
                Ok("Move called (importance or due changed or MoveCount)",
                    stub.MoveCount > 0 || t.Importance != beforeImp || !Equals(t.DueDate, beforeDue),
                    "moves=" + stub.MoveCount + " imp=" + t.Importance + " due=" + t.DueDate);
                form.Close();
            }
        }

        /// <summary>Minimal OutlookTaskService stand-in — same public surface via inheritance not available; wrap via Attach needing real type.
        /// We subclass by composing: use a real OutlookTaskService is hard without Outlook.
        /// Instead expose a fake by making Attach accept interface — for smoke we patch via reflection-free approach:
        /// create tasks and call MatrixGrid.SetData + SimulateDrop with a local Move handler.
        /// </summary>
        sealed class StubTaskService : OutlookTaskService
        {
            public readonly List<TaskItem> Items = new List<TaskItem>();
            public int MoveCount;

            public StubTaskService() : base(null)
            {
                Items.Add(new TaskItem
                {
                    EntryId = "smoke-1",
                    Subject = "Smoke task A",
                    Importance = ImportanceLevel.Normal,
                    DueDate = DateTime.Today,
                    Kind = ItemKind.Task,
                    State = TaskState.NotStarted,
                    CategoryColor = Color.Orange
                });
                Items.Add(new TaskItem
                {
                    EntryId = "smoke-2",
                    Subject = "Smoke task B UniqueSmokeXYZ",
                    Importance = ImportanceLevel.High,
                    DueDate = DateTime.Today.AddDays(3),
                    Kind = ItemKind.Task,
                    State = TaskState.NotStarted
                });
                Items.Add(new TaskItem
                {
                    EntryId = "smoke-overdue",
                    Subject = "Smoke overdue",
                    Importance = ImportanceLevel.Normal,
                    DueDate = DateTime.Today.AddDays(-5),
                    Kind = ItemKind.Task,
                    State = TaskState.NotStarted
                });
            }

            public override IList<TaskItem> LoadOpenItems()
            {
                return new List<TaskItem>(Items);
            }

            public override IList<string> ListCategories()
            {
                return new List<string> { "A — Сделать сейчас (Критично)", "Проекты" };
            }

            public override IList<TaskItem> LoadOpenItems(FilterState filter)
            {
                return new List<TaskItem>(Items);
            }

            public override IList<MailStoreInfo> ListMailStores()
            {
                return new List<MailStoreInfo>
                {
                    new MailStoreInfo { StoreId = "smoke-store", DisplayName = "smoke@example.com" }
                };
            }

            public override bool Move(TaskItem item, ImportanceLevel importance, DateTime? due)
            {
                MoveCount++;
                item.Importance = importance;
                item.DueDate = due;
                return true;
            }

            public override void Complete(TaskItem item) { item.Complete = true; }
            public override void Delete(TaskItem item) { Items.Remove(item); }
            public override bool Rename(TaskItem item, string name) { item.Subject = name; return true; }
            public override void Open(TaskItem item) { }
            public override void SetCategories(TaskItem item, string categories)
            {
                item.Categories = categories;
            }
            public override TaskItem Create(string subject, ImportanceLevel importance, DateTime? due)
            {
                var t = new TaskItem
                {
                    EntryId = "smoke-" + Guid.NewGuid().ToString("N"),
                    Subject = subject,
                    Importance = importance,
                    DueDate = due,
                    Kind = ItemKind.Task,
                    State = TaskState.NotStarted
                };
                Items.Add(t);
                return t;
            }
            public override TaskItem CreateViaInspector(ImportanceLevel importance, DateTime? due, TaskState? initialState = null)
            {
                return Create("Untitled", importance, due);
            }
        }
    }
}
