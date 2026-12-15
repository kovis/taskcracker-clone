using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace TaskCracker.Addin.Services
{
    public class OutlookTaskService
    {
        /// <summary>Original MAX_ITEMS_LIMIT when settings LimitItems is on.</summary>
        public const int DisplayedItemsCap = 251;

        readonly Outlook.Application _app;

        /// <summary>Wired by Connect to OutlookStoreWatch.Suspend/Resume.</summary>
        public Action SuspendWatch;
        public Action ResumeWatch;

        public OutlookTaskService(Outlook.Application app)
        {
            _app = app;
        }

        void WatchSuspended(Action body)
        {
            if (body == null) return;
            if (SuspendWatch != null) SuspendWatch();
            try { body(); }
            finally { if (ResumeWatch != null) ResumeWatch(); }
        }

        public virtual IList<string> ListCategories()
        {
            var list = new List<string>();
            Outlook.Categories cats = null;
            try
            {
                cats = _app.Session.Categories;
                if (cats == null) return list;
                for (int i = 1; i <= cats.Count; i++)
                {
                    Outlook.Category c = null;
                    try
                    {
                        c = cats[i];
                        if (c != null && !string.IsNullOrWhiteSpace(c.Name))
                            list.Add(c.Name);
                    }
                    finally { Release(c); }
                }
            }
            catch { }
            finally { Release(cats); }
            return list;
        }

        /// <summary>
        /// Ensure Outlook master categories include A–D (Eisenhower). Creates missing ones
        /// so drops stick to the quadrant even for users who never set up categories.
        /// </summary>
        public virtual void EnsureEisenhowerCategories()
        {
            if (_app == null) return;
            Outlook.Categories cats = null;
            try
            {
                cats = _app.Session.Categories;
                if (cats == null) return;
                EnsureOneAbcd(cats, 'A', I18n.CatA, Outlook.OlCategoryColor.olCategoryColorRed);
                EnsureOneAbcd(cats, 'B', I18n.CatB, Outlook.OlCategoryColor.olCategoryColorYellow);
                EnsureOneAbcd(cats, 'C', I18n.CatC, Outlook.OlCategoryColor.olCategoryColorGreen);
                EnsureOneAbcd(cats, 'D', I18n.CatD, Outlook.OlCategoryColor.olCategoryColorBlue);
                _categoryColorCache = null;
            }
            catch (Exception ex) { AddinLog.Error("EnsureEisenhowerCategories", ex); }
            finally { Release(cats); }
        }

        static void EnsureOneAbcd(Outlook.Categories cats, char letter, string fallbackName, Outlook.OlCategoryColor color)
        {
            if (cats == null || string.IsNullOrWhiteSpace(fallbackName)) return;
            for (int i = 1; i <= cats.Count; i++)
            {
                Outlook.Category existing = null;
                try
                {
                    existing = cats[i];
                    if (existing == null || string.IsNullOrWhiteSpace(existing.Name)) continue;
                    string t = existing.Name.Trim();
                    if (t.Length > 0 && char.ToUpperInvariant(t[0]) == letter)
                        return; // already have A/B/C/D*
                }
                finally { Release(existing); }
            }
            Outlook.Category created = null;
            try
            {
                created = cats.Add(fallbackName, color);
                AddinLog.Info("EnsureEisenhowerCategories added '" + fallbackName + "'");
            }
            catch (Exception ex) { AddinLog.Error("EnsureEisenhowerCategories Add " + letter, ex); }
            finally { Release(created); }
        }

        /// <summary>
        /// Mailboxes / data files for the «УЧЕТНЫЕ ЗАПИСИ» filter (original SwitchedOnStores).
        /// Prefer Account.SmtpAddress when the store is a delivery store; skip public folders.
        /// </summary>
        public virtual IList<MailStoreInfo> ListMailStores()
        {
            var list = new List<MailStoreInfo>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            var smtpByStore = new Dictionary<string, string>(StringComparer.Ordinal);
            try
            {
                Outlook.Accounts accounts = _app.Session.Accounts;
                if (accounts != null)
                {
                    for (int i = 1; i <= accounts.Count; i++)
                    {
                        Outlook.Account acc = null;
                        Outlook.Store delivery = null;
                        try
                        {
                            acc = accounts[i];
                            if (acc == null) continue;
                            string smtp = null;
                            try { smtp = acc.SmtpAddress; } catch { }
                            if (string.IsNullOrWhiteSpace(smtp))
                            {
                                try { smtp = acc.DisplayName; } catch { }
                            }
                            try { delivery = acc.DeliveryStore; } catch { }
                            if (delivery == null || string.IsNullOrWhiteSpace(smtp)) continue;
                            string sid = null;
                            try { sid = delivery.StoreID; } catch { }
                            if (!string.IsNullOrEmpty(sid) && !smtpByStore.ContainsKey(sid))
                                smtpByStore[sid] = smtp.Trim();
                        }
                        catch { }
                        finally
                        {
                            Release(delivery);
                            Release(acc);
                        }
                    }
                }
            }
            catch { }

            try
            {
                Outlook.Stores stores = _app.Session.Stores;
                if (stores == null) return list;
                for (int i = 1; i <= stores.Count; i++)
                {
                    Outlook.Store store = null;
                    try
                    {
                        store = stores[i];
                        if (store == null) continue;
                        try
                        {
                            // Public folders / shared PF roots are not personal mailboxes.
                            if (store.ExchangeStoreType == Outlook.OlExchangeStoreType.olExchangePublicFolder)
                                continue;
                        }
                        catch { }
                        string id = null;
                        try { id = store.StoreID; } catch { }
                        if (string.IsNullOrEmpty(id) || !seen.Add(id)) continue;

                        string name;
                        if (!smtpByStore.TryGetValue(id, out name) || string.IsNullOrWhiteSpace(name))
                        {
                            try { name = store.DisplayName; } catch { name = null; }
                        }
                        if (string.IsNullOrWhiteSpace(name)) name = "(Outlook)";
                        list.Add(new MailStoreInfo { StoreId = id, DisplayName = name.Trim() });
                    }
                    catch { }
                    finally { Release(store); }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("ListMailStores", ex);
            }

            if (list.Count == 0)
                list.Add(new MailStoreInfo { StoreId = "", DisplayName = "(Outlook)" });
            return list;
        }

        Dictionary<string, Color> _categoryColorCache;

        public Color ResolveCategoryColor(string categories)
        {
            if (string.IsNullOrWhiteSpace(categories))
                return MatrixModel.ColorForCategory(categories);
            string first = categories.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)[0].Trim();
            if (_categoryColorCache != null)
            {
                Color cached;
                if (_categoryColorCache.TryGetValue(first, out cached))
                    return cached;
            }
            Color resolved = MatrixModel.ColorForCategory(categories);
            Outlook.Categories cats = null;
            try
            {
                cats = _app.Session.Categories;
                if (cats != null)
                {
                    for (int i = 1; i <= cats.Count; i++)
                    {
                        Outlook.Category c = null;
                        try
                        {
                            c = cats[i];
                            if (c == null || !string.Equals(c.Name, first, StringComparison.OrdinalIgnoreCase))
                                continue;
                            resolved = OlCategoryColor(c.Color);
                            break;
                        }
                        finally { Release(c); }
                    }
                }
            }
            catch { }
            finally { Release(cats); }
            if (_categoryColorCache == null)
                _categoryColorCache = new Dictionary<string, Color>(StringComparer.OrdinalIgnoreCase);
            _categoryColorCache[first] = resolved;
            return resolved;
        }

        static Color OlCategoryColor(Outlook.OlCategoryColor color)
        {
            switch (color)
            {
                case Outlook.OlCategoryColor.olCategoryColorRed: return Color.FromArgb(220, 60, 60);
                case Outlook.OlCategoryColor.olCategoryColorOrange: return Color.FromArgb(230, 120, 40);
                case Outlook.OlCategoryColor.olCategoryColorPeach: return Color.FromArgb(255, 180, 120);
                case Outlook.OlCategoryColor.olCategoryColorYellow: return Color.FromArgb(230, 200, 40);
                case Outlook.OlCategoryColor.olCategoryColorGreen: return Color.FromArgb(60, 160, 70);
                case Outlook.OlCategoryColor.olCategoryColorTeal: return Color.FromArgb(40, 160, 160);
                case Outlook.OlCategoryColor.olCategoryColorOlive: return Color.FromArgb(140, 150, 50);
                case Outlook.OlCategoryColor.olCategoryColorBlue: return Color.FromArgb(40, 120, 200);
                case Outlook.OlCategoryColor.olCategoryColorPurple: return Color.FromArgb(140, 80, 180);
                case Outlook.OlCategoryColor.olCategoryColorMaroon: return Color.FromArgb(140, 40, 60);
                case Outlook.OlCategoryColor.olCategoryColorSteel: return Color.FromArgb(100, 120, 140);
                case Outlook.OlCategoryColor.olCategoryColorDarkSteel: return Color.FromArgb(70, 90, 110);
                case Outlook.OlCategoryColor.olCategoryColorGray: return Color.FromArgb(120, 120, 120);
                case Outlook.OlCategoryColor.olCategoryColorDarkGray: return Color.FromArgb(80, 80, 80);
                case Outlook.OlCategoryColor.olCategoryColorBlack: return Color.FromArgb(40, 40, 40);
                case Outlook.OlCategoryColor.olCategoryColorDarkRed: return Color.FromArgb(160, 30, 30);
                case Outlook.OlCategoryColor.olCategoryColorDarkOrange: return Color.FromArgb(180, 80, 20);
                case Outlook.OlCategoryColor.olCategoryColorDarkYellow: return Color.FromArgb(180, 150, 20);
                case Outlook.OlCategoryColor.olCategoryColorDarkGreen: return Color.FromArgb(30, 110, 50);
                case Outlook.OlCategoryColor.olCategoryColorDarkTeal: return Color.FromArgb(20, 110, 110);
                case Outlook.OlCategoryColor.olCategoryColorDarkOlive: return Color.FromArgb(90, 100, 30);
                case Outlook.OlCategoryColor.olCategoryColorDarkBlue: return Color.FromArgb(20, 70, 140);
                case Outlook.OlCategoryColor.olCategoryColorDarkPurple: return Color.FromArgb(90, 40, 130);
                case Outlook.OlCategoryColor.olCategoryColorDarkMaroon: return Color.FromArgb(100, 20, 40);
                default: return Color.FromArgb(180, 180, 180);
            }
        }

        public virtual IList<TaskItem> LoadOpenItems()
        {
            return LoadOpenItems(null);
        }

        public virtual IList<TaskItem> LoadOpenItems(FilterState filter)
        {
            var result = new List<TaskItem>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (_app == null)
            {
                AddinLog.Error("LoadOpenItems: Outlook Application is null", null);
                return result;
            }
            bool wantTasks = filter == null || filter.Tasks;
            bool wantMail = filter == null || filter.Mail;
            bool wantMeetings = filter != null && filter.Meetings;
            bool wantCompleted = filter != null && filter.Completed;
            _categoryColorCache = null; // rebuild colours for this load
            AddinLog.Info("LoadOpenItems want tasks=" + wantTasks + " mail=" + wantMail +
                " meet=" + wantMeetings + " completed=" + wantCompleted);
            int before;
            // Original walks all Stores (SwitchedOnStores) — not only the default mailbox.
            if (wantTasks)
            {
                before = result.Count;
                LoadTasksAllStores(result, seen, wantCompleted);
                AddinLog.Info("LoadTasks +" + (result.Count - before));
            }
            if (wantMail)
            {
                before = result.Count;
                LoadFlaggedMailAllStores(result, seen, wantCompleted);
                AddinLog.Info("LoadFlaggedMail +" + (result.Count - before));
            }
            if (wantMeetings)
            {
                before = result.Count;
                LoadMeetings(result);
                AddinLog.Info("LoadMeetings +" + (result.Count - before));
            }
            // Honor LimitItems (original MAX_ITEMS_LIMIT = 251)
            if (AppSettings.Inst.LimitItems && result.Count > DisplayedItemsCap)
            {
                AddinLog.Info("LimitItems truncating " + result.Count + " → " + DisplayedItemsCap);
                result.RemoveRange(DisplayedItemsCap, result.Count - DisplayedItemsCap);
            }
            return result;
        }

        // Back-compat for older call sites
        public IList<TaskItem> LoadOpenTasks()
        {
            return LoadOpenItems();
        }

        void LoadTasksAllStores(List<TaskItem> result, HashSet<string> seen, bool includeCompleted)
        {
            try
            {
                Outlook.Stores stores = _app.Session.Stores;
                if (stores != null)
                {
                    for (int i = 1; i <= stores.Count; i++)
                    {
                        Outlook.Store store = null;
                        try
                        {
                            store = stores[i];
                            Outlook.MAPIFolder tasksRoot = null;
                            try
                            {
                                tasksRoot = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderTasks);
                                LoadTasksFromFolder(tasksRoot, result, seen, true, includeCompleted);
                            }
                            catch
                            {
                                // Store may not expose a Tasks folder (e.g. archive-only)
                            }
                            finally { Release(tasksRoot); }
                        }
                        catch { }
                        finally { Release(store); }
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("LoadTasksAllStores", ex);
            }

            // Always also hit session default (covers profiles where Stores enum is incomplete)
            Outlook.MAPIFolder def = null;
            try
            {
                def = _app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderTasks);
                LoadTasksFromFolder(def, result, seen, true, includeCompleted);
            }
            catch { }
            finally { Release(def); }
        }

        void LoadTasksFromFolder(Outlook.MAPIFolder folder, List<TaskItem> result, HashSet<string> seen, bool recurse, bool includeCompleted)
        {
            if (folder == null) return;
            Outlook.Items items = null;
            Outlook.Items filtered = null;
            Outlook.Items completed = null;
            try
            {
                items = folder.Items;
                try { items.IncludeRecurrences = true; } catch { }
                try
                {
                    filtered = items.Restrict("[Complete] = false");
                    foreach (object raw in filtered)
                    {
                        try
                        {
                            TaskItem mapped = MapTask(raw as Outlook.TaskItem);
                            AddUnique(result, seen, mapped);
                        }
                        catch { }
                        finally { Release(raw); }
                    }
                }
                catch
                {
                    // Restrict failed — scan Items and skip completed
                    foreach (object raw in items)
                    {
                        try
                        {
                            Outlook.TaskItem t = raw as Outlook.TaskItem;
                            if (t == null || t.Complete) continue;
                            AddUnique(result, seen, MapTask(t));
                        }
                        catch { }
                        finally { Release(raw); }
                    }
                }

                if (includeCompleted)
                {
                    DateTime? since = AppSettings.Inst.CompletedSinceUtc;
                    try
                    {
                        if (since.HasValue)
                        {
                            string sinceJet = since.Value.ToString("MM/dd/yyyy HH:mm", CultureInfo.InvariantCulture);
                            completed = items.Restrict("[Complete] = true AND [DateCompleted] >= '" + sinceJet + "'");
                        }
                        else
                        {
                            completed = items.Restrict("[Complete] = true");
                        }
                        int n = 0;
                        int cap = since.HasValue ? 500 : 1500;
                        foreach (object raw in completed)
                        {
                            if (n++ > cap) { Release(raw); break; }
                            try
                            {
                                AddUnique(result, seen, MapTask(raw as Outlook.TaskItem));
                            }
                            catch { }
                            finally { Release(raw); }
                        }
                    }
                    catch
                    {
                        try
                        {
                            int n = 0;
                            foreach (object raw in items)
                            {
                                if (n++ > 800) { Release(raw); break; }
                                try
                                {
                                    Outlook.TaskItem t = raw as Outlook.TaskItem;
                                    if (t == null || !t.Complete) continue;
                                    if (since.HasValue)
                                    {
                                        try
                                        {
                                            DateTime doneAt = t.DateCompleted;
                                            if (!MatrixModel.IsOutlookNoDate(doneAt) && doneAt < since.Value)
                                                continue;
                                        }
                                        catch { }
                                    }
                                    AddUnique(result, seen, MapTask(t));
                                }
                                catch { }
                                finally { Release(raw); }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("LoadTasksFromFolder", ex);
            }
            finally
            {
                Release(completed);
                Release(filtered);
                Release(items);
            }

            if (!recurse) return;
            Outlook.Folders kids = null;
            try
            {
                kids = folder.Folders;
                if (kids == null) return;
                for (int i = 1; i <= kids.Count; i++)
                {
                    Outlook.MAPIFolder sub = null;
                    try
                    {
                        sub = kids[i];
                        // Only descend into task-type folders
                        if (sub.DefaultItemType == Outlook.OlItemType.olTaskItem)
                            LoadTasksFromFolder(sub, result, seen, true, includeCompleted);
                    }
                    catch { }
                    finally { Release(sub); }
                }
            }
            catch { }
            finally { Release(kids); }
        }

        void LoadFlaggedMailAllStores(List<TaskItem> result, HashSet<string> seen, bool includeCompleted)
        {
            try
            {
                Outlook.Stores stores = _app.Session.Stores;
                if (stores != null)
                {
                    for (int i = 1; i <= stores.Count; i++)
                    {
                        Outlook.Store store = null;
                        try
                        {
                            store = stores[i];
                            Outlook.MAPIFolder inbox = null;
                            try
                            {
                                inbox = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                                LoadFlaggedMailFromFolder(inbox, result, seen, includeCompleted);
                            }
                            catch { }
                            finally { Release(inbox); }

                            // Unified To-Do search folder when available (Outlook 2010+)
                            try
                            {
                                Outlook.MAPIFolder todo = store.GetDefaultFolder((Outlook.OlDefaultFolders)28); // olFolderToDo
                                LoadFlaggedMailFromFolder(todo, result, seen, includeCompleted);
                                Release(todo);
                            }
                            catch { }
                        }
                        catch { }
                        finally { Release(store); }
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("LoadFlaggedMailAllStores", ex);
            }

            Outlook.MAPIFolder defInbox = null;
            try
            {
                defInbox = _app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                LoadFlaggedMailFromFolder(defInbox, result, seen, includeCompleted);
            }
            catch { }
            finally { Release(defInbox); }
        }

        void LoadFlaggedMailFromFolder(Outlook.MAPIFolder folder, List<TaskItem> result, HashSet<string> seen, bool includeCompleted)
        {
            if (folder == null) return;
            Outlook.Items items = null;
            Outlook.Items filtered = null;
            try
            {
                items = folder.Items;
                try
                {
                    // FlagStatus <> 0 (not olNoFlag) — includes flagged mail / for-follow-up
                    filtered = items.Restrict("[FlagStatus] <> 0");
                    int count = 0;
                    foreach (object raw in filtered)
                    {
                        if (count++ > 800) { Release(raw); break; }
                        try
                        {
                            Outlook.MailItem mail = raw as Outlook.MailItem;
                            if (mail == null) continue;
                            bool done = mail.FlagStatus == Outlook.OlFlagStatus.olFlagComplete;
                            if (done && !includeCompleted) continue;
                            if (done && includeCompleted && !MailCompletedInLookback(mail)) continue;
                            if (!done && mail.FlagStatus == Outlook.OlFlagStatus.olNoFlag) continue;
                            AddUnique(result, seen, MapMail(mail));
                        }
                        catch { }
                        finally { Release(raw); }
                    }
                }
                catch
                {
                    // DASL / FlagStatus restrict failed — scan recent items
                    try { items.Sort("[ReceivedTime]", true); } catch { }
                    int n = 0;
                    foreach (object raw in items)
                    {
                        if (n++ > 500) { Release(raw); break; }
                        try
                        {
                            Outlook.MailItem mail = raw as Outlook.MailItem;
                            if (mail == null) continue;
                            bool done = false;
                            try { done = mail.FlagStatus == Outlook.OlFlagStatus.olFlagComplete; } catch { }
                            if (done && !includeCompleted) continue;
                            if (done && includeCompleted)
                            {
                                if (!MailCompletedInLookback(mail)) continue;
                                AddUnique(result, seen, MapMail(mail));
                                continue;
                            }
                            bool flagged = false;
                            try { flagged = mail.FlagStatus != Outlook.OlFlagStatus.olNoFlag || mail.IsMarkedAsTask; } catch { }
                            if (!flagged) continue;
                            AddUnique(result, seen, MapMail(mail));
                        }
                        catch { }
                        finally { Release(raw); }
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("LoadFlaggedMailFromFolder", ex);
            }
            finally
            {
                Release(filtered);
                Release(items);
            }
        }

        static void AddUnique(List<TaskItem> result, HashSet<string> seen, TaskItem item)
        {
            if (item == null) return;
            string id = item.EntryId ?? "";
            if (id.Length > 0)
            {
                if (!seen.Add(id)) return;
            }
            result.Add(item);
        }

        static bool MailCompletedInLookback(Outlook.MailItem mail)
        {
            DateTime? since = AppSettings.Inst.CompletedSinceUtc;
            if (!since.HasValue) return true;
            try
            {
                dynamic d = mail;
                object v = d.TaskCompletedDate;
                if (v is DateTime)
                {
                    DateTime dt = (DateTime)v;
                    if (!MatrixModel.IsOutlookNoDate(dt) && dt < since.Value) return false;
                }
            }
            catch { }
            return true;
        }

        void LoadMeetings(List<TaskItem> result)
        {
            Outlook.MAPIFolder cal = null;
            Outlook.Items items = null;
            try
            {
                cal = _app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
                items = cal.Items;
                items.IncludeRecurrences = true;
                items.Sort("[Start]");
                DateTime from = DateTime.Today.AddDays(-7);
                DateTime to = DateTime.Today.AddDays(21);
                string filter = "[Start] >= '" + from.ToString("g") + "' AND [Start] <= '" + to.ToString("g") + "'";
                Outlook.Items filtered = null;
                try
                {
                    filtered = items.Restrict(filter);
                    int n = 0;
                    foreach (object raw in filtered)
                    {
                        if (n++ > 200) { Release(raw); break; }
                        try
                        {
                            Outlook.AppointmentItem appt = raw as Outlook.AppointmentItem;
                            TaskItem mapped = MapMeeting(appt);
                            if (mapped != null) result.Add(mapped);
                        }
                        finally { Release(raw); }
                    }
                }
                finally
                {
                    Release(filtered);
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("LoadMeetings", ex);
            }
            finally
            {
                Release(items);
                Release(cal);
            }
        }

        TaskItem MapTask(Outlook.TaskItem task)
        {
            if (task == null) return null;
            try
            {
                DateTime? due = MatrixModel.NormalizeDue(task.DueDate);
                ImportanceLevel imp = MapImportance(task.Importance);
                TaskState state = TaskState.NotStarted;
                switch (task.Status)
                {
                    case Outlook.OlTaskStatus.olTaskInProgress: state = TaskState.InProgress; break;
                    case Outlook.OlTaskStatus.olTaskWaiting: state = TaskState.Waiting; break;
                    case Outlook.OlTaskStatus.olTaskDeferred: state = TaskState.Deferred; break;
                    case Outlook.OlTaskStatus.olTaskComplete: state = TaskState.Completed; break;
                }
                bool delegated = false;
                try { delegated = !string.IsNullOrEmpty(task.Owner) && task.DelegationState != Outlook.OlTaskDelegationState.olTaskNotDelegated; } catch { }
                string cats = task.Categories ?? "";
                bool recurring = false;
                try { recurring = task.IsRecurring; } catch { }
                var mapped = new TaskItem
                {
                    EntryId = task.EntryID,
                    StoreId = TryStoreId(task),
                    Subject = task.Subject ?? "",
                    Importance = imp,
                    DueDate = due,
                    Complete = task.Complete,
                    Categories = cats,
                    CategoryColor = ResolveCategoryColor(cats),
                    PercentComplete = task.PercentComplete,
                    HasReminder = task.ReminderSet,
                    IsRecurring = recurring,
                    IsDelegated = delegated,
                    FolderName = SafeFolderName(task),
                    Kind = ItemKind.Task,
                    State = state
                    // Do not retain OutlookItem RCW — Resolve via EntryId/StoreId
                };
                ApplyWorkflowProps(mapped, task);
                return mapped;
            }
            catch { return null; }
        }

        TaskItem MapMail(Outlook.MailItem mail)
        {
            if (mail == null) return null;
            try
            {
                DateTime? due = null;
                try
                {
                    if (mail.IsMarkedAsTask && !MatrixModel.IsOutlookNoDate(mail.TaskDueDate))
                        due = MatrixModel.NormalizeDue(mail.TaskDueDate);
                    else if (!MatrixModel.IsOutlookNoDate(mail.FlagDueBy))
                        due = MatrixModel.NormalizeDue(mail.FlagDueBy);
                }
                catch { }
                ImportanceLevel imp = MapImportance(mail.Importance);
                string cats = mail.Categories ?? "";
                bool done = false;
                try { done = mail.FlagStatus == Outlook.OlFlagStatus.olFlagComplete; } catch { }
                TaskState state = done ? TaskState.Completed : TaskState.NotStarted;
                if (!done)
                {
                    // MailItem.TaskStatus — late-bound (missing from some Outlook PIAs)
                    Outlook.OlTaskStatus? ol = TryGetMailTaskStatus(mail);
                    if (ol.HasValue)
                    {
                        switch (ol.Value)
                        {
                            case Outlook.OlTaskStatus.olTaskInProgress: state = TaskState.InProgress; break;
                            case Outlook.OlTaskStatus.olTaskWaiting: state = TaskState.Waiting; break;
                            case Outlook.OlTaskStatus.olTaskDeferred: state = TaskState.Deferred; break;
                            case Outlook.OlTaskStatus.olTaskComplete:
                                state = TaskState.Completed;
                                done = true;
                                break;
                            default: state = TaskState.NotStarted; break;
                        }
                    }
                }
                var mapped = new TaskItem
                {
                    EntryId = mail.EntryID,
                    StoreId = TryStoreId(mail),
                    Subject = mail.Subject ?? "",
                    Importance = imp,
                    DueDate = due,
                    Complete = done,
                    Categories = cats,
                    CategoryColor = ResolveCategoryColor(cats),
                    PercentComplete = done ? 100 : 0,
                    HasReminder = mail.ReminderSet,
                    IsRecurring = false,
                    IsDelegated = false,
                    FolderName = SafeFolderName(mail),
                    Kind = ItemKind.Mail,
                    State = state
                };
                ApplyWorkflowProps(mapped, mail);
                return mapped;
            }
            catch { return null; }
        }

        TaskItem MapMeeting(Outlook.AppointmentItem appt)
        {
            if (appt == null) return null;
            try
            {
                DateTime? due = MatrixModel.NormalizeDue(appt.Start);
                ImportanceLevel imp = MapImportance(appt.Importance);
                string cats = appt.Categories ?? "";
                return new TaskItem
                {
                    EntryId = appt.EntryID,
                    StoreId = TryStoreId(appt),
                    Subject = appt.Subject ?? "",
                    Importance = imp,
                    DueDate = due,
                    Complete = false,
                    Categories = cats,
                    CategoryColor = ResolveCategoryColor(cats),
                    PercentComplete = 0,
                    HasReminder = appt.ReminderSet,
                    IsRecurring = appt.IsRecurring,
                    IsDelegated = false,
                    FolderName = SafeFolderName(appt),
                    Kind = ItemKind.Meeting,
                    State = TaskState.NotStarted
                };
            }
            catch { return null; }
        }

        static ImportanceLevel MapImportance(Outlook.OlImportance imp)
        {
            if (imp == Outlook.OlImportance.olImportanceHigh) return ImportanceLevel.High;
            if (imp == Outlook.OlImportance.olImportanceLow) return ImportanceLevel.Low;
            return ImportanceLevel.Normal;
        }

        static string TryStoreId(object item)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                dynamic dyn = item;
                folder = dyn.Parent as Outlook.MAPIFolder;
                if (folder != null) return folder.StoreID;
            }
            catch { }
            finally { Release(folder); }
            return null;
        }

        static string SafeFolderName(object item)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                dynamic dyn = item;
                folder = dyn.Parent as Outlook.MAPIFolder;
                if (folder != null) return folder.Name ?? "";
            }
            catch { }
            finally { Release(folder); }
            return "";
        }

        const string PropMit = "TC.MIT";
        const string PropAskAfter = "TC.AskAfter";
        const string PropSort = "TC.Sort";

        static void ApplyWorkflowProps(TaskItem mapped, object outlookItem)
        {
            if (mapped == null || outlookItem == null) return;
            try
            {
                string mit = GetUserPropText(outlookItem, PropMit);
                mapped.IsMit = string.Equals(mit, "1", StringComparison.Ordinal);
            }
            catch { }
            try
            {
                DateTime? ask = GetUserPropDate(outlookItem, PropAskAfter);
                mapped.AskAfter = ask;
            }
            catch { }
            try
            {
                string sort = GetUserPropText(outlookItem, PropSort);
                int n;
                if (!string.IsNullOrEmpty(sort) && int.TryParse(sort, NumberStyles.Integer, CultureInfo.InvariantCulture, out n))
                    mapped.SortOrder = n;
            }
            catch { }
        }

        /// <summary>Persist manual order inside a matrix cell (original drag reorder).</summary>
        public virtual void ApplySortOrder(IList<TaskItem> ordered)
        {
            if (ordered == null) return;
            WatchSuspended(() =>
            {
                for (int i = 0; i < ordered.Count; i++)
                {
                    TaskItem item = ordered[i];
                    if (item == null) continue;
                    int order = (i + 1) * 10;
                    item.SortOrder = order;
                    object raw = ResolveAny(item);
                    if (raw == null) continue;
                    try
                    {
                        SetUserPropText(raw, PropSort, order.ToString(CultureInfo.InvariantCulture));
                        ((dynamic)raw).Save();
                    }
                    catch (Exception ex) { AddinLog.Error("ApplySortOrder", ex); }
                    finally { Release(raw); }
                }
            });
        }

        public virtual void SetMit(TaskItem item, bool on)
        {
            WatchSuspended(() =>
            {
                object raw = ResolveAny(item);
                if (raw == null) return;
                try
                {
                    SetUserPropText(raw, PropMit, on ? "1" : "");
                    try { ((dynamic)raw).Save(); } catch { }
                    item.IsMit = on;
                }
                finally { Release(raw); }
            });
        }

        public virtual void SetAskAfter(TaskItem item, DateTime? date)
        {
            WatchSuspended(() =>
            {
                object raw = ResolveAny(item);
                if (raw == null) return;
                try
                {
                    if (date == null || MatrixModel.IsOutlookNoDate(date.Value))
                        SetUserPropText(raw, PropAskAfter, "");
                    else
                        SetUserPropDate(raw, PropAskAfter, date.Value.Date);
                    try { ((dynamic)raw).Save(); } catch { }
                    item.AskAfter = date.HasValue ? date.Value.Date : (DateTime?)null;
                }
                finally { Release(raw); }
            });
        }

        public virtual void Snooze(TaskItem item, DateTime newDue)
        {
            if (item == null) return;
            if (item.Kind == ItemKind.Meeting) return; // do not reschedule calendar events
            Move(item, item.Importance, newDue.Date);
        }

        object ResolveAny(TaskItem item)
        {
            if (item == null || string.IsNullOrEmpty(item.EntryId) || _app == null) return null;
            if (item.Kind == ItemKind.Task)
            {
                Outlook.TaskItem t = ResolveTaskFresh(item);
                if (t != null) return t;
            }
            try
            {
                return string.IsNullOrEmpty(item.StoreId)
                    ? _app.Session.GetItemFromID(item.EntryId)
                    : _app.Session.GetItemFromID(item.EntryId, item.StoreId);
            }
            catch { return null; }
        }

        static string GetUserPropText(object item, string name)
        {
            object props = null;
            object p = null;
            try
            {
                dynamic d = item;
                props = d.UserProperties;
                if (props == null) return null;
                p = ((dynamic)props).Find(name);
                if (p == null) return null;
                object v = ((dynamic)p).Value;
                return v == null ? null : Convert.ToString(v);
            }
            catch { return null; }
            finally
            {
                Release(p);
                Release(props);
            }
        }

        static DateTime? GetUserPropDate(object item, string name)
        {
            object props = null;
            object p = null;
            try
            {
                dynamic d = item;
                props = d.UserProperties;
                if (props == null) return null;
                p = ((dynamic)props).Find(name);
                if (p == null) return null;
                object v = ((dynamic)p).Value;
                if (v is DateTime) return MatrixModel.NormalizeDue((DateTime)v);
                DateTime parsed;
                if (DateTime.TryParse(Convert.ToString(v), CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed))
                    return parsed.Date;
            }
            catch { }
            finally
            {
                Release(p);
                Release(props);
            }
            return null;
        }

        static void SetUserPropText(object item, string name, string value)
        {
            object propsObj = null;
            object pObj = null;
            try
            {
                dynamic d = item;
                dynamic props = d.UserProperties;
                propsObj = props;
                dynamic p = props.Find(name);
                pObj = p;
                if (string.IsNullOrEmpty(value))
                {
                    if (p != null) try { p.Delete(); } catch { }
                    return;
                }
                if (p == null)
                {
                    p = props.Add(name, Outlook.OlUserPropertyType.olText, false, Type.Missing);
                    pObj = p;
                }
                p.Value = value;
            }
            finally
            {
                Release(pObj);
                Release(propsObj);
            }
        }

        static void SetUserPropDate(object item, string name, DateTime value)
        {
            object propsObj = null;
            object pObj = null;
            try
            {
                dynamic d = item;
                dynamic props = d.UserProperties;
                propsObj = props;
                dynamic p = props.Find(name);
                pObj = p;
                if (p == null)
                {
                    p = props.Add(name, Outlook.OlUserPropertyType.olDateTime, false, Type.Missing);
                    pObj = p;
                }
                p.Value = value.Date;
            }
            finally
            {
                Release(pObj);
                Release(propsObj);
            }
        }

        public virtual TaskItem Create(string subject, ImportanceLevel importance, DateTime? due)
        {
            Outlook.TaskItem task = (Outlook.TaskItem)_app.CreateItem(Outlook.OlItemType.olTaskItem);
            try
            {
                task.Subject = string.IsNullOrWhiteSpace(subject) ? I18n.T("Untitled", "Без названия") : subject.Trim();
                ApplyTask(task, importance, due);
                task.Save();
                return MapTask(task);
            }
            finally { Release(task); }
        }

        /// <summary>True when ActiveExplorer selection contains at least one MailItem.</summary>
        public virtual bool HasSelectedMail()
        {
            if (_app == null) return false;
            Outlook.Explorer explorer = null;
            Outlook.Selection selection = null;
            try
            {
                explorer = _app.ActiveExplorer();
                if (explorer == null) return false;
                selection = explorer.Selection;
                if (selection == null) return false;
                for (int i = 1; i <= selection.Count; i++)
                {
                    object raw = null;
                    try
                    {
                        raw = selection[i];
                        if (raw is Outlook.MailItem) return true;
                    }
                    catch { }
                    finally { Release(raw); }
                }
            }
            catch { }
            finally
            {
                Release(selection);
                Release(explorer);
            }
            return false;
        }

        /// <summary>
        /// Flag selected explorer mail as follow-up tasks (today / High / category A).
        /// Returns how many mail items were updated.
        /// </summary>
        public virtual int AddSelectedMailToMatrix()
        {
            return AddSelectedMailToMatrix(ImportanceLevel.High, MatrixModel.StartOfDay(DateTime.Now), 'A', null);
        }

        /// <summary>
        /// Flag selected mail into a matrix cell (importance, due, optional A–D category / status).
        /// Used by ribbon and by drag-drop from Outlook explorer onto the grid.
        /// </summary>
        public virtual int AddSelectedMailToMatrix(ImportanceLevel importance, DateTime? due, char abcdLetter, TaskState? state)
        {
            if (_app == null) return 0;
            Outlook.Explorer explorer = null;
            Outlook.Selection selection = null;
            int count = 0;
            try
            {
                explorer = _app.ActiveExplorer();
                if (explorer == null) return 0;
                selection = explorer.Selection;
                if (selection == null || selection.Count < 1) return 0;
                string cat = abcdLetter >= 'A' && abcdLetter <= 'D'
                    ? MatrixModel.FindAbcdCategoryName(ListCategories(), abcdLetter)
                    : null;
                Outlook.OlImportance olImp = Outlook.OlImportance.olImportanceNormal;
                if (importance == ImportanceLevel.High) olImp = Outlook.OlImportance.olImportanceHigh;
                else if (importance == ImportanceLevel.Low) olImp = Outlook.OlImportance.olImportanceLow;
                Outlook.OlMarkInterval mark = MarkIntervalForDue(due);

                for (int i = 1; i <= selection.Count; i++)
                {
                    object raw = null;
                    Outlook.MailItem mail = null;
                    try
                    {
                        raw = selection[i];
                        mail = raw as Outlook.MailItem;
                        if (mail == null) continue;
                        try { mail.MarkAsTask(mark); } catch { }
                        try
                        {
                            if (due.HasValue)
                                mail.TaskDueDate = MatrixModel.StartOfDay(due.Value);
                            else
                            {
                                try { mail.MarkAsTask(Outlook.OlMarkInterval.olMarkNoDate); } catch { }
                            }
                        }
                        catch { }
                        try { mail.Importance = olImp; } catch { }
                        if (!string.IsNullOrEmpty(cat))
                        {
                            try { mail.Categories = ReplaceAbcdCategory(mail.Categories, cat); }
                            catch { }
                        }
                        if (state.HasValue)
                        {
                            try { ApplyMailTaskState(mail, state.Value); }
                            catch { }
                        }
                        mail.Save();
                        count++;
                    }
                    catch (Exception ex)
                    {
                        AddinLog.Error("AddSelectedMailToMatrix item", ex);
                    }
                    finally
                    {
                        if (!ReferenceEquals(raw, mail)) Release(raw);
                        Release(mail);
                    }
                }
            }
            catch (Exception ex)
            {
                AddinLog.Error("AddSelectedMailToMatrix", ex);
            }
            finally
            {
                Release(selection);
                Release(explorer);
            }
            return count;
        }

        static Outlook.OlMarkInterval MarkIntervalForDue(DateTime? due)
        {
            if (!due.HasValue) return Outlook.OlMarkInterval.olMarkNoDate;
            DateTime today = MatrixModel.StartOfDay(DateTime.Now);
            DateTime d = MatrixModel.StartOfDay(due.Value);
            if (d <= today) return Outlook.OlMarkInterval.olMarkToday;
            if (d == today.AddDays(1)) return Outlook.OlMarkInterval.olMarkTomorrow;
            var w = MatrixModel.GetWeek(DateTime.Now, 0);
            if (d < w.NextWeekStart) return Outlook.OlMarkInterval.olMarkThisWeek;
            if (d < w.NextWeekEnd) return Outlook.OlMarkInterval.olMarkNextWeek;
            return Outlook.OlMarkInterval.olMarkNextWeek;
        }

        static void ApplyMailTaskState(Outlook.MailItem mail, TaskState state)
        {
            if (mail == null) return;
            switch (state)
            {
                case TaskState.Completed:
                    try { mail.FlagStatus = Outlook.OlFlagStatus.olFlagComplete; } catch { }
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskComplete);
                    break;
                case TaskState.InProgress:
                    try { mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked; } catch { }
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskInProgress);
                    break;
                case TaskState.Waiting:
                    try { mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked; } catch { }
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskWaiting);
                    break;
                case TaskState.Deferred:
                    try { mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked; } catch { }
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskDeferred);
                    break;
                default:
                    try { mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked; } catch { }
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskNotStarted);
                    break;
            }
        }

        static string ReplaceAbcdCategory(string current, string abcdCategory)
        {
            if (string.IsNullOrWhiteSpace(abcdCategory)) return current ?? "";
            var kept = new List<string>();
            foreach (string c in MatrixModel.SplitCategories(current))
            {
                char L = MatrixModel.AbcdLetter(c);
                if (L >= 'A' && L <= 'D') continue;
                kept.Add(c);
            }
            kept.Insert(0, abcdCategory.Trim());
            return string.Join(", ", kept.ToArray());
        }

        /// <summary>
        /// Original TaskCracker: open Outlook's native Task inspector (pre-filled importance / due / status).
        /// Modal Display — returns mapped item if user saved, otherwise null.
        /// </summary>
        public virtual TaskItem CreateViaInspector(ImportanceLevel importance, DateTime? due, TaskState? initialState = null)
        {
            Outlook.TaskItem task = (Outlook.TaskItem)_app.CreateItem(Outlook.OlItemType.olTaskItem);
            ApplyTask(task, importance, due);
            if (initialState.HasValue && initialState.Value != TaskState.NotStarted)
                ApplyOlTaskStatus(task, initialState.Value);
            // Unsaved inspector — same as File → New → Task / original "Создать задачу выше"
            try
            {
                task.Display(true);
                string id = null;
                try { id = task.EntryID; } catch { }
                if (string.IsNullOrEmpty(id)) return null;
                return MapTask(task);
            }
            catch
            {
                return null;
            }
            finally { Release(task); }
        }

        public virtual void Complete(TaskItem item)
        {
            WatchSuspended(() =>
            {
                object raw = ResolveAny(item);
                if (raw == null) return;
                try
                {
                    Outlook.TaskItem task = raw as Outlook.TaskItem;
                    if (task != null)
                    {
                        task.Complete = true;
                        task.PercentComplete = 100;
                        task.Status = Outlook.OlTaskStatus.olTaskComplete;
                        task.Save();
                        item.Complete = true;
                        item.PercentComplete = 100;
                        item.State = TaskState.Completed;
                        return;
                    }
                    Outlook.MailItem mail = raw as Outlook.MailItem;
                    if (mail == null) return;
                    try
                    {
                        mail.FlagStatus = Outlook.OlFlagStatus.olFlagComplete;
                        mail.Save();
                    }
                    catch
                    {
                        mail.MarkAsTask(Outlook.OlMarkInterval.olMarkComplete);
                        mail.Save();
                    }
                    item.Complete = true;
                    item.State = TaskState.Completed;
                    item.PercentComplete = 100;
                }
                finally { Release(raw); }
            });
        }

        public virtual void Delete(TaskItem item)
        {
            WatchSuspended(() =>
            {
                object obj = ResolveAny(item);
                if (obj == null) return;
                try { ((dynamic)obj).Delete(); }
                catch { }
                finally { Release(obj); }
            });
        }

        public virtual bool Rename(TaskItem item, string subject)
        {
            bool ok = false;
            WatchSuspended(() =>
            {
                object raw = ResolveAny(item);
                if (raw == null) return;
                try
                {
                    ((dynamic)raw).Subject = subject ?? "";
                    ((dynamic)raw).Save();
                    item.Subject = subject ?? "";
                    ok = true;
                }
                catch (Exception ex) { AddinLog.Error("Rename", ex); }
                finally { Release(raw); }
            });
            return ok;
        }

        public virtual void SetCategories(TaskItem item, string categories)
        {
            WatchSuspended(() =>
            {
                object obj = ResolveAny(item);
                if (obj == null) return;
                try
                {
                    dynamic dyn = obj;
                    dyn.Categories = categories ?? "";
                    dyn.Save();
                    item.Categories = categories ?? "";
                    item.CategoryColor = ResolveCategoryColor(item.Categories);
                }
                catch { }
                finally { Release(obj); }
            });
        }

        /// <summary>Returns false if the Outlook item could not be updated (caller should skip TC.Sort).</summary>
        public virtual bool Move(TaskItem item, ImportanceLevel importance, DateTime? due)
        {
            bool ok = false;
            WatchSuspended(() =>
            {
                object raw = ResolveAny(item);
                if (raw == null) return;
                try
                {
                    Outlook.TaskItem task = raw as Outlook.TaskItem;
                    if (task != null)
                    {
                        ApplyTask(task, importance, due);
                        task.Save();
                        item.Importance = importance;
                        item.DueDate = due;
                        ok = true;
                        return;
                    }
                    Outlook.MailItem mail = raw as Outlook.MailItem;
                    if (mail != null)
                    {
                        // Do NOT MarkAsTask(olMarkThisWeek) — that stamps Friday (end of work week)
                        // and often wins over a later TaskDueDate. Match AddSelectedMailToMatrix:
                        // mark with the interval for the target day, then set TaskDueDate explicitly.
                        // If already flagged, skip MarkAsTask so a same-column importance-only
                        // drag (Wed High → Wed Medium) keeps Wednesday.
                        try
                        {
                            if (due == null)
                            {
                                bool marked = false;
                                try { marked = mail.IsMarkedAsTask; } catch { }
                                if (!marked)
                                {
                                    try { mail.MarkAsTask(Outlook.OlMarkInterval.olMarkNoDate); }
                                    catch { }
                                }
                                mail.TaskDueDate = new DateTime(4501, 1, 1);
                            }
                            else
                            {
                                DateTime dueDay = MatrixModel.StartOfDay(due.Value);
                                bool marked = false;
                                try { marked = mail.IsMarkedAsTask; } catch { }
                                if (!marked)
                                {
                                    try { mail.MarkAsTask(MarkIntervalForDue(dueDay)); }
                                    catch { }
                                }
                                mail.TaskDueDate = dueDay;
                            }
                        }
                        catch (Exception ex) { AddinLog.Error("Move mail due", ex); }
                        // Importance after MarkAsTask — MarkAsTask can reset item props
                        try { mail.Importance = ToOl(importance); } catch { }
                        mail.Save();
                        item.Importance = importance;
                        item.DueDate = due;
                        ok = true;
                        return;
                    }
                    Outlook.AppointmentItem appt = raw as Outlook.AppointmentItem;
                    if (appt != null)
                    {
                        // Never rewrite calendar Start for matrix due/snooze — only importance
                        appt.Importance = ToOl(importance);
                        appt.Save();
                        item.Importance = importance;
                        ok = true;
                    }
                }
                catch (Exception ex) { AddinLog.Error("Move", ex); }
                finally { Release(raw); }
            });
            return ok;
        }

        /// <summary>
        /// Set Outlook task status — works for TaskItem and flagged MailItem (TaskStatus).
        /// Outlook ties Status ↔ PercentComplete ↔ Complete; wrong order reverts to NotStarted.
        /// </summary>
        public virtual bool SetState(TaskItem item, TaskState state)
        {
            if (item == null) return false;
            bool ok = false;
            WatchSuspended(() =>
            {
                Outlook.TaskItem task = ResolveTaskFresh(item);
                if (task != null)
                {
                    try
                    {
                        ApplyOlTaskStatus(task, state);
                        task.Save();
                        Outlook.OlTaskStatus saved = task.Status;
                        AddinLog.Info("SetState task '" + ShortSubj(item.Subject) + "' → " + state + " savedStatus=" + saved + " pct=" + task.PercentComplete);
                        item.State = MapOlTaskStatus(saved, task.Complete);
                        item.Complete = task.Complete;
                        item.PercentComplete = task.PercentComplete;
                        ok = true;
                    }
                    catch (Exception ex) { AddinLog.Error("SetState task", ex); }
                    finally { Release(task); }
                    return;
                }
                if (item.Kind == ItemKind.Task)
                {
                    AddinLog.Error("SetState: cannot resolve TaskItem " + ShortSubj(item.Subject), null);
                    return;
                }

                object rawMail = null;
                Outlook.MailItem mail = null;
                try
                {
                    if (!string.IsNullOrEmpty(item.EntryId))
                    {
                        rawMail = string.IsNullOrEmpty(item.StoreId)
                            ? _app.Session.GetItemFromID(item.EntryId)
                            : _app.Session.GetItemFromID(item.EntryId, item.StoreId);
                        mail = rawMail as Outlook.MailItem;
                        if (mail != null) rawMail = null; // ownership via mail
                    }
                }
                catch { }
                finally { Release(rawMail); }
                if (mail == null) return;
                try
                {
                    try
                    {
                        if (!mail.IsMarkedAsTask)
                            mail.MarkAsTask(Outlook.OlMarkInterval.olMarkNoDate);
                    }
                    catch { }
                    ApplyOlMailStatus(mail, state);
                    mail.Save();
                    Outlook.OlTaskStatus? got = TryGetMailTaskStatus(mail);
                    AddinLog.Info("SetState mail '" + ShortSubj(item.Subject) + "' → " + state + " savedStatus=" + got);
                    item.State = got.HasValue ? MapOlTaskStatus(got.Value, state == TaskState.Completed) : state;
                    item.Complete = state == TaskState.Completed || item.State == TaskState.Completed;
                    if (item.Complete) item.PercentComplete = 100;
                    ok = true;
                }
                catch (Exception ex) { AddinLog.Error("SetState mail", ex); }
                finally { Release(mail); }
            });
            return ok;
        }

        static TaskState MapOlTaskStatus(Outlook.OlTaskStatus ol, bool complete)
        {
            if (complete || ol == Outlook.OlTaskStatus.olTaskComplete) return TaskState.Completed;
            switch (ol)
            {
                case Outlook.OlTaskStatus.olTaskInProgress: return TaskState.InProgress;
                case Outlook.OlTaskStatus.olTaskWaiting: return TaskState.Waiting;
                case Outlook.OlTaskStatus.olTaskDeferred: return TaskState.Deferred;
                default: return TaskState.NotStarted;
            }
        }

        /// <summary>
        /// PidLidTaskStatus: InProgress requires 0&lt;PercentComplete&lt;100;
        /// NotStarted requires 0; Complete requires 100.
        /// Set Complete/PercentComplete first, Status last — otherwise Outlook reverts to NotStarted.
        /// </summary>
        static void ApplyOlTaskStatus(Outlook.TaskItem task, TaskState state)
        {
            switch (state)
            {
                case TaskState.InProgress:
                    if (task.Complete) task.Complete = false;
                    int pct = task.PercentComplete;
                    if (pct <= 0 || pct >= 100) task.PercentComplete = 25;
                    task.Status = Outlook.OlTaskStatus.olTaskInProgress;
                    break;
                case TaskState.Waiting:
                    if (task.Complete) task.Complete = false;
                    if (task.PercentComplete >= 100) task.PercentComplete = 50;
                    task.Status = Outlook.OlTaskStatus.olTaskWaiting;
                    break;
                case TaskState.Deferred:
                    if (task.Complete) task.Complete = false;
                    if (task.PercentComplete >= 100) task.PercentComplete = 0;
                    task.Status = Outlook.OlTaskStatus.olTaskDeferred;
                    break;
                case TaskState.Completed:
                    task.PercentComplete = 100;
                    task.Status = Outlook.OlTaskStatus.olTaskComplete;
                    task.Complete = true;
                    break;
                default:
                    if (task.Complete) task.Complete = false;
                    task.PercentComplete = 0;
                    task.Status = Outlook.OlTaskStatus.olTaskNotStarted;
                    break;
            }
        }

        static void ApplyOlMailStatus(Outlook.MailItem mail, TaskState state)
        {
            switch (state)
            {
                case TaskState.InProgress:
                    mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked;
                    TrySetMailTaskComplete(mail, false);
                    TrySetMailPercentComplete(mail, 25);
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskInProgress);
                    break;
                case TaskState.Waiting:
                    mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked;
                    TrySetMailTaskComplete(mail, false);
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskWaiting);
                    break;
                case TaskState.Deferred:
                    mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked;
                    TrySetMailTaskComplete(mail, false);
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskDeferred);
                    break;
                case TaskState.Completed:
                    TrySetMailPercentComplete(mail, 100);
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskComplete);
                    mail.FlagStatus = Outlook.OlFlagStatus.olFlagComplete;
                    TrySetMailTaskComplete(mail, true);
                    break;
                default:
                    mail.FlagStatus = Outlook.OlFlagStatus.olFlagMarked;
                    TrySetMailTaskComplete(mail, false);
                    TrySetMailPercentComplete(mail, 0);
                    TrySetMailTaskStatus(mail, Outlook.OlTaskStatus.olTaskNotStarted);
                    break;
            }
        }

        /// <summary>
        /// MailItem.TaskStatus exists in the Outlook OM but is absent from older PIAs —
        /// access via IDispatch / PropertyAccessor.
        /// </summary>
        static Outlook.OlTaskStatus? TryGetMailTaskStatus(Outlook.MailItem mail)
        {
            if (mail == null) return null;
            try
            {
                dynamic d = mail;
                object v = d.TaskStatus;
                if (v == null) return null;
                return (Outlook.OlTaskStatus)Convert.ToInt32(v);
            }
            catch { }
            try
            {
                // PidLidTaskStatus on flagged mail
                const string tag = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/81010003";
                object v = mail.PropertyAccessor.GetProperty(tag);
                if (v == null) return null;
                return (Outlook.OlTaskStatus)Convert.ToInt32(v);
            }
            catch { return null; }
        }

        static void TrySetMailTaskStatus(Outlook.MailItem mail, Outlook.OlTaskStatus status)
        {
            if (mail == null) return;
            try
            {
                dynamic d = mail;
                d.TaskStatus = status;
                return;
            }
            catch { }
            try
            {
                const string tag = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/81010003";
                mail.PropertyAccessor.SetProperty(tag, (int)status);
            }
            catch (Exception ex)
            {
                AddinLog.Error("TrySetMailTaskStatus", ex);
            }
        }

        static void TrySetMailPercentComplete(Outlook.MailItem mail, int percent)
        {
            if (mail == null) return;
            try
            {
                dynamic d = mail;
                d.PercentComplete = percent;
                return;
            }
            catch { }
            try
            {
                // PidLidPercentComplete — PT_DOUBLE fraction 0.0..1.0
                const string tag = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/81020005";
                mail.PropertyAccessor.SetProperty(tag, Math.Max(0, Math.Min(100, percent)) / 100.0);
            }
            catch { }
        }

        static void TrySetMailTaskComplete(Outlook.MailItem mail, bool complete)
        {
            if (mail == null) return;
            try
            {
                dynamic d = mail;
                d.TaskCompletedDate = complete ? DateTime.Now.Date : new DateTime(4501, 1, 1);
            }
            catch { }
        }

        /// <summary>Fresh GetItemFromID — avoid stale COM from released Items collections.</summary>
        Outlook.TaskItem ResolveTaskFresh(TaskItem item)
        {
            if (item == null) return null;
            if (!string.IsNullOrEmpty(item.EntryId))
            {
                object raw = null;
                try
                {
                    raw = string.IsNullOrEmpty(item.StoreId)
                        ? _app.Session.GetItemFromID(item.EntryId)
                        : _app.Session.GetItemFromID(item.EntryId, item.StoreId);
                    Outlook.TaskItem t = raw as Outlook.TaskItem;
                    if (t != null)
                    {
                        raw = null; // ownership transferred to caller
                        return t;
                    }
                }
                catch { }
                finally { Release(raw); }
            }
            return ResolveTask(item);
        }

        public virtual void Open(TaskItem item)
        {
            object obj = null;
            try
            {
                obj = ResolveAny(item);
                if (obj == null) return;
                ((dynamic)obj).Display(false);
                // Keep RCW alive for the open inspector — Release here causes RPC_E_DISCONNECTED
                obj = null;
            }
            catch { }
            finally { Release(obj); }
        }

        /// <summary>Lazy-load plain body text for hover tooltip (original CellItem tooltip).</summary>
        public virtual void EnsureBodyPreview(TaskItem item)
        {
            if (item == null || item.BodyPreview != null) return;
            object src = null;
            try
            {
                string raw = null;
                src = ResolveAny(item);
                if (src != null)
                {
                    try
                    {
                        dynamic dyn = src;
                        raw = dyn.Body as string;
                    }
                    catch { }
                }
                item.BodyPreview = TruncateBody(StripToPlain(raw));
            }
            catch
            {
                item.BodyPreview = "";
            }
            finally { Release(src); }
        }

        static string StripToPlain(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            string s = raw.Replace("\r\n", "\n").Replace('\r', '\n');
            // Crude HTML strip for mail bodies
            if (s.IndexOf('<') >= 0 && s.IndexOf('>') > 0)
            {
                var sb = new System.Text.StringBuilder(s.Length);
                bool inTag = false;
                foreach (char ch in s)
                {
                    if (ch == '<') { inTag = true; continue; }
                    if (ch == '>') { inTag = false; continue; }
                    if (!inTag) sb.Append(ch);
                }
                s = System.Net.WebUtility.HtmlDecode(sb.ToString());
            }
            return s.Trim();
        }

        static string ShortSubj(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Length <= 40 ? s : s.Substring(0, 40);
        }

        static string TruncateBody(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            const int max = 600;
            if (s.Length <= max) return s;
            return s.Substring(0, max).TrimEnd() + "…";
        }

        Outlook.TaskItem ResolveTask(TaskItem item)
        {
            if (item == null || string.IsNullOrEmpty(item.EntryId) || _app == null) return null;
            object raw = null;
            try
            {
                raw = string.IsNullOrEmpty(item.StoreId)
                    ? _app.Session.GetItemFromID(item.EntryId)
                    : _app.Session.GetItemFromID(item.EntryId, item.StoreId);
                Outlook.TaskItem t = raw as Outlook.TaskItem;
                if (t != null)
                {
                    raw = null; // ownership transferred to caller
                    return t;
                }
                return null;
            }
            catch { return null; }
            finally { Release(raw); }
        }

        static void ApplyTask(Outlook.TaskItem task, ImportanceLevel importance, DateTime? due)
        {
            task.Importance = ToOl(importance);
            if (due == null) task.DueDate = new DateTime(4501, 1, 1);
            else task.DueDate = due.Value;
        }

        static Outlook.OlImportance ToOl(ImportanceLevel importance)
        {
            if (importance == ImportanceLevel.High) return Outlook.OlImportance.olImportanceHigh;
            if (importance == ImportanceLevel.Low) return Outlook.OlImportance.olImportanceLow;
            return Outlook.OlImportance.olImportanceNormal;
        }

        static void Release(object com)
        {
            if (com != null) Marshal.ReleaseComObject(com);
        }
    }
}
