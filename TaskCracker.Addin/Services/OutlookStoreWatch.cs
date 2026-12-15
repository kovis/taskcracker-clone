using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace TaskCracker.Addin.Services
{
    /// <summary>
    /// Live refresh when Outlook items change (flag mail as task, new/edit/delete tasks).
    /// Debounced ItemAdd/Change/Remove. Suspend during local Save bursts to avoid reload storms.
    /// </summary>
    public sealed class OutlookStoreWatch : IDisposable
    {
        readonly Outlook.Application _app;
        readonly List<object> _keepAlive = new List<object>();
        readonly List<Outlook.Items> _items = new List<Outlook.Items>();
        readonly Timer _debounce;
        bool _disposed;
        int _suspend;
        bool _dirtyWhileSuspended;

        public event Action Changed;

        public OutlookStoreWatch(Outlook.Application app)
        {
            _app = app;
            // 1.2s — busy Inbox mail traffic should not thrash the matrix every few hundred ms
            _debounce = new Timer { Interval = 1200 };
            _debounce.Tick += (s, e) =>
            {
                _debounce.Stop();
                if (_disposed) return;
                try
                {
                    if (Changed != null) Changed();
                }
                catch (Exception ex) { AddinLog.Error("OutlookStoreWatch.Changed", ex); }
            };
            try { HookFolders(); }
            catch (Exception ex) { AddinLog.Error("OutlookStoreWatch.Hook", ex); }
        }

        /// <summary>Ignore store events while we Save (e.g. ApplySortOrder). Nested-safe.</summary>
        public void Suspend()
        {
            _suspend++;
        }

        public void Resume()
        {
            if (_suspend > 0) _suspend--;
            if (_suspend == 0 && _dirtyWhileSuspended && !_disposed)
            {
                _dirtyWhileSuspended = false;
                Schedule();
            }
        }

        void HookFolders()
        {
            if (_app == null) return;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                Outlook.Stores stores = _app.Session.Stores;
                if (stores != null)
                {
                    try
                    {
                        for (int i = 1; i <= stores.Count; i++)
                        {
                            Outlook.Store store = null;
                            try
                            {
                                store = stores[i];
                                WatchDefault(store, Outlook.OlDefaultFolders.olFolderInbox, seen);
                                WatchDefault(store, Outlook.OlDefaultFolders.olFolderTasks, seen);
                                try
                                {
                                    WatchDefault(store, Outlook.OlDefaultFolders.olFolderToDo, seen);
                                }
                                catch { }
                            }
                            catch { }
                            finally { Release(store); }
                        }
                    }
                    finally { Release(stores); }
                }
            }
            catch { }

            try
            {
                WatchFolder(_app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox), seen);
                WatchFolder(_app.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderTasks), seen);
            }
            catch { }
            AddinLog.Info("OutlookStoreWatch hooked items=" + _items.Count);
        }

        void WatchDefault(Outlook.Store store, Outlook.OlDefaultFolders kind, HashSet<string> seen)
        {
            if (store == null) return;
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = store.GetDefaultFolder(kind);
                WatchFolder(folder, seen);
                folder = null; // ownership transferred or released inside WatchFolder
            }
            catch { }
            finally { Release(folder); }
        }

        void WatchFolder(Outlook.MAPIFolder folder, HashSet<string> seen)
        {
            if (folder == null) return;
            string key = null;
            try { key = folder.EntryID; } catch { }
            if (!string.IsNullOrEmpty(key) && !seen.Add(key))
            {
                Release(folder);
                return;
            }

            Outlook.Items items = null;
            bool kept = false;
            try
            {
                items = folder.Items;
                _keepAlive.Add(folder);
                _keepAlive.Add(items);
                kept = true;
                _items.Add(items);
                items.ItemAdd += OnItemAdd;
                items.ItemChange += OnItemChange;
                items.ItemRemove += OnItemRemove;
            }
            catch (Exception ex)
            {
                AddinLog.Error("WatchFolder " + SafeName(folder), ex);
                if (!kept)
                {
                    Release(items);
                    Release(folder);
                }
            }
        }

        void OnItemAdd(object item)
        {
            try { Marshal.ReleaseComObject(item); } catch { }
            Schedule();
        }

        void OnItemChange(object item)
        {
            try { Marshal.ReleaseComObject(item); } catch { }
            Schedule();
        }

        void OnItemRemove()
        {
            Schedule();
        }

        void Schedule()
        {
            if (_disposed) return;
            if (_suspend > 0)
            {
                _dirtyWhileSuspended = true;
                return;
            }
            try
            {
                _debounce.Stop();
                _debounce.Start();
            }
            catch { }
        }

        static string SafeName(Outlook.MAPIFolder f)
        {
            try { return f.Name; } catch { return "?"; }
        }

        static void Release(object com)
        {
            if (com != null) try { Marshal.ReleaseComObject(com); } catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try { _debounce.Stop(); _debounce.Dispose(); } catch { }
            foreach (Outlook.Items items in _items)
            {
                try
                {
                    items.ItemAdd -= OnItemAdd;
                    items.ItemChange -= OnItemChange;
                    items.ItemRemove -= OnItemRemove;
                }
                catch { }
            }
            _items.Clear();
            for (int i = _keepAlive.Count - 1; i >= 0; i--)
                Release(_keepAlive[i]);
            _keepAlive.Clear();
        }
    }
}
