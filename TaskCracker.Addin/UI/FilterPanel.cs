using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    /// <summary>Clone of ADXTaskCracker.Forms.TaskFilterControl.</summary>
    internal sealed class FilterPanel : UserControl
    {
        readonly FilterState _state = new FilterState();
        readonly Panel _host;
        readonly List<string> _categoryNames = new List<string>();
        readonly List<MailStoreInfo> _mailStores = new List<MailStoreInfo>();
        readonly Dictionary<string, bool> _checkMemory = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        bool _suppress;
        bool _storesReady;
        ComboBox _presetCombo;
        bool _presetWiring;
        float _dpiScale = 1f;
        int _laidOutWidth;
        bool _rebuilding;
        Font _fontLabel;
        Font _fontHead;

        public event Action Changed;
        public FilterState State { get { return _state; } }

        static Color PanelBack { get { return MatrixColors.FilterBack; } }
        static Color LabelFg { get { return MatrixColors.LabelFg; } }

        public FilterPanel()
        {
            UiDpi.DisableAutoScale(this);
            // Host sets Dock (Left sidebar in MatrixPane, or Fill inside optional FilterForm).
            Width = 230;
            BackColor = PanelBack;
            ForeColor = LabelFg;
            BorderStyle = BorderStyle.FixedSingle;
            _host = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Padding = new Padding(6, 4, 6, 4),
                BackColor = PanelBack,
                ForeColor = LabelFg
            };
            Controls.Add(_host);
            HandleCreated += (s, e) => ApplyDpi();
            Resize += (s, e) => { if (IsHandleCreated) ApplyDpi(); };
            // defaults
            Remember("uncat", true);
            Remember("tasks", true); Remember("mail", true);
            Remember("meetings", false); // default OFF — same as original task-first matrix
            Remember("contacts", false); Remember("notes", false); Remember("rss", false);
            Remember("mine", true); Remember("delegated", true);
            Remember("ns", true); Remember("ip", true); Remember("wait", true); Remember("def", true);
            Rebuild();
        }

        void Remember(string key, bool value) { _checkMemory[key] = value; }
        bool Recall(string key, bool def)
        {
            bool v;
            return _checkMemory.TryGetValue(key, out v) ? v : def;
        }

        int Px(int designPx)
        {
            return Math.Max(1, (int)Math.Round(designPx * _dpiScale));
        }

        Font LabelFont()
        {
            if (_fontLabel == null)
                _fontLabel = UiDpi.ScaleFont(UiDpi.LogicalFont("Segoe UI", 8.25f), _dpiScale);
            return _fontLabel;
        }

        Font HeadFont()
        {
            if (_fontHead == null)
                _fontHead = UiDpi.ScaleFont(UiDpi.LogicalFont("Segoe UI Semibold", 8.25f), _dpiScale);
            return _fontHead;
        }

        void DropFonts()
        {
            if (_fontLabel != null) { _fontLabel.Dispose(); _fontLabel = null; }
            if (_fontHead != null) { _fontHead.Dispose(); _fontHead = null; }
        }

        /// <summary>Rescale row metrics when the monitor DPI or sidebar width changes.</summary>
        public void ApplyDpi()
        {
            float scale = UiDpi.ScaleOf(this);
            if (scale < 1f) scale = 1f;
            if (Math.Abs(scale - _dpiScale) < 0.01f && Math.Abs(Width - _laidOutWidth) <= 1)
                return;
            ApplyScale(scale);
        }

        /// <summary>Force a scale. Smoke tests use this to check 150% layout at 96 DPI.</summary>
        internal void ApplyScale(float scale)
        {
            if (scale < 1f) scale = 1f;
            if (Math.Abs(scale - _dpiScale) >= 0.01f)
                DropFonts();
            _dpiScale = scale;
            Font = LabelFont();
            _host.Font = LabelFont();
            _host.Padding = new Padding(Px(6), Px(4), Px(6), Px(4));
            Rebuild();
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (UiDpi.IsDpiChanged(ref m))
                ApplyDpi();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) DropFonts();
            base.Dispose(disposing);
        }

        public void ApplyTheme()
        {
            BackColor = PanelBack;
            ForeColor = LabelFg;
            _host.BackColor = PanelBack;
            _host.ForeColor = LabelFg;
            ApplyThemeRecursive(_host);
            Invalidate(true);
        }

        static void ApplyThemeRecursive(Control root)
        {
            if (root == null) return;
            foreach (Control c in root.Controls)
            {
                if (c is LinkLabel)
                {
                    var ll = (LinkLabel)c;
                    ll.LinkColor = MatrixColors.Link;
                    ll.ActiveLinkColor = MatrixColors.Link;
                    ll.BackColor = PanelBack;
                }
                else if (c is CheckBox || c is Label || c is ComboBox)
                {
                    if (!(c is ComboBox))
                    {
                        c.ForeColor = LabelFg;
                        c.BackColor = PanelBack;
                    }
                    else
                    {
                        c.ForeColor = LabelFg;
                        c.BackColor = MatrixColors.SearchBack;
                    }
                }
                else if (c is Panel || c is FlowLayoutPanel)
                {
                    c.BackColor = PanelBack;
                    c.ForeColor = LabelFg;
                }
                ApplyThemeRecursive(c);
            }
        }

        /// <param name="raiseChanged">False when called from ReloadCore — avoids meetings/completed empty-load re-entry loop.</param>
        public void SetCategories(IList<string> cats, bool raiseChanged = true)
        {
            CaptureChecks();
            _categoryNames.Clear();
            if (cats != null)
            {
                foreach (string c in cats)
                    if (!string.IsNullOrWhiteSpace(c) && !_categoryNames.Contains(c))
                        _categoryNames.Add(c);
            }
            foreach (string c in _categoryNames)
                if (!_checkMemory.ContainsKey("cat:" + c))
                    _checkMemory["cat:" + c] = true;
            Rebuild();
            SyncStateFromUi();
            if (raiseChanged && Changed != null) Changed();
        }

        /// <summary>Populate «УЧЕТНЫЕ ЗАПИСИ» from Outlook Stores (SmtpAddress when available).</summary>
        public void SetMailStores(IList<MailStoreInfo> stores, bool raiseChanged = true)
        {
            CaptureChecks();
            _mailStores.Clear();
            if (stores != null)
            {
                foreach (MailStoreInfo s in stores)
                {
                    if (s == null || string.IsNullOrWhiteSpace(s.DisplayName)) continue;
                    _mailStores.Add(s);
                    string key = AccountKey(s);
                    if (!_checkMemory.ContainsKey(key))
                        _checkMemory[key] = true;
                }
            }
            if (_mailStores.Count == 0)
            {
                var fallback = new MailStoreInfo { StoreId = "", DisplayName = "(Outlook)" };
                _mailStores.Add(fallback);
                string key = AccountKey(fallback);
                if (!_checkMemory.ContainsKey(key))
                    _checkMemory[key] = true;
            }
            _storesReady = true;
            Rebuild();
            SyncStateFromUi();
            if (raiseChanged && Changed != null) Changed();
        }

        static string AccountKey(MailStoreInfo s)
        {
            // Prefer StoreId; empty id → stable display-based key for the fallback row.
            if (s != null && !string.IsNullOrEmpty(s.StoreId))
                return "acc:" + s.StoreId;
            return "acc:name:" + ((s != null ? s.DisplayName : null) ?? "(Outlook)");
        }

        /// <summary>Status/Kanban board needs completed items loaded and visible.</summary>
        public void EnsureCompletedVisible(bool on)
        {
            CaptureChecks();
            _checkMemory["done"] = on;
            Rebuild();
            SyncStateFromUi();
        }

        void CaptureChecks()
        {
            foreach (Control c in _host.Controls)
            {
                var cb = c as CheckBox;
                if (cb != null && cb.Tag is string)
                    _checkMemory[(string)cb.Tag] = cb.Checked;
            }
        }

        /// <summary>Apply named preset: all | focus | mit | waiting | mail.</summary>
        public void ApplyPreset(string id, bool raiseChanged = true)
        {
            if (string.IsNullOrEmpty(id)) id = "all";
            CaptureChecks();
            switch ((id ?? "").ToLowerInvariant())
            {
                case "focus":
                    Remember("tasks", true); Remember("mail", true); Remember("meetings", false);
                    Remember("contacts", false); Remember("notes", false); Remember("rss", false);
                    Remember("mine", true); Remember("delegated", false);
                    Remember("ns", true); Remember("ip", true); Remember("wait", false);
                    Remember("def", false); Remember("done", false);
                    Remember("mitOnly", false);
                    break;
                case "mit":
                    Remember("tasks", true); Remember("mail", true); Remember("meetings", false);
                    Remember("ns", true); Remember("ip", true); Remember("wait", true);
                    Remember("def", true); Remember("done", false);
                    Remember("mitOnly", true);
                    break;
                case "waiting":
                    Remember("tasks", true); Remember("mail", true);
                    Remember("ns", false); Remember("ip", false); Remember("wait", true);
                    Remember("def", false); Remember("done", false);
                    Remember("mitOnly", false);
                    break;
                case "mail":
                    Remember("tasks", false); Remember("mail", true); Remember("meetings", false);
                    Remember("ns", true); Remember("ip", true); Remember("wait", true);
                    Remember("def", true); Remember("done", false);
                    Remember("mitOnly", false);
                    break;
                default:
                    id = "all";
                    Remember("tasks", true); Remember("mail", true); Remember("meetings", false);
                    Remember("contacts", false); Remember("notes", false); Remember("rss", false);
                    Remember("mine", true); Remember("delegated", true);
                    Remember("ns", true); Remember("ip", true); Remember("wait", true);
                    Remember("def", true); Remember("done", false);
                    Remember("mitOnly", false);
                    break;
            }
            AppSettings.Inst.FilterPreset = id;
            try { AppSettings.Inst.Save(false); } catch { }
            Rebuild();
            SyncStateFromUi();
            if (raiseChanged && Changed != null) Changed();
        }

        void Rebuild()
        {
            if (_rebuilding) return;
            _rebuilding = true;
            try
            {
            _suppress = true;
            _host.SuspendLayout();
            _host.Controls.Clear();
            int y = Px(4);
            // Prefer fixed sidebar width — ClientSize is often 0 during ctor Rebuild.
            int w = Math.Max(Px(200), Math.Max(Width, _host.ClientSize.Width) - Px(24));

            y = AddPresetRow(_host, w, y);

            y = Section(_host, I18n.Accounts, w, y, "account");
            if (_mailStores.Count == 0)
                y = Check(_host, "(Outlook)", "acc:name:(Outlook)", Recall("acc:name:(Outlook)", true), y, w);
            else
            {
                foreach (MailStoreInfo s in _mailStores)
                {
                    string key = AccountKey(s);
                    y = Check(_host, s.DisplayName, key, Recall(key, true), y, w);
                }
            }

            y = Section(_host, I18n.CatHeader, w, y, "cat");
            y = CheckColor(_host, I18n.NoCategory, "uncat", Color.FromArgb(180, 180, 180), Recall("uncat", true), y, w);
            foreach (string name in SortedCategories(_categoryNames))
                y = CheckColor(_host, name, "cat:" + name, MatrixModel.ColorForCategory(name), Recall("cat:" + name, true), y, w);

            y = Section(_host, I18n.Objects, w, y, "obj");
            y = Check(_host, I18n.ObjTasks, "tasks", Recall("tasks", true), y, w);
            y = Check(_host, I18n.ObjMail, "mail", Recall("mail", true), y, w);
            y = Check(_host, I18n.ObjMeetings, "meetings", Recall("meetings", true), y, w);
            y = Check(_host, I18n.ObjContacts, "contacts", Recall("contacts", false), y, w);
            y = Check(_host, I18n.ObjNotes, "notes", Recall("notes", false), y, w);
            y = Check(_host, I18n.ObjRss, "rss", Recall("rss", false), y, w);

            y = Section(_host, I18n.MineDelegated, w, y, "own");
            y = Check(_host, I18n.Mine, "mine", Recall("mine", true), y, w);
            y = Check(_host, I18n.Delegated, "delegated", Recall("delegated", true), y, w);

            y = Section(_host, I18n.Status, w, y, "st");
            y = Check(_host, I18n.StNotStarted, "ns", Recall("ns", true), y, w);
            y = Check(_host, I18n.StInProgress, "ip", Recall("ip", true), y, w);
            y = Check(_host, I18n.StWaiting, "wait", Recall("wait", true), y, w);
            y = Check(_host, I18n.StDeferred, "def", Recall("def", true), y, w);
            y = Check(_host, I18n.StCompleted, "done", Recall("done", false), y, w);

            if (AppSettings.Inst.EnableMitFocus)
            {
                y = Section(_host, "MIT", w, y, "mit");
                y = Check(_host, I18n.FilterMitOnly, "mitOnly", Recall("mitOnly", false), y, w);
            }

            _host.ResumeLayout();
            _laidOutWidth = Width;
            SyncStateFromUi();
            }
            finally
            {
                _suppress = false;
                _rebuilding = false;
            }
        }

        int AddPresetRow(Control parent, int width, int y)
        {
            var lbl = new Label
            {
                Text = I18n.FilterPresets,
                Left = 0,
                Top = y,
                AutoSize = true,
                Font = HeadFont(),
                ForeColor = LabelFg,
                BackColor = PanelBack
            };
            parent.Controls.Add(lbl);
            y += Math.Max(Px(18), lbl.PreferredHeight + Px(2));
            _presetCombo = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Left = 0,
                Top = y,
                Width = Math.Max(Px(180), width),
                Height = Px(24),
                Font = LabelFont()
            };
            _presetCombo.Items.Add(I18n.PresetAll);
            _presetCombo.Items.Add(I18n.PresetFocus);
            _presetCombo.Items.Add(I18n.PresetMit);
            _presetCombo.Items.Add(I18n.PresetWaiting);
            _presetCombo.Items.Add(I18n.PresetMail);
            _presetWiring = true;
            _presetCombo.SelectedIndex = PresetIndex(AppSettings.Inst.FilterPreset);
            _presetWiring = false;
            _presetCombo.SelectedIndexChanged += (s, e) =>
            {
                if (_suppress || _presetWiring) return;
                ApplyPreset(PresetIdFromIndex(_presetCombo.SelectedIndex), true);
            };
            parent.Controls.Add(_presetCombo);
            return y + Px(30);
        }

        static int PresetIndex(string id)
        {
            switch ((id ?? "").ToLowerInvariant())
            {
                case "focus": return 1;
                case "mit": return 2;
                case "waiting": return 3;
                case "mail": return 4;
                default: return 0;
            }
        }

        static string PresetIdFromIndex(int i)
        {
            switch (i)
            {
                case 1: return "focus";
                case 2: return "mit";
                case 3: return "waiting";
                case 4: return "mail";
                default: return "all";
            }
        }

        int Section(Control parent, string title, int width, int y, string groupKey)
        {
            // Original TaskFilterControl: caption LEFT, «Все | Ничего» RIGHT — never overlap.
            int rowW = Math.Max(Px(200), width);
            int rowH = Px(20);
            var row = new Panel
            {
                Left = 0,
                Top = y,
                Width = rowW,
                Height = rowH,
                BackColor = Color.Transparent
            };

            var linkNone = new LinkLabel
            {
                Text = I18n.FilterNone,
                AutoSize = true,
                Font = LabelFont(),
                LinkColor = MatrixColors.Link,
                Tag = "none:" + groupKey,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            var sep = new Label { Text = "|", AutoSize = true, Font = LabelFont(), ForeColor = Color.Gray, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            var linkAll = new LinkLabel
            {
                Text = I18n.FilterAll,
                AutoSize = true,
                Font = LabelFont(),
                LinkColor = MatrixColors.Link,
                Tag = "all:" + groupKey,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            linkAll.LinkClicked += LinkClicked;
            linkNone.LinkClicked += LinkClicked;

            linkNone.Left = rowW - linkNone.PreferredWidth - Px(2);
            sep.Left = linkNone.Left - sep.PreferredWidth - Px(4);
            linkAll.Left = sep.Left - linkAll.PreferredWidth - Px(4);
            linkNone.Top = linkAll.Top = sep.Top = Px(2);

            int linksLeft = linkAll.Left - Px(6);
            var lbl = new Label
            {
                Text = title,
                Left = 0,
                Top = Px(2),
                Width = Math.Max(Px(40), linksLeft),
                Height = Px(16),
                AutoSize = false,
                AutoEllipsis = true,
                Font = HeadFont(),
                ForeColor = LabelFg,
                BackColor = PanelBack
            };

            row.Controls.Add(lbl);
            row.Controls.Add(linkAll);
            row.Controls.Add(sep);
            row.Controls.Add(linkNone);
            parent.Controls.Add(row);

            y += rowH + Px(2);
            parent.Controls.Add(new Label
            {
                Left = 0,
                Top = y,
                Height = 1,
                Width = rowW,
                BackColor = Color.FromArgb(210, 210, 210)
            });
            return y + Px(8);
        }

        int Check(Control parent, string text, string tag, bool on, int y, int width)
        {
            // Outlook CTP / Office theme paints CheckBox.Text white on light panels —
            // keep an empty checkbox and put the caption in a normal Label.
            return AddCheckRow(parent, text, tag, on, y, Px(2), null, width);
        }

        int CheckColor(Control parent, string text, string tag, Color color, bool on, int y, int width)
        {
            return AddCheckRow(parent, text, tag, on, y, Px(2), color, width);
        }

        // Original TaskFilterControl: [checkbox] [color chip] [caption] — chips never left of checkbox.
        static IEnumerable<string> SortedCategories(IList<string> names)
        {
            if (names == null || names.Count == 0) yield break;
            var rest = new List<string>();
            string a = null, b = null, c = null, d = null, projects = null;
            foreach (string n in names)
            {
                string low = (n ?? "").Trim().ToLowerInvariant();
                if (low.StartsWith("a") || low.Contains("сделать") || low.Contains("критич")) a = n;
                else if (low.StartsWith("b") || low.Contains("запланир") || low.Contains("стратег")) b = n;
                else if (low.StartsWith("c") || low.Contains("делег") || low.Contains("контроль")) c = n;
                else if (low.StartsWith("d") || low.Contains("отлож") || low.Contains("исключ")) d = n;
                else if (low.Contains("проект") || low.Contains("project")) projects = n;
                else rest.Add(n);
            }
            if (a != null) yield return a;
            if (b != null) yield return b;
            if (c != null) yield return c;
            if (d != null) yield return d;
            if (projects != null) yield return projects;
            rest.Sort(StringComparer.CurrentCultureIgnoreCase);
            foreach (string n in rest) yield return n;
        }

        int AddCheckRow(Control parent, string text, string tag, bool on, int y, int left, Color? swatch, int width)
        {
            int x = left;
            Font font = LabelFont();
            // First text line — checkbox and color chip are centered on it, including wrapped captions.
            int lineH = TextRenderer.MeasureText("Ag", font, new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Height;
            int box = Math.Max(Px(15), lineH - Px(1));

            var c = new CheckBox
            {
                Text = "",
                Tag = tag,
                Checked = on,
                Left = x,
                Top = y + Math.Max(0, (lineH - box) / 2),
                Width = box,
                Height = box,
                BackColor = PanelBack,
                ForeColor = LabelFg,
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Standard
            };
            c.CheckedChanged += OnCheck;
            parent.Controls.Add(c);
            x += box + Px(2);

            // Original: color mark sits between checkbox and text (≈8–10px, no heavy border).
            if (swatch.HasValue)
            {
                int sw = Math.Max(Px(8), Px(10));
                parent.Controls.Add(new Panel
                {
                    Left = x,
                    Top = y + Math.Max(0, (lineH - sw) / 2),
                    Width = sw,
                    Height = sw,
                    BackColor = swatch.Value
                });
                x += sw + Px(4);
            }

            int textW = Math.Max(Px(80), width - x - Px(4));
            var lbl = new Label
            {
                Text = text ?? "",
                Left = x,
                Top = y,
                AutoSize = true,
                MaximumSize = new Size(textW, 0),
                Font = font,
                ForeColor = LabelFg,
                BackColor = PanelBack,
                Cursor = Cursors.Hand
            };
            lbl.Click += (s, e) => { c.Checked = !c.Checked; };
            parent.Controls.Add(lbl);

            int h = Math.Max(lineH, Math.Max(box, lbl.PreferredHeight)) + Px(4);
            return y + h;
        }

        void LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            var link = sender as LinkLabel;
            if (link == null || !(link.Tag is string)) return;
            string tag = (string)link.Tag;
            bool all = tag.StartsWith("all:");
            string group = tag.Substring(tag.IndexOf(':') + 1);
            _suppress = true;
            foreach (Control c in _host.Controls)
            {
                var cb = c as CheckBox;
                if (cb == null || !(cb.Tag is string)) continue;
                string t = (string)cb.Tag;
                if (!Belongs(group, t)) continue;
                cb.Checked = all;
                _checkMemory[t] = all;
            }
            _suppress = false;
            SyncStateFromUi();
            if (Changed != null) Changed();
        }

        static bool Belongs(string group, string tag)
        {
            switch (group)
            {
                case "account": return tag != null && tag.StartsWith("acc:");
                case "cat": return tag == "uncat" || tag.StartsWith("cat:");
                case "obj": return tag == "tasks" || tag == "mail" || tag == "meetings" || tag == "contacts" || tag == "notes" || tag == "rss";
                case "own": return tag == "mine" || tag == "delegated";
                case "st": return tag == "ns" || tag == "ip" || tag == "wait" || tag == "def" || tag == "done";
                case "mit": return tag == "mitOnly";
                default: return false;
            }
        }

        void OnCheck(object sender, EventArgs e)
        {
            if (_suppress) return;
            var cb = sender as CheckBox;
            if (cb != null && cb.Tag is string)
                _checkMemory[(string)cb.Tag] = cb.Checked;
            SyncStateFromUi();
            if (Changed != null) Changed();
        }

        void SyncStateFromUi()
        {
            _state.Categories.Clear();
            _state.IncludeUncategorized = Recall("uncat", true);
            foreach (string name in _categoryNames)
                if (Recall("cat:" + name, true))
                    _state.Categories.Add(name);
            // Do not force uncat back on — «Ничего» must clear every category checkbox including «Без категории».

            // Account / store filter (original SwitchedOnStores). Until SetMailStores runs, leave null = no filter.
            if (_storesReady)
            {
                bool anyRealId = false;
                foreach (MailStoreInfo s in _mailStores)
                {
                    if (!string.IsNullOrEmpty(s.StoreId)) { anyRealId = true; break; }
                }
                if (!anyRealId)
                {
                    // Fallback caption only — no StoreId to match; do not hide the board.
                    _state.SelectedStoreIds = null;
                }
                else
                {
                    if (_state.SelectedStoreIds == null)
                        _state.SelectedStoreIds = new HashSet<string>(StringComparer.Ordinal);
                    else
                        _state.SelectedStoreIds.Clear();
                    foreach (MailStoreInfo s in _mailStores)
                    {
                        if (!Recall(AccountKey(s), true)) continue;
                        if (!string.IsNullOrEmpty(s.StoreId))
                            _state.SelectedStoreIds.Add(s.StoreId);
                    }
                }
            }

            _state.Tasks = Recall("tasks", true);
            _state.Mail = Recall("mail", true);
            _state.Meetings = Recall("meetings", true);
            _state.Contacts = Recall("contacts", false);
            _state.Notes = Recall("notes", false);
            _state.Rss = Recall("rss", false);
            _state.Mine = Recall("mine", true);
            _state.Delegated = Recall("delegated", true);
            _state.NotStarted = Recall("ns", true);
            _state.InProgress = Recall("ip", true);
            _state.Waiting = Recall("wait", true);
            _state.Deferred = Recall("def", true);
            _state.Completed = Recall("done", false);
            _state.MitOnly = AppSettings.Inst.EnableMitFocus && Recall("mitOnly", false);
        }
    }
}
