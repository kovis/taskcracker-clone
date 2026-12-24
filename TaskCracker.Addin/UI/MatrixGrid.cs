using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using TaskCracker.Addin.Services;

namespace TaskCracker.Addin.UI
{
    internal sealed class MatrixGrid : UserControl
    {
        // Design-time metrics @ 96 DPI — scaled via UiDpi for 125%/150%/200% displays
        const int BaseRowLabelWidth = 28;
        const int BaseHeaderH = 28;
        const int BaseItemH = 20;
        const int BasePad = 3;
        const int BaseScrollBarW = 4;
        const int BaseScrollBarWHot = 10;
        const int BaseScrollHitPad = 3;
        const int BaseDragThreshold = 4;
        const int BaseIconSize = 16;
        const int BaseIconStep = 18; // 16px glyph + 2px gap
        const int BaseCatChip = 8;
        const int BaseCatRightMark = 5;
        const int BaseMinRowH = 80;
        const int BaseMinGridW = 200;
        const int BaseMinGridH = 120;

        float _dpiScale = 1f;
        int RowLabelWidth { get { return S(BaseRowLabelWidth); } }
        int HeaderH { get { return S(BaseHeaderH); } }
        int ItemH { get { return S(BaseItemH); } }
        // Original packs flush: share the 1px border with the next item (no white gap)
        int ItemStep { get { return Math.Max(1, ItemH - 1); } }
        int Pad { get { return S(BasePad); } }
        int ScrollBarW { get { return S(BaseScrollBarW); } }
        int ScrollBarWHot { get { return S(BaseScrollBarWHot); } }
        int ScrollHitPad { get { return S(BaseScrollHitPad); } }
        int DragThreshold { get { return S(BaseDragThreshold); } }
        int IconSize { get { return S(BaseIconSize); } }
        int IconStep { get { return S(BaseIconStep); } }
        int CatChip { get { return S(BaseCatChip); } }
        int CatRightMark { get { return S(BaseCatRightMark); } }

        int S(int designPx)
        {
            return (int)Math.Round(designPx * _dpiScale);
        }

        void RefreshDpiScale()
        {
            float next = UiDpi.ScaleOf(this);
            if (Math.Abs(next - _dpiScale) < 0.01f) return;
            _dpiScale = next;
            Invalidate();
        }

        IList<MatrixRow> _rows = new List<MatrixRow>();
        IList<MatrixColumn> _cols = new List<MatrixColumn>();
        IList<TaskItem> _tasks = new List<TaskItem>();
        readonly Dictionary<string, List<TaskItem>> _cells = new Dictionary<string, List<TaskItem>>();
        readonly Dictionary<string, int> _cellScroll = new Dictionary<string, int>();
        string _dropCellKey;
        int _dropInsertIndex = -1; // index in cell list; -1 = none

        // Thin overlay scrollbar вЂ” hot/drag uses wider hit + thumb
        string _scrollHotKey;
        bool _scrollDragging;
        string _scrollDragKey;
        RectangleF _scrollDragCell;
        int _scrollDragTotal;
        int _scrollDragVisible;
        float _scrollDragThumbOffset;

        TaskItem _hoverTask;
        TaskItem _selected;
        TaskItem _pressTask;
        /// <summary>Same-control drag payload вЂ” OLE DataObject often drops custom types inside Outlook CTP.</summary>
        TaskItem _dragTask;
        ItemMoveForm _dragGhost;
        Point _pressPoint;
        bool _dragging;
        string _hoverCellKey;
        ViewType _view = ViewType.TaskCracker;
        int _weekOffset;
        FilterState _filter = new FilterState();
        static Image _taskIcon;
        static Image _mailIcon;
        static Image _meetingIcon;
        static Image _userIcon;
        static Image _alarmIcon;
        static Image _recurIcon;
        static Image _stateNotStarted;
        static Image _stateInProgress;
        static Image _stateWaiting;
        static Image _stateDeferred;
        static Image[] _progressBlue = new Image[4];
        static Image[] _progressGreen = new Image[4];
        static Image[] _progressRed = new Image[4];
        static Image _menuComplete;
        static Image _menuDelete;
        static Image _menuRename;
        static Image _menuOpen;
        static Image _menuCategories;
        static Image _menuLater;
        static Image _menuNext;
        static Image _menuNewTask;
        static bool _iconsLoaded;
        readonly TaskHoverForm _tip;
        TaskItem _tipTask;
        TaskItem _tipPending;
        Point _tipMouse;
        readonly Timer _tipTimer;
        // In-place rename (original candidadeToRename + ItemRenamed)
        TextBox _editBox;
        TaskItem _editTask;
        bool _editCommitting;
        readonly Timer _renameTimer;
        TaskItem _renameCandidate;

        // Cached GDI вЂ” avoid per-paint Font/Pen/Brush churn on long Outlook sessions
        readonly Font _fontHeader;
        readonly Font _fontItem;
        readonly Font _fontItemBold;
        readonly Font _fontItemStrike;
        readonly Font _fontItemBoldStrike;
        readonly Font _fontStar;
        readonly Pen _penGrid;
        readonly Pen _penDrop;
        readonly Pen _penCatBorder;
        readonly Pen _penScrollTrack;
        readonly SolidBrush _brushWhite;
        readonly SolidBrush _brushScrollThumb;
        readonly SolidBrush _brushMit;
        readonly SolidBrush _brushAsk;
        readonly SolidBrush _brushMitStar;

        /// <summary>Cross-cell drop. Return false to skip ApplySortOrder (move failed).</summary>
        public event Func<TaskItem, ImportanceLevel, MatrixColumn, bool> TaskMoved;
        /// <summary>Same-cell reorder вЂ” ordered list for that cell after drop.</summary>
        public event Action<IList<TaskItem>> TaskReordered;
        public event Action<TaskItem> TaskComplete;
        public event Action<TaskItem> TaskDelete;
        public event Action<TaskItem> TaskOpen;
        public event Action<TaskItem, string> TaskRename;
        public event Action<ImportanceLevel, MatrixColumn, string> TaskCreate;
        public event Action<ImportanceLevel, MatrixColumn, string> TaskCreateAbove;
        public event Action<TaskItem, string> TaskSetCategory;
        public event Action<TaskItem, PeriodType> TaskMoveToPeriod;
        public event Action<TaskItem, TaskState> TaskSetState;
        public event Action<TaskItem, bool> TaskToggleMit;
        public event Action<TaskItem, DateTime?> TaskSetAskAfter;
        public event Action<TaskItem, DateTime> TaskSnooze;
        public event Action<TaskItem> NeedBodyPreview;
        /// <summary>
        /// Outlook explorer mail dropped onto a cell. Return how many messages were accepted.
        /// Pane should flag selection as tasks for that importance/column.
        /// </summary>
        public event Func<ImportanceLevel, MatrixColumn, int> OutlookMailDropped;
        /// <summary>Optional: true when explorer selection has mail (CTP often keeps selection during Outlook DnD).</summary>
        public Func<bool> CanAcceptOutlookMail;

        public MatrixGrid()
        {
            UiDpi.DisableAutoScale(this);
            DoubleBuffered = true;
            BackColor = MatrixColors.PaneBack;
            Font = new Font("Segoe UI", 9f);
            AllowDrop = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            _fontHeader = new Font("Segoe UI", 8f, FontStyle.Regular);
            _fontItem = new Font("Segoe UI", 8.25f, FontStyle.Regular);
            _fontItemBold = new Font("Segoe UI", 8.25f, FontStyle.Bold);
            _fontItemStrike = new Font("Segoe UI", 8.25f, FontStyle.Strikeout);
            _fontItemBoldStrike = new Font("Segoe UI", 8.25f, FontStyle.Bold | FontStyle.Strikeout);
            _fontStar = new Font("Segoe UI", 8f, FontStyle.Bold);
            _penGrid = new Pen(MatrixColors.GridLine, 1f);
            _penDrop = new Pen(MatrixColors.SelectionBorder, 2);
            _penCatBorder = new Pen(Color.FromArgb(128, 128, 128));
            _penScrollTrack = new Pen(MatrixColors.GridLine, 1f);
            _brushWhite = new SolidBrush(MatrixColors.PaneBack);
            _brushScrollThumb = new SolidBrush(Color.FromArgb(160, 180, 180, 180));
            _brushMit = new SolidBrush(Color.FromArgb(230, 170, 20));
            _brushAsk = new SolidBrush(Color.FromArgb(220, 100, 20));
            _brushMitStar = new SolidBrush(Color.FromArgb(180, 120, 0));
            _tip = new TaskHoverForm();
            // Original CellItem tooltip вЂ” slight delay before preview appears
            _tipTimer = new Timer { Interval = 550 };
            _tipTimer.Tick += (s, e) =>
            {
                _tipTimer.Stop();
                ShowPendingHoverTip();
            };
            _renameTimer = new Timer { Interval = 450 };
            _renameTimer.Tick += (s, e) =>
            {
                _renameTimer.Stop();
                TaskItem cand = _renameCandidate;
                _renameCandidate = null;
                if (cand != null && object.ReferenceEquals(cand, _selected) && _editBox == null)
                    BeginInlineRename(cand);
            };
            Disposed += (s, e) =>
            {
                try { _tipTimer.Stop(); _tipTimer.Dispose(); } catch { }
                try { _renameTimer.Stop(); _renameTimer.Dispose(); } catch { }
                EndInlineRename(false);
                try { _tip.HideTip(); _tip.Dispose(); } catch { }
                try { _fontHeader.Dispose(); } catch { }
                try { _fontItem.Dispose(); } catch { }
                try { _fontItemBold.Dispose(); } catch { }
                try { _fontItemStrike.Dispose(); } catch { }
                try { _fontItemBoldStrike.Dispose(); } catch { }
                try { _fontStar.Dispose(); } catch { }
                try { _penGrid.Dispose(); } catch { }
                try { _penDrop.Dispose(); } catch { }
                try { _penCatBorder.Dispose(); } catch { }
                try { _penScrollTrack.Dispose(); } catch { }
                try { _brushWhite.Dispose(); } catch { }
                try { _brushScrollThumb.Dispose(); } catch { }
                try { _brushMit.Dispose(); } catch { }
                try { _brushAsk.Dispose(); } catch { }
                try { _brushMitStar.Dispose(); } catch { }
            };
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            RefreshDpiScale();
        }

        protected override void WndProc(ref Message m)
        {
            if (UiDpi.IsDpiChanged(ref m))
                RefreshDpiScale();
            base.WndProc(ref m);
        }

        public int ColumnCount { get { return _cols == null ? 0 : _cols.Count; } }
        public ViewType CurrentView { get { return _view; } }
        public IList<MatrixColumn> Columns { get { return _cols; } }

        /// <summary>Test/helper: raise TaskMoved as if user dropped onto (imp, colIndex).</summary>
        public bool SimulateDrop(TaskItem task, ImportanceLevel imp, int colIndex)
        {
            if (task == null || _cols == null || colIndex < 0 || colIndex >= _cols.Count) return false;
            if (TaskMoved == null) return true;
            return TaskMoved(task, imp, _cols[colIndex]);
        }

        public void SetData(ViewType view, IList<TaskItem> tasks, FilterState filter, int weekOffset = 0)
        {
            EndInlineRename(false);
            CancelPendingRename();
            _view = view;
            _weekOffset = weekOffset;
            _filter = filter ?? new FilterState();
            _tasks = tasks ?? new List<TaskItem>();
            bool hasOverdue = false;
            foreach (TaskItem t in _tasks)
            {
                if (_filter.Passes(t) && MatrixModel.IsOverdue(t, DateTime.Now)) { hasOverdue = true; break; }
            }
            _rows = MatrixModel.Rows();
            bool autoHide = AppSettings.Inst.AutoHideOverdueColumn;
            _cols = MatrixModel.BuildColumns(view, hasOverdue, autoHide, DateTime.Now, weekOffset);
            RebuildCells();
            Invalidate();
        }

        void RebuildCells()
        {
            _cells.Clear();
            foreach (MatrixRow r in _rows)
                foreach (MatrixColumn c in _cols)
                    _cells[Key(r.Importance, c.Id)] = new List<TaskItem>();

            foreach (TaskItem t in _tasks)
            {
                if (!_filter.Passes(t)) continue;
                string colId = MatrixModel.ColumnOf(t, _cols, DateTime.Now);
                string key = Key(t.Importance, colId);
                if (!_cells.ContainsKey(key))
                    key = Key(t.Importance, _cols[_cols.Count - 1].Id);
                _cells[key].Add(t);
            }
            foreach (KeyValuePair<string, List<TaskItem>> kv in _cells)
                kv.Value.Sort(CompareCellOrder);
        }

        static int CompareCellOrder(TaskItem a, TaskItem b)
        {
            if (a == null && b == null) return 0;
            if (a == null) return 1;
            if (b == null) return -1;
            // Explicit SortOrder first; unset (0) stays after ordered items
            if (a.SortOrder != 0 || b.SortOrder != 0)
            {
                if (a.SortOrder == 0) return 1;
                if (b.SortOrder == 0) return -1;
                int c = a.SortOrder.CompareTo(b.SortOrder);
                if (c != 0) return c;
            }
            return string.Compare(a.Subject, b.Subject, StringComparison.CurrentCultureIgnoreCase);
        }

        static string Key(ImportanceLevel imp, string colId)
        {
            return ((int)imp) + ":" + colId;
        }

        int CountInColumn(string colId)
        {
            int n = 0;
            if (_rows == null || _cells == null) return 0;
            foreach (MatrixRow r in _rows)
            {
                List<TaskItem> list;
                if (_cells.TryGetValue(Key(r.Importance, colId), out list) && list != null)
                    n += list.Count;
            }
            return n;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            RefreshDpiScale();
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.None;
            g.PixelOffsetMode = PixelOffsetMode.None;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.Clear(MatrixColors.PaneBack);
            if (_cols.Count == 0 || _rows.Count == 0) return;

            int gridW = Math.Max(S(BaseMinGridW), ClientSize.Width - RowLabelWidth);
            int gridH = Math.Max(S(BaseMinGridH), ClientSize.Height - HeaderH);
            float colW = (float)gridW / _cols.Count;

            // Row tops (integer) so shared hairlines never double-paint
            var rowTops = new float[_rows.Count + 1];
            rowTops[0] = HeaderH;
            float y = HeaderH;
            for (int ri = 0; ri < _rows.Count; ri++)
            {
                float rh = Math.Max(S(BaseMinRowH), gridH * _rows[ri].HeightFactor);
                if (ri == _rows.Count - 1)
                    rh = Math.Max(rh, ClientSize.Height - y);
                y += rh;
                rowTops[ri + 1] = y;
            }

            for (int ci = 0; ci < _cols.Count; ci++)
            {
                MatrixColumn c = _cols[ci];
                RectangleF rect = new RectangleF(RowLabelWidth + ci * colW, 0, colW, HeaderH);
                Color headerBack = HeaderBackFor(c);
                using (SolidBrush b = new SolidBrush(headerBack))
                    g.FillRectangle(b, rect);
                int n = CountInColumn(c.Id);
                string header = c.Title.ToUpperInvariant();
                bool overWip = c.WipLimit > 0 && n > c.WipLimit;
                if (c.WipLimit > 0)
                    header = header + "  " + n + "/" + c.WipLimit;
                else
                    header = header + "  (" + n + ")";
                Color headerFg = overWip ? MatrixColors.HeaderTextWip : MatrixColors.HeaderText;
                TextRenderer.DrawText(g, header, _fontHeader, Rectangle.Round(rect), headerFg,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }

            for (int ri = 0; ri < _rows.Count; ri++)
            {
                MatrixRow row = _rows[ri];
                float rh = rowTops[ri + 1] - rowTops[ri];
                y = rowTops[ri];

                // Original: full row-label gradient (peach/yellow/green) вЂ” no dark accent strip
                RectangleF labelRect = new RectangleF(0, y, RowLabelWidth, rh);
                using (LinearGradientBrush brush = new LinearGradientBrush(labelRect, AreaColor1(row.Importance), AreaColor2(row.Importance), LinearGradientMode.Vertical))
                    g.FillRectangle(brush, labelRect);
                DrawVerticalLabel(g, row.Title.ToUpperInvariant(), labelRect);

                for (int ci = 0; ci < _cols.Count; ci++)
                {
                    MatrixColumn col = _cols[ci];
                    RectangleF cellRect = new RectangleF(RowLabelWidth + ci * colW, y, colW, rh);
                    g.FillRectangle(_brushWhite, cellRect);

                    string key = Key(row.Importance, col.Id);
                    if (_dropCellKey == key)
                        g.DrawRectangle(_penDrop, cellRect.X + 1, cellRect.Y + 1, cellRect.Width - 3, cellRect.Height - 3);

                    List<TaskItem> list = _cells.ContainsKey(key) ? _cells[key] : new List<TaskItem>();
                    int visible = VisibleSlots(cellRect.Height);
                    int scroll = GetScroll(key);
                    if (scroll > Math.Max(0, list.Count - visible)) scroll = Math.Max(0, list.Count - visible);

                    float contentW = cellRect.Width - Pad * 2 - (list.Count > visible ? ScrollBarW : 0);
                    float iy = cellRect.Y + Pad;
                    for (int i = scroll; i < list.Count; i++)
                    {
                        RectangleF itemRect = new RectangleF(cellRect.X + Pad, iy, contentW, ItemH);
                        if (itemRect.Bottom > cellRect.Bottom - 1) break;
                        DrawItem(g, list[i], itemRect, row.Importance);
                        iy += ItemStep;
                    }

                    if (_dropCellKey == key && _dropInsertIndex >= 0)
                        DrawInsertMarker(g, cellRect, list, scroll, contentW, _dropInsertIndex);

                    if (list.Count > visible)
                        DrawCellScroll(g, cellRect, key, list.Count, visible, scroll);
                }
            }

            // Shared 1px hairlines once (adjacent DrawRectangle was painting 2px doubles)
            DrawMatrixGridLines(g, colW, rowTops);
        }

        void DrawMatrixGridLines(Graphics g, float colW, float[] rowTops)
        {
            var oldSmooth = g.SmoothingMode;
            var oldPixel = g.PixelOffsetMode;
            g.SmoothingMode = SmoothingMode.None;
            g.PixelOffsetMode = PixelOffsetMode.None;
            try
            {
                using (var brush = new SolidBrush(MatrixColors.GridLine))
                {
                    int right = ClientSize.Width - 1;
                    int bottom = (int)Math.Round(rowTops[rowTops.Length - 1]) - 1;
                    if (bottom < HeaderH) bottom = ClientSize.Height - 1;

                    // Outer frame
                    g.FillRectangle(brush, 0, 0, right + 1, 1);                 // top
                    g.FillRectangle(brush, 0, bottom, right + 1, 1);             // bottom
                    g.FillRectangle(brush, 0, 0, 1, bottom + 1);                 // left
                    g.FillRectangle(brush, right, 0, 1, bottom + 1);             // right

                    // Header / body separator
                    g.FillRectangle(brush, 0, HeaderH - 1, right + 1, 1);

                    // Vertical: row-label | cells, then each column edge (once)
                    g.FillRectangle(brush, RowLabelWidth - 1, 0, 1, bottom + 1);
                    for (int ci = 1; ci < _cols.Count; ci++)
                    {
                        int x = (int)Math.Round(RowLabelWidth + ci * colW) - 1;
                        g.FillRectangle(brush, x, 0, 1, bottom + 1);
                    }

                    // Horizontal: between importance rows (once)
                    for (int ri = 1; ri < rowTops.Length - 1; ri++)
                    {
                        int yLine = (int)Math.Round(rowTops[ri]) - 1;
                        g.FillRectangle(brush, 0, yLine, right + 1, 1);
                    }
                }
            }
            finally
            {
                g.SmoothingMode = oldSmooth;
                g.PixelOffsetMode = oldPixel;
            }
        }

        void DrawInsertMarker(Graphics g, RectangleF cellRect, List<TaskItem> list, int scroll, float contentW, int insertIndex)
        {
            float lineY = cellRect.Y + Pad;
            if (insertIndex <= scroll)
                lineY = cellRect.Y + Pad;
            else
            {
                int shown = 0;
                for (int i = scroll; i < list.Count && i < insertIndex; i++)
                {
                    float bottom = cellRect.Y + Pad + shown * ItemStep + ItemH;
                    if (bottom > cellRect.Bottom - 1) break;
                    lineY = bottom; // shared border with next item
                    shown++;
                }
                if (insertIndex >= list.Count)
                    lineY = cellRect.Y + Pad + shown * ItemStep;
            }
            float x1 = cellRect.X + Pad;
            float x2 = cellRect.X + Pad + contentW;
            g.DrawLine(_penDrop, x1, lineY, x2, lineY);
            g.DrawLine(_penDrop, x1, lineY - 3, x1, lineY + 3);
            g.DrawLine(_penDrop, x2, lineY - 3, x2, lineY + 3);
        }

        int VisibleSlots(float cellH)
        {
            return Math.Max(1, (int)((cellH - Pad * 2 + ItemStep) / (ItemStep)));
        }

        /// <summary>Index in cell list where a drop at <paramref name="pt"/> should insert (before that item, or Count to append).</summary>
        int InsertIndexAt(string key, RectangleF cellRect, Point pt)
        {
            List<TaskItem> list;
            if (!_cells.TryGetValue(key, out list) || list == null || list.Count == 0)
                return 0;
            int scroll = GetScroll(key);
            float contentW = cellRect.Width - Pad * 2 - (list.Count > VisibleSlots(cellRect.Height) ? ScrollBarW : 0);
            float iy = cellRect.Y + Pad;
            for (int i = scroll; i < list.Count; i++)
            {
                RectangleF itemRect = new RectangleF(cellRect.X + Pad, iy, contentW, ItemH);
                if (itemRect.Bottom > cellRect.Bottom - 1)
                    return i; // insert before first clipped (not append past scroll window)
                float mid = itemRect.Y + itemRect.Height / 2f;
                if (pt.Y < mid) return i;
                iy += ItemStep;
            }
            return list.Count;
        }

        string FindCellKey(TaskItem task)
        {
            if (task == null) return null;
            foreach (KeyValuePair<string, List<TaskItem>> kv in _cells)
            {
                for (int i = 0; i < kv.Value.Count; i++)
                {
                    TaskItem t = kv.Value[i];
                    if (t == task) return kv.Key;
                    if (t != null && !string.IsNullOrEmpty(task.EntryId)
                        && string.Equals(t.EntryId, task.EntryId, StringComparison.Ordinal))
                        return kv.Key;
                }
            }
            return null;
        }

        static bool SameTask(TaskItem a, TaskItem b)
        {
            if (a == null || b == null) return false;
            if (ReferenceEquals(a, b)) return true;
            return !string.IsNullOrEmpty(a.EntryId)
                && string.Equals(a.EntryId, b.EntryId, StringComparison.Ordinal);
        }

        int GetScroll(string key)
        {
            int s;
            return _cellScroll.TryGetValue(key, out s) ? s : 0;
        }

        int ScrollWidthFor(string key)
        {
            bool hot = _scrollDragging
                || string.Equals(key, _scrollHotKey, StringComparison.Ordinal)
                || string.Equals(key, _scrollDragKey, StringComparison.Ordinal);
            return hot ? ScrollBarWHot : ScrollBarW;
        }

        void ScrollMetrics(RectangleF cell, string key, int total, int visible, int scroll,
            out RectangleF track, out RectangleF thumb)
        {
            int barW = ScrollWidthFor(key);
            float trackX = cell.Right - barW - 1;
            float trackY = cell.Y + 3;
            float trackH = Math.Max(8, cell.Height - 6);
            track = new RectangleF(trackX, trackY, barW, trackH);
            float thumbH = Math.Max(12, trackH * visible / (float)Math.Max(total, 1));
            if (thumbH > trackH) thumbH = trackH;
            float maxScroll = Math.Max(1, total - visible);
            float thumbY = trackY + (trackH - thumbH) * (scroll / maxScroll);
            thumb = new RectangleF(trackX, thumbY, barW, thumbH);
        }

        /// <summary>
        /// Idle: 4px hairline + soft thumb (original elegant inactive look).
        /// Hover/drag: widens to 10px so the thumb is easy to grab.
        /// </summary>
        void DrawCellScroll(Graphics g, RectangleF cell, string key, int total, int visible, int scroll)
        {
            RectangleF track, thumb;
            ScrollMetrics(cell, key, total, visible, scroll, out track, out thumb);
            bool hot = ScrollWidthFor(key) > ScrollBarW;

            var oldSmooth = g.SmoothingMode;
            var oldPixel = g.PixelOffsetMode;
            g.SmoothingMode = SmoothingMode.None;
            g.PixelOffsetMode = PixelOffsetMode.None;
            try
            {
                if (hot)
                {
                    using (var trackBrush = new SolidBrush(MatrixColors.ScrollTrack))
                        g.FillRectangle(trackBrush, track);
                }
                else
                {
                    // Idle hairline — barely visible, original aesthetic
                    float mid = track.X + track.Width / 2f;
                    g.DrawLine(_penScrollTrack, mid, track.Y, mid, track.Bottom);
                }

                Color thumbColor = hot ? MatrixColors.ScrollThumbHot : MatrixColors.ScrollThumb;
                using (var tb = new SolidBrush(thumbColor))
                using (GraphicsPath path = RoundRect(thumb, hot ? 3f : 1.5f))
                    g.FillPath(tb, path);
            }
            finally
            {
                g.SmoothingMode = oldSmooth;
                g.PixelOffsetMode = oldPixel;
            }
        }

        bool HitTestScroll(Point pt, out string key, out RectangleF cell, out RectangleF track, out RectangleF thumb,
            out int total, out int visible, out int scroll)
        {
            key = null;
            cell = track = thumb = RectangleF.Empty;
            total = visible = scroll = 0;
            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem task;
            if (!HitTest(pt, out imp, out col, out task, out cell) || col == null)
                return false;
            key = Key(imp, col.Id);
            List<TaskItem> list;
            if (!_cells.TryGetValue(key, out list) || list == null) return false;
            total = list.Count;
            visible = VisibleSlots(cell.Height);
            if (total <= visible) return false;
            scroll = GetScroll(key);
            ScrollMetrics(cell, key, total, visible, scroll, out track, out thumb);
            // Generous hit zone on the right edge even when thumb is thin
            RectangleF hit = new RectangleF(cell.Right - ScrollBarWHot - ScrollHitPad - 1, cell.Y,
                ScrollBarWHot + ScrollHitPad + 2, cell.Height);
            return hit.Contains(pt);
        }

        void ApplyScrollFromThumbY(string key, RectangleF cell, int total, int visible, float thumbTop)
        {
            RectangleF track, thumb;
            ScrollMetrics(cell, key, total, visible, 0, out track, out thumb);
            float travel = Math.Max(1f, track.Height - thumb.Height);
            float rel = (thumbTop - track.Y) / travel;
            if (rel < 0) rel = 0;
            if (rel > 1) rel = 1;
            int maxScroll = Math.Max(0, total - visible);
            int s = (int)Math.Round(rel * maxScroll);
            if (s < 0) s = 0;
            if (s > maxScroll) s = maxScroll;
            _cellScroll[key] = s;
            Invalidate();
        }

        static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            float d = radius * 2f;
            var path = new GraphicsPath();
            if (d > r.Height) d = r.Height;
            if (d > r.Width) d = r.Width;
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        void DrawVerticalLabel(Graphics g, string text, RectangleF rect)
        {
            GraphicsState state = g.Save();
            g.TranslateTransform(rect.X + rect.Width / 2f, rect.Y + rect.Height / 2f);
            g.RotateTransform(-90);
            // Original importance labels: caps, calm regular weight
            using (StringFormat sf = new StringFormat())
            {
                sf.Alignment = StringAlignment.Center;
                sf.LineAlignment = StringAlignment.Center;
                RectangleF r = new RectangleF(-rect.Height / 2f, -rect.Width / 2f, rect.Height, rect.Width);
                using (var brush = new SolidBrush(MatrixColors.Text))
                    g.DrawString(text, _fontItem, brush, r, sf);
            }
            g.Restore(state);
        }

        /// <summary>Refresh pens/brushes after theme change.</summary>
        public void ApplyTheme()
        {
            BackColor = MatrixColors.PaneBack;
            _penGrid.Color = MatrixColors.GridLine;
            _penDrop.Color = MatrixColors.SelectionBorder;
            _penScrollTrack.Color = MatrixColors.GridLine;
            _brushWhite.Color = MatrixColors.PaneBack;
            Invalidate();
        }

        static Color HeaderBackFor(MatrixColumn c)
        {
            if (c == null) return MatrixColors.HeaderBack;
            if (c.Period == PeriodType.Overdue) return MatrixColors.OverdueHeader;
            if (c.Period == PeriodType.EarlierWeek) return MatrixColors.EarlierHeader;
            if (c.IsToday || c.Period == PeriodType.Today) return MatrixColors.TodayHeader;
            if (c.Period == PeriodType.EisenhowerDo) return MatrixColors.EisenhowerDo;
            if (c.Period == PeriodType.EisenhowerSchedule) return MatrixColors.EisenhowerSchedule;
            if (c.Period == PeriodType.EisenhowerDelegate) return MatrixColors.EisenhowerDelegate;
            if (c.Period == PeriodType.EisenhowerEliminate) return MatrixColors.EisenhowerEliminate;
            return MatrixColors.HeaderBack;
        }

        static void EnsureIcons()
        {
            if (_iconsLoaded) return;
            _iconsLoaded = true;
            _taskIcon = LoadIcon("icon_task_16.png", "task_16.png");
            _mailIcon = LoadIcon("mail_16.png");
            _meetingIcon = LoadIcon("event_16.png", "calendar_16.png");
            _userIcon = LoadIcon("delegated_16.png", "user_16.png");
            _alarmIcon = LoadIcon("icon_alarm_16.png");
            _recurIcon = LoadIcon("taskcracker_icon_recurrence.png");
            _stateNotStarted = LoadIcon("notstarted_16.png");
            _stateInProgress = LoadIcon("inprogress_16.png");
            _stateWaiting = LoadIcon("waiting_16.png");
            _stateDeferred = LoadIcon("paused_16.png");
            _menuComplete = LoadIcon("taskcracker_icon_Complete.png");
            _menuDelete = LoadIcon("taskcracker_icon_Delete.png");
            _menuRename = LoadIcon("taskcracker_icon_Rename.png");
            _menuOpen = LoadIcon("taskcracker_icon_open.png");
            _menuCategories = LoadIcon("categories.png");
            _menuLater = LoadIcon("later_16.png");
            _menuNext = LoadIcon("next.png");
            _menuNewTask = LoadIcon("icon_task_16.png", "task_16.png");
            for (int i = 0; i < 4; i++)
            {
                int n = i + 1;
                _progressBlue[i] = LoadIcon("icon_progress_blue_" + n + ".png");
                _progressGreen[i] = LoadIcon("icon_progress_green_" + n + ".png");
                _progressRed[i] = LoadIcon("icon_progress_red_" + n + ".png");
            }
        }

        static Image LoadIcon(params string[] names)
        {
            string root = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "";
            string local = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TaskCrackerClone");
            string extract = @"H:\Dev\TaskCracker for Outlook\_extract\ui-dump\bitmaps";
            foreach (string name in names)
            {
                foreach (string dir in new[] {
                    root,
                    Path.Combine(root, "bitmaps"),
                    local,
                    Path.Combine(local, "bitmaps"),
                    extract
                })
                {
                    try
                    {
                        string p = Path.Combine(dir, name);
                        if (File.Exists(p)) return Image.FromFile(p);
                    }
                    catch { }
                }
            }
            return null;
        }

        void DrawItem(Graphics g, TaskItem task, RectangleF rect, ImportanceLevel rowImp)
        {
            EnsureIcons();
            AppSettings opt = AppSettings.Inst;
            bool over = object.ReferenceEquals(task, _hoverTask);
            bool sel = object.ReferenceEquals(task, _selected);
            bool canceled = IsCanceled(task) || task.Complete || task.State == TaskState.Completed;
            Color back = canceled ? MatrixColors.CanceledItem : ItemBack(rowImp, over || sel);
            Color border = sel ? MatrixColors.SelectionBorder : (canceled ? MatrixColors.HighItemBorder : ItemBorder(rowImp));
            using (SolidBrush b = new SolidBrush(back))
                g.FillRectangle(b, rect);
            using (Pen p = new Pen(border, sel ? 1.5f : 1f))
                g.DrawRectangle(p, rect.X, rect.Y, rect.Width - 1, rect.Height - 1);

            // Right: category strips вЂ” original Office2013: X=(int)Right-(i+1)*CATEGORY_MARK_WIDTH (5), full Height
            float right = rect.Right - 1;
            if (opt.ShowCategories)
            {
                Color[] marks = MatrixModel.ColorsForCategories(task.Categories);
                if (marks.Length == 0 && !task.CategoryColor.IsEmpty)
                    marks = new[] { task.CategoryColor };
                if (marks.Length > 0)
                {
                    DrawCategoryMarks(g, rect, marks);
                    right = rect.Right - marks.Length * CatRightMark - 2;
                }
            }
            if (opt.ShowTaskProgress && task.PercentComplete > 0)
            {
                Image prog = ProgressIcon(rowImp, task.PercentComplete);
                if (prog != null)
                {
                    // Progress bitmaps are 15Г—9 вЂ” keep native aspect (not square IconSize)
                    right -= prog.Width + 2;
                    DrawGlyphNative(g, prog, right, rect);
                }
            }

            // Left accent: MIT (gold) / ask-after overdue (orange)
            bool askOverdue = opt.EnableWaitingFollowUp && task.AskAfter.HasValue
                && task.AskAfter.Value.Date < DateTime.Today
                && !canceled
                && MatrixModel.EffectiveState(task) == TaskState.Waiting;
            if (opt.EnableMitFocus && task.IsMit)
                g.FillRectangle(_brushMit, rect.X, rect.Y, 3, rect.Height);
            else if (askOverdue)
                g.FillRectangle(_brushAsk, rect.X, rect.Y, 3, rect.Height);

            // Left: ItemPic (task/flag) вЂ” settingsShowTaskFlag toggles ALL kinds (task + flagged mail + meeting)
            float x = rect.X + 2;
            if (opt.EnableMitFocus && task.IsMit)
            {
                g.DrawString("\u2605", _fontStar, _brushMitStar, x, rect.Y + 1);
                x += 12;
            }
            if (opt.ShowTaskFlagIcon)
            {
                Image icon = task.Kind == ItemKind.Mail ? _mailIcon
                    : task.Kind == ItemKind.Meeting ? _meetingIcon
                    : _taskIcon;
                x = DrawGlyphOrBox(g, icon, x, rect, task.Kind);
            }
            if (opt.ShowAssignee && task.IsDelegated)
                x = DrawGlyphOrSkip(g, _userIcon, x, rect);
            if (opt.ShowReminders && task.HasReminder)
                x = DrawGlyphOrSkip(g, _alarmIcon, x, rect);
            if (opt.ShowRecurrence && task.IsRecurring)
                x = DrawGlyphOrSkip(g, _recurIcon, x, rect);
            // Task + flagged mail share OlTaskStatus вЂ” show state glyph for both
            if (opt.ShowTaskState && (task.Kind == ItemKind.Task || task.Kind == ItemKind.Mail))
            {
                Image st = StateIcon(task.State);
                if (st != null) x = DrawGlyphOrSkip(g, st, x, rect);
            }

            // Label: folder regular + subject bold when ShowFolderName (original FirstLabel / itemTitleFontBold)
            Color textColor = canceled ? Color.FromArgb(160, 40, 40)
                : askOverdue ? Color.FromArgb(180, 70, 10)
                : (MatrixModel.IsOverdue(task, DateTime.Now) ? MatrixColors.OverdueText : MatrixColors.Text);
            int textW = Math.Max(8, (int)(right - x - 2));
            Font fontReg = canceled ? _fontItemStrike : _fontItem;
            Font fontBold = canceled ? _fontItemBoldStrike : _fontItemBold;
            string subject = task.Subject ?? "";
            bool folderOn = opt.ShowFolderName && !string.IsNullOrEmpty(task.FolderName);

            if (folderOn)
            {
                string prefix = task.FolderName + " | ";
                Size prefSize = TextRenderer.MeasureText(g, prefix, fontReg,
                    new Size(textW, (int)rect.Height),
                    TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
                int prefW = Math.Min(prefSize.Width, textW);
                TextRenderer.DrawText(g, prefix, fontReg,
                    new Rectangle((int)x, (int)rect.Y, prefW, (int)rect.Height), textColor,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
                int rem = textW - prefW;
                if (rem > 4)
                {
                    TextRenderer.DrawText(g, subject, fontBold,
                        new Rectangle((int)x + prefW, (int)rect.Y, rem, (int)rect.Height), textColor,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
            }
            else
            {
                // Without folder prefix, title stays regular (original itemTitleFont)
                TextRenderer.DrawText(g, subject, fontReg,
                    new Rectangle((int)x, (int)rect.Y, textW, (int)rect.Height), textColor,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
        }

        /// <summary>
        /// Original Office2013CellItemRenderer.DrawItem:
        ///   markW = CATEGORY_MARK_WIDTH (5);
        ///   X = (int)Right - markW - i*markW;  Y = (int)Top;  Size = (markW, (int)Height)
        /// Marks cover the item's right edge (no 1px gap). Full 5px colour fill;
        /// grey hairline only between adjacent marks (original also DrawRectangle per mark вЂ”
        /// that ate 1px/side and made strips look thinner/shifted; we keep solid fill).
        /// </summary>
        void DrawCategoryMarks(Graphics g, RectangleF itemRect, Color[] marks)
        {
            if (marks == null || marks.Length == 0) return;
            int markW = CatRightMark;
            int right = (int)itemRect.Right;
            int top = (int)itemRect.Top;
            int h = Math.Max(1, (int)itemRect.Height);

            var oldSmooth = g.SmoothingMode;
            var oldPixel = g.PixelOffsetMode;
            g.SmoothingMode = SmoothingMode.None;
            g.PixelOffsetMode = PixelOffsetMode.None;
            try
            {
                for (int i = 0; i < marks.Length; i++)
                {
                    // i=0 nearest the right edge (same order as original)
                    int x = right - markW - i * markW;
                    using (SolidBrush sb = new SolidBrush(marks[i]))
                        g.FillRectangle(sb, x, top, markW, h);
                }
                for (int i = 1; i < marks.Length; i++)
                {
                    int x = right - i * markW;
                    g.DrawLine(_penCatBorder, x, top, x, top + h - 1);
                }
            }
            finally
            {
                g.SmoothingMode = oldSmooth;
                g.PixelOffsetMode = oldPixel;
            }
        }

        float DrawGlyphOrBox(Graphics g, Image icon, float x, RectangleF rect, ItemKind kind)
        {
            if (icon != null)
            {
                DrawGlyph(g, icon, x, rect);
                return x + IconStep;
            }
            Color glyph = kind == ItemKind.Mail ? Color.FromArgb(180, 100, 40)
                : kind == ItemKind.Meeting ? Color.FromArgb(40, 140, 80)
                : Color.FromArgb(80, 160, 80);
            int cy = (int)(rect.Y + (rect.Height - CatChip) / 2f);
            using (SolidBrush sb = new SolidBrush(glyph))
                g.FillRectangle(sb, (int)x, cy, CatChip, CatChip);
            return x + IconStep;
        }

        float DrawGlyphOrSkip(Graphics g, Image icon, float x, RectangleF rect)
        {
            if (icon == null) return x;
            DrawGlyph(g, icon, x, rect);
            return x + IconStep;
        }

        void DrawGlyph(Graphics g, Image icon, float x, RectangleF rect)
        {
            // Upscale 16×16 assets to IconSize on high-DPI displays
            int w = IconSize;
            int h = IconSize;
            int iy = (int)(rect.Y + (rect.Height - h) / 2f);
            var oldInterp = g.InterpolationMode;
            var oldPixel = g.PixelOffsetMode;
            g.InterpolationMode = _dpiScale > 1.01f ? InterpolationMode.HighQualityBilinear : InterpolationMode.NearestNeighbor;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.DrawImage(icon, new Rectangle((int)x, iy, w, h));
            g.InterpolationMode = oldInterp;
            g.PixelOffsetMode = oldPixel;
        }

        void DrawGlyphNative(Graphics g, Image icon, float x, RectangleF rect)
        {
            int w = Math.Max(1, (int)Math.Round(icon.Width * _dpiScale));
            int h = Math.Max(1, (int)Math.Round(icon.Height * _dpiScale));
            int iy = (int)(rect.Y + (rect.Height - h) / 2f);
            var oldInterp = g.InterpolationMode;
            var oldPixel = g.PixelOffsetMode;
            g.InterpolationMode = _dpiScale > 1.01f ? InterpolationMode.HighQualityBilinear : InterpolationMode.NearestNeighbor;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.DrawImage(icon, new Rectangle((int)x, iy, w, h));
            g.InterpolationMode = oldInterp;
            g.PixelOffsetMode = oldPixel;
        }

        static Image StateIcon(TaskState s)
        {
            switch (s)
            {
                case TaskState.InProgress: return _stateInProgress;
                case TaskState.Waiting: return _stateWaiting;
                case TaskState.Deferred: return _stateDeferred;
                case TaskState.NotStarted: return _stateNotStarted;
                default: return null;
            }
        }

        static Image ProgressIcon(ImportanceLevel row, int percent)
        {
            int idx = percent <= 25 ? 0 : percent <= 50 ? 1 : percent <= 75 ? 2 : 3;
            Image[] set = row == ImportanceLevel.High ? _progressRed
                : row == ImportanceLevel.Low ? _progressGreen
                : _progressBlue;
            return set[idx];
        }

        static bool IsCanceled(TaskItem task)
        {
            string s = task.Subject ?? "";
            return s.StartsWith("Canceled:", StringComparison.OrdinalIgnoreCase)
                || s.StartsWith("РћС‚РјРµРЅРµРЅРѕ:", StringComparison.OrdinalIgnoreCase)
                || s.StartsWith("Cancelled:", StringComparison.OrdinalIgnoreCase);
        }

        static Color Accent(ImportanceLevel i)
        {
            if (i == ImportanceLevel.High) return MatrixColors.AccentHigh;
            if (i == ImportanceLevel.Low) return MatrixColors.AccentLow;
            return MatrixColors.AccentNormal;
        }
        static Color AreaColor1(ImportanceLevel i)
        {
            if (i == ImportanceLevel.High) return MatrixColors.High1;
            if (i == ImportanceLevel.Low) return MatrixColors.Low1;
            return MatrixColors.Normal1;
        }
        static Color AreaColor2(ImportanceLevel i)
        {
            if (i == ImportanceLevel.High) return MatrixColors.High2;
            if (i == ImportanceLevel.Low) return MatrixColors.Low2;
            return MatrixColors.Normal2;
        }
        static Color CellTint(ImportanceLevel i)
        {
            if (i == ImportanceLevel.High) return Color.FromArgb(255, 248, 248);
            if (i == ImportanceLevel.Low) return Color.FromArgb(246, 255, 246);
            return Color.FromArgb(255, 255, 245);
        }
        static Color ItemBack(ImportanceLevel i, bool over)
        {
            if (i == ImportanceLevel.High) return over ? MatrixColors.HighItemOver : MatrixColors.HighItem;
            if (i == ImportanceLevel.Low) return over ? MatrixColors.LowItemOver : MatrixColors.LowItem;
            return over ? MatrixColors.NormalItemOver : MatrixColors.NormalItem;
        }
        static Color ItemBorder(ImportanceLevel i)
        {
            if (i == ImportanceLevel.High) return MatrixColors.HighItemBorder;
            if (i == ImportanceLevel.Low) return MatrixColors.LowItemBorder;
            return MatrixColors.NormalItemBorder;
        }

        bool HitTest(Point pt, out ImportanceLevel imp, out MatrixColumn col, out TaskItem task, out RectangleF cellRect)
        {
            imp = ImportanceLevel.Normal;
            col = null;
            task = null;
            cellRect = RectangleF.Empty;
            if (_cols.Count == 0 || _rows.Count == 0) return false;
            if (pt.X < RowLabelWidth || pt.Y < HeaderH) return false;

            int gridW = Math.Max(S(BaseMinGridW), ClientSize.Width - RowLabelWidth);
            int gridH = Math.Max(S(BaseMinGridH), ClientSize.Height - HeaderH);
            float colW = (float)gridW / _cols.Count;
            int ci = (int)((pt.X - RowLabelWidth) / colW);
            if (ci < 0 || ci >= _cols.Count) return false;
            col = _cols[ci];

            float y = HeaderH;
            for (int ri = 0; ri < _rows.Count; ri++)
            {
                float rh = Math.Max(S(BaseMinRowH), gridH * _rows[ri].HeightFactor);
                if (ri == _rows.Count - 1) rh = Math.Max(rh, ClientSize.Height - y);
                if (pt.Y >= y && pt.Y < y + rh)
                {
                    imp = _rows[ri].Importance;
                    cellRect = new RectangleF(RowLabelWidth + ci * colW, y, colW, rh);
                    string key = Key(imp, col.Id);
                    List<TaskItem> list = _cells[key];
                    int visible = VisibleSlots(cellRect.Height);
                    int scroll = GetScroll(key);
                    float contentW = cellRect.Width - Pad * 2 - (list.Count > visible ? ScrollBarW : 0);
                    float iy = cellRect.Y + Pad;
                    for (int i = scroll; i < list.Count; i++)
                    {
                        RectangleF itemRect = new RectangleF(cellRect.X + Pad, iy, contentW, ItemH);
                        if (itemRect.Bottom > cellRect.Bottom - 1) break;
                        if (itemRect.Contains(pt)) { task = list[i]; return true; }
                        iy += ItemStep;
                    }
                    return true;
                }
                y += rh;
            }
            return false;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);

            if (_scrollDragging && e.Button == MouseButtons.Left && !string.IsNullOrEmpty(_scrollDragKey))
            {
                ApplyScrollFromThumbY(_scrollDragKey, _scrollDragCell, _scrollDragTotal, _scrollDragVisible,
                    e.Y - _scrollDragThumbOffset);
                Cursor = Cursors.SizeNS;
                return;
            }

            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem task;
            RectangleF cell;
            HitTest(e.Location, out imp, out col, out task, out cell);
            _hoverCellKey = col != null ? Key(imp, col.Id) : null;

            string sk;
            RectangleF scell, track, thumb;
            int total, visible, scroll;
            bool overScroll = HitTestScroll(e.Location, out sk, out scell, out track, out thumb,
                out total, out visible, out scroll);
            string prevHot = _scrollHotKey;
            _scrollHotKey = overScroll ? sk : null;
            if (!string.Equals(prevHot, _scrollHotKey, StringComparison.Ordinal))
                Invalidate();

            if (overScroll)
            {
                Cursor = Cursors.SizeNS;
                if (_hoverTask != null)
                {
                    _hoverTask = null;
                    HideHoverTip();
                    Invalidate();
                }
            }
            else if (!object.ReferenceEquals(task, _hoverTask))
            {
                _hoverTask = task;
                Cursor = task != null ? Cursors.Hand : Cursors.Default;
                UpdateHoverTip(task, e.Location);
                Invalidate();
            }
            else if (task == null)
                Cursor = Cursors.Default;

            // Drag only after threshold вЂ” preserves click/double-click
            if (!_dragging && !_scrollDragging && _pressTask != null && e.Button == MouseButtons.Left)
            {
                int dx = Math.Abs(e.X - _pressPoint.X);
                int dy = Math.Abs(e.Y - _pressPoint.Y);
                if (dx >= DragThreshold || dy >= DragThreshold)
                {
                    CancelPendingRename();
                    HideHoverTip();
                    BeginDrag(_pressTask);
                }
            }
        }

        void UpdateHoverTip(TaskItem task, Point mouse)
        {
            _tipMouse = mouse;
            if (task == null)
            {
                HideHoverTip();
                return;
            }
            // Already showing / pending this task вЂ” keep waiting or stay visible
            if (object.ReferenceEquals(task, _tipPending))
                return;
            // New target: hide current, start delay (original does not pop instantly)
            try { _tipTimer.Stop(); } catch { }
            try { _tip.HideTip(); } catch { }
            _tipTask = null;
            _tipPending = task;
            if (NeedBodyPreview != null) NeedBodyPreview(task);
            _tipTimer.Start();
        }

        void ShowPendingHoverTip()
        {
            TaskItem task = _tipPending;
            if (task == null || !object.ReferenceEquals(task, _hoverTask)) return;
            _tipTask = task;
            // Refresh body if preview arrived during delay
            if (NeedBodyPreview != null && task.BodyPreview == null) NeedBodyPreview(task);
            string title = task.Subject ?? "";
            string details = FormatToolTipDetails(task);
            try { _tip.ShowTip(title, details, PointToScreen(_tipMouse)); } catch { }
        }

        void HideHoverTip()
        {
            try { _tipTimer.Stop(); } catch { }
            _tipPending = null;
            _tipTask = null;
            try { _tip.HideTip(); } catch { }
        }

        static string FormatToolTipDetails(TaskItem task)
        {
            var sb = new System.Text.StringBuilder();
            if (AppSettings.Inst.EnableMitFocus && task.IsMit)
                sb.AppendLine("\u2605 MIT");
            if (AppSettings.Inst.EnableWaitingFollowUp && task.AskAfter.HasValue)
            {
                string ask = task.AskAfter.Value.ToString("dd.MM.yyyy");
                if (task.AskAfter.Value.Date < DateTime.Today)
                    sb.Append(I18n.AskAfterOverdue).Append(": ").AppendLine(ask);
                else
                    sb.Append(I18n.AskAfter.TrimEnd('\u2026', '.') ).Append(": ").AppendLine(ask);
            }
            string cats = (task.Categories ?? "").Trim();
            if (!string.IsNullOrEmpty(cats))
            {
                if (sb.Length > 0) sb.AppendLine();
                sb.Append(I18n.ToolTipCategories).Append(": ").AppendLine(cats);
            }
            string body = task.BodyPreview ?? "";
            if (!string.IsNullOrWhiteSpace(body))
            {
                if (sb.Length > 0) sb.AppendLine();
                if (body.Length > 900) body = body.Substring(0, 900).TrimEnd() + "\u2026";
                sb.Append(body);
            }
            return sb.ToString().TrimEnd();
        }

        void BeginDrag(TaskItem task)
        {
            if (task == null) return;
            _dragging = true;
            _dragTask = task;
            AddinLog.Info("DragBegin kind=" + task.Kind + " subj=" + Trunc(task.Subject, 60) +
                " due=" + (task.DueDate.HasValue ? task.DueDate.Value.ToString("yyyy-MM-dd") : "-") +
                " imp=" + task.Importance);
            ShowDragGhost(task);
            try
            {
                var data = new DataObject();
                // Text is the most reliable OLE format inside Outlook CTP
                string id = task.EntryId ?? "";
                data.SetData(DataFormats.UnicodeText, true, "TC|" + id);
                data.SetData(DataFormats.Text, true, "TC|" + id);
                try { data.SetData(typeof(TaskItem), task); } catch { }
                DoDragDrop(data, DragDropEffects.Move);
            }
            catch (Exception ex)
            {
                AddinLog.Error("Drag", ex);
            }
            finally
            {
                HideDragGhost();
                _dropCellKey = null;
                _dropInsertIndex = -1;
                _pressTask = null;
                _dragTask = null;
                _dragging = false;
                Invalidate();
            }
        }

        static string Trunc(string s, int n)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace('\r', ' ').Replace('\n', ' ');
            return s.Length <= n ? s : s.Substring(0, n) + "\u2026";
        }

        void ShowDragGhost(TaskItem task)
        {
            HideDragGhost();
            ImportanceLevel imp = task.Importance;
            Color back = ItemBack(imp, true);
            Color border = ItemBorder(imp);
            _dragGhost = new ItemMoveForm();
            _dragGhost.Bind(task.Subject ?? "", back, border, task.CategoryColor, task.Categories);
            Point p = Cursor.Position;
            _dragGhost.Location = new Point(p.X + 12, p.Y + 10);
            _dragGhost.Show();
        }

        void HideDragGhost()
        {
            if (_dragGhost == null) return;
            try { _dragGhost.Close(); } catch { }
            try { _dragGhost.Dispose(); } catch { }
            _dragGhost = null;
        }

        void TrackDragGhost()
        {
            if (_dragGhost == null || _dragGhost.IsDisposed) return;
            Point p = Cursor.Position;
            _dragGhost.Location = new Point(p.X + 12, p.Y + 10);
        }

        protected override void OnGiveFeedback(GiveFeedbackEventArgs e)
        {
            base.OnGiveFeedback(e);
            e.UseDefaultCursors = false;
            Cursor.Current = Cursors.Hand;
            TrackDragGhost();
        }

        protected override void OnQueryContinueDrag(QueryContinueDragEventArgs e)
        {
            base.OnQueryContinueDrag(e);
            TrackDragGhost();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem task;
            RectangleF cell;
            if (!HitTest(e.Location, out imp, out col, out task, out cell) || col == null) return;
            string key = Key(imp, col.Id);
            List<TaskItem> list = _cells.ContainsKey(key) ? _cells[key] : null;
            if (list == null || list.Count == 0) return;
            int visible = VisibleSlots(cell.Height);
            if (list.Count <= visible) return;
            int scroll = GetScroll(key) - Math.Sign(e.Delta);
            scroll = Math.Max(0, Math.Min(list.Count - visible, scroll));
            _cellScroll[key] = scroll;
            Invalidate();
            ((HandledMouseEventArgs)e).Handled = true;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (_editBox != null)
            {
                // Click outside editor в†’ commit
                if (!_editBox.Bounds.Contains(e.Location))
                    EndInlineRename(true);
                return;
            }

            if (e.Button == MouseButtons.Left)
            {
                string sk;
                RectangleF scell, track, thumb;
                int total, visible, scroll;
                if (HitTestScroll(e.Location, out sk, out scell, out track, out thumb,
                    out total, out visible, out scroll))
                {
                    CancelPendingRename();
                    HideHoverTip();
                    _pressTask = null;
                    _dragging = false;
                    _scrollHotKey = sk;
                    // Recompute metrics at hot width
                    ScrollMetrics(scell, sk, total, visible, scroll, out track, out thumb);
                    if (thumb.Contains(e.Location) || RectangleF.Inflate(thumb, ScrollHitPad, 4).Contains(e.Location))
                    {
                        _scrollDragging = true;
                        _scrollDragKey = sk;
                        _scrollDragCell = scell;
                        _scrollDragTotal = total;
                        _scrollDragVisible = visible;
                        _scrollDragThumbOffset = e.Y - thumb.Y;
                        Capture = true;
                        Cursor = Cursors.SizeNS;
                        Invalidate();
                    }
                    else
                    {
                        float thumbTop = e.Y - thumb.Height / 2f;
                        ApplyScrollFromThumbY(sk, scell, total, visible, thumbTop);
                    }
                    return;
                }
            }

            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem task;
            RectangleF cell;
            HitTest(e.Location, out imp, out col, out task, out cell);
            bool wasSelected = task != null && object.ReferenceEquals(task, _selected);
            _selected = task;
            _pressTask = null;
            _dragging = false;
            Invalidate();

            if (e.Button == MouseButtons.Right && col != null)
            {
                CancelPendingRename();
                if (task != null) ShowTaskContext(task, imp, col, e.Location);
                else ShowEmptyCellContext(imp, col, e.Location);
                return;
            }
            if (e.Button == MouseButtons.Left && task != null)
            {
                _pressTask = task;
                _pressPoint = e.Location;
                // Second click on selected item в†’ delayed inline rename (original candidadeToRename)
                if (wasSelected)
                {
                    _renameCandidate = task;
                    _renameTimer.Stop();
                    _renameTimer.Start();
                }
                else
                    CancelPendingRename();
            }
            else
                CancelPendingRename();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_scrollDragging)
            {
                _scrollDragging = false;
                _scrollDragKey = null;
                Capture = false;
            }
            _pressTask = null;
            _dragging = false;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverTask = null;
            HideHoverTip();
            Invalidate();
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            CancelPendingRename();
            EndInlineRename(false);
            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem task;
            RectangleF cell;
            HitTest(e.Location, out imp, out col, out task, out cell);
            if (task != null)
            {
                if (TaskOpen != null) TaskOpen(task);
                return;
            }
            if (col != null)
            {
                // Original: open Outlook Task inspector (not a one-line prompt)
                if (TaskCreate != null) TaskCreate(imp, col, null);
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.F2 && _selected != null && _editBox == null)
            {
                BeginInlineRename(_selected);
                return true;
            }
            if (keyData == Keys.Escape && _editBox != null)
            {
                EndInlineRename(false);
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        void CancelPendingRename()
        {
            _renameTimer.Stop();
            _renameCandidate = null;
        }

        void BeginInlineRename(TaskItem task)
        {
            if (task == null) return;
            EndInlineRename(false);
            HideHoverTip();
            CancelPendingRename();

            RectangleF itemRect;
            if (!TryGetItemRect(task, out itemRect)) return;

            _editTask = task;
            _editCommitting = false;
            _editBox = new TextBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 8.25f),
                Text = task.Subject ?? "",
                Bounds = Rectangle.Round(itemRect),
                BackColor = MatrixColors.SearchBack,
                ForeColor = MatrixColors.Text,
                Margin = Padding.Empty
            };
            _editBox.KeyDown += EditBox_KeyDown;
            _editBox.LostFocus += EditBox_LostFocus;
            Controls.Add(_editBox);
            _editBox.BringToFront();
            _editBox.Focus();
            _editBox.SelectAll();
            AddinLog.Info("InlineRename begin subj=" + Trunc(task.Subject, 60));
        }

        void EditBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                EndInlineRename(true);
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                EndInlineRename(false);
            }
        }

        void EditBox_LostFocus(object sender, EventArgs e)
        {
            // Defer so menu/click handlers can cancel first if needed
            BeginInvoke(new Action(() =>
            {
                if (_editBox != null && !_editBox.Focused)
                    EndInlineRename(true);
            }));
        }

        void EndInlineRename(bool commit)
        {
            if (_editBox == null || _editCommitting) return;
            _editCommitting = true;
            TextBox box = _editBox;
            TaskItem task = _editTask;
            string text = box.Text;
            try
            {
                box.KeyDown -= EditBox_KeyDown;
                box.LostFocus -= EditBox_LostFocus;
                Controls.Remove(box);
                box.Dispose();
            }
            catch { }
            _editBox = null;
            _editTask = null;
            _editCommitting = false;

            if (!commit || task == null) return;
            string name = (text ?? "").Trim();
            if (string.IsNullOrEmpty(name)) return;
            if (string.Equals(name, task.Subject ?? "", StringComparison.Ordinal)) return;
            AddinLog.Info("InlineRename commit в†’ " + Trunc(name, 60));
            if (TaskRename != null) TaskRename(task, name);
        }

        bool TryGetItemRect(TaskItem target, out RectangleF itemRect)
        {
            itemRect = RectangleF.Empty;
            if (target == null || _cols.Count == 0 || _rows.Count == 0) return false;
            int gridW = Math.Max(S(BaseMinGridW), ClientSize.Width - RowLabelWidth);
            int gridH = Math.Max(S(BaseMinGridH), ClientSize.Height - HeaderH);
            float colW = (float)gridW / _cols.Count;
            float y = HeaderH;
            for (int ri = 0; ri < _rows.Count; ri++)
            {
                float rh = Math.Max(S(BaseMinRowH), gridH * _rows[ri].HeightFactor);
                if (ri == _rows.Count - 1) rh = Math.Max(rh, ClientSize.Height - y);
                ImportanceLevel imp = _rows[ri].Importance;
                for (int ci = 0; ci < _cols.Count; ci++)
                {
                    MatrixColumn col = _cols[ci];
                    string key = Key(imp, col.Id);
                    List<TaskItem> list;
                    if (!_cells.TryGetValue(key, out list) || list == null) continue;
                    RectangleF cellRect = new RectangleF(RowLabelWidth + ci * colW, y, colW, rh);
                    int visible = VisibleSlots(cellRect.Height);
                    int scroll = GetScroll(key);
                    float contentW = cellRect.Width - Pad * 2 - (list.Count > visible ? ScrollBarW : 0);
                    float iy = cellRect.Y + Pad;
                    for (int i = scroll; i < list.Count; i++)
                    {
                        RectangleF r = new RectangleF(cellRect.X + Pad, iy, contentW, ItemH);
                        if (r.Bottom > cellRect.Bottom - 1) break;
                        if (object.ReferenceEquals(list[i], target))
                        {
                            itemRect = r;
                            return true;
                        }
                        iy += ItemStep;
                    }
                }
                y += rh;
            }
            return false;
        }

        string PromptText(string title, string initial)
        {
            using (Form dlg = new Form())
            {
                dlg.Text = title;
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.Font = UiDpi.LogicalFont("Segoe UI", 9f);
                dlg.ClientSize = new Size(360, 80);
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                TextBox tb = new TextBox { Left = 12, Top = 16, Width = 250, Text = initial ?? "" };
                Button ok = new Button { Text = "OK", Left = 270, Top = 14, Width = 75, Height = 26, DialogResult = DialogResult.OK };
                dlg.Controls.Add(tb);
                dlg.Controls.Add(ok);
                dlg.AcceptButton = ok;
                new FormScaler(dlg).Apply(UiDpi.ScaleAt(Cursor.Position));
                return dlg.ShowDialog(FindForm()) == DialogResult.OK ? tb.Text : null;
            }
        }

        void ShowEmptyCellContext(ImportanceLevel imp, MatrixColumn col, Point at)
        {
            // Original empty-cell menu: Create task above (+ quick-move targets when a task is selected elsewhere)
            EnsureIcons();
            ContextMenuStrip menu = new ContextMenuStrip();
            menu.ImageScalingSize = new Size(16, 16);
            var miTom = new ToolStripMenuItem(I18n.MoveToTomorrow, MenuImg(_menuLater, _menuNext), delegate
            {
                if (_selected != null && TaskMoveToPeriod != null)
                    TaskMoveToPeriod(_selected, PeriodType.Tomorrow);
            });
            miTom.Enabled = _selected != null;
            menu.Items.Add(miTom);
            var miNw = new ToolStripMenuItem(I18n.MoveToNextWeek, MenuImg(_menuNext, _menuLater), delegate
            {
                if (_selected != null && TaskMoveToPeriod != null)
                    TaskMoveToPeriod(_selected, PeriodType.NextWeek);
            });
            miNw.Enabled = _selected != null;
            menu.Items.Add(miNw);
            menu.Items.Add(new ToolStripMenuItem(I18n.CreateAbove, MenuImg(_menuNewTask), delegate { PromptCreate(imp, col); }));
            menu.Show(this, at);
        }

        void PromptCreate(ImportanceLevel imp, MatrixColumn col)
        {
            // Original "Создать задачу выше" → Outlook Task form
            if (TaskCreateAbove != null) TaskCreateAbove(imp, col, null);
            else if (TaskCreate != null) TaskCreate(imp, col, null);
        }

        void ShowTaskContext(TaskItem task, ImportanceLevel imp, MatrixColumn col, Point at)
        {
            // Original item menu: Complete, Categoriesв–ё, Rename, MoveвЂ¦, Create above, Delete вЂ” with chrome icons
            EnsureIcons();
            ContextMenuStrip menu = new ContextMenuStrip();
            menu.ImageScalingSize = new Size(16, 16);
            menu.Items.Add(new ToolStripMenuItem(I18n.Complete, MenuImg(_menuComplete),
                delegate { if (TaskComplete != null) TaskComplete(task); }));

            ToolStripMenuItem stMenu = new ToolStripMenuItem(I18n.Status, MenuImg(_stateInProgress, _stateNotStarted));
            AddState(stMenu, task, I18n.StNotStarted, TaskState.NotStarted, _stateNotStarted);
            AddState(stMenu, task, I18n.StInProgress, TaskState.InProgress, _stateInProgress);
            AddState(stMenu, task, I18n.StWaiting, TaskState.Waiting, _stateWaiting);
            AddState(stMenu, task, I18n.StDeferred, TaskState.Deferred, _stateDeferred);
            AddState(stMenu, task, I18n.StCompleted, TaskState.Completed, _menuComplete);
            menu.Items.Add(stMenu);

            ToolStripMenuItem cats = new ToolStripMenuItem(I18n.Categories, MenuImg(_menuCategories));
            AddCat(cats, task, I18n.CatA, "A \u2014 \u0421\u0434\u0435\u043b\u0430\u0442\u044c \u0441\u0435\u0439\u0447\u0430\u0441 (\u041a\u0440\u0438\u0442\u0438\u0447\u043d\u043e)", MatrixColors.CatA);
            AddCat(cats, task, I18n.CatB, "B \u2014 \u0417\u0430\u043f\u043b\u0430\u043d\u0438\u0440\u043e\u0432\u0430\u0442\u044c (\u0421\u0442\u0440\u0430\u0442\u0435\u0433\u0438\u044f)", MatrixColors.CatB);
            AddCat(cats, task, I18n.CatC, "C \u2014 \u0414\u0435\u043b\u0435\u0433\u0438\u0440\u043e\u0432\u0430\u0442\u044c (\u041a\u043e\u043d\u0442\u0440\u043e\u043b\u044c)", MatrixColors.CatC);
            AddCat(cats, task, I18n.CatD, "D \u2014 \u041e\u0442\u043b\u043e\u0436\u0438\u0442\u044c (\u0418\u0441\u043a\u043b\u044e\u0447\u0438\u0442\u044c)", MatrixColors.CatD);
            AddCat(cats, task, I18n.CatProjects, "\u041f\u0440\u043e\u0435\u043a\u0442\u044b", MatrixColors.CatProjects);
            menu.Items.Add(cats);

            AppSettings opt = AppSettings.Inst;
            if (opt.EnableMitFocus)
            {
                var miMit = new ToolStripMenuItem(I18n.MitToggle, CreateStarIcon(16));
                miMit.Checked = task.IsMit;
                miMit.Click += delegate
                {
                    if (TaskToggleMit != null) TaskToggleMit(task, !task.IsMit);
                };
                menu.Items.Add(miMit);
            }
            if (opt.EnableWaitingFollowUp)
            {
                menu.Items.Add(new ToolStripMenuItem(I18n.AskAfter, null, delegate
                {
                    DateTime? ask = PromptAskAfterDays(task.AskAfter);
                    if (TaskSetAskAfter != null) TaskSetAskAfter(task, ask);
                }));
            }
            if (opt.EnableSnooze)
            {
                var snooze = new ToolStripMenuItem(I18n.Snooze, MenuImg(_menuLater));
                snooze.DropDownItems.Add(new ToolStripMenuItem(I18n.SnoozeTomorrow, null, delegate
                {
                    if (TaskSnooze != null) TaskSnooze(task, DateTime.Today.AddDays(1));
                }));
                snooze.DropDownItems.Add(new ToolStripMenuItem(I18n.SnoozeMonday, null, delegate
                {
                    if (TaskSnooze != null) TaskSnooze(task, NextMonday(DateTime.Today));
                }));
                snooze.DropDownItems.Add(new ToolStripMenuItem(I18n.SnoozeTwoWeeks, null, delegate
                {
                    if (TaskSnooze != null) TaskSnooze(task, DateTime.Today.AddDays(14));
                }));
                menu.Items.Add(snooze);
            }

            menu.Items.Add(new ToolStripMenuItem(I18n.Rename, MenuImg(_menuRename),
                delegate { BeginInlineRename(task); }));
            // В«РЎРѕР·РґР°С‚СЊ Р·Р°РґР°С‡Сѓ РІС‹С€РµВ» вЂ” only on empty-cell menu (not on the task itself)
            menu.Items.Add(new ToolStripMenuItem(I18n.Delete, MenuImg(_menuDelete),
                delegate { if (TaskDelete != null) TaskDelete(task); }));
            menu.Show(this, at);
        }

        static DateTime NextMonday(DateTime from)
        {
            DateTime d = from.Date.AddDays(1);
            while (d.DayOfWeek != DayOfWeek.Monday) d = d.AddDays(1);
            return d;
        }

        static Image CreateStarIcon(int size)
        {
            var bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                // 5-point star centered in 16Г—16
                PointF[] pts = StarPoints(size / 2f, size / 2f, size * 0.42f, size * 0.18f);
                using (var brush = new SolidBrush(Color.FromArgb(230, 170, 20)))
                using (var pen = new Pen(Color.FromArgb(180, 120, 0), 1f))
                {
                    g.FillPolygon(brush, pts);
                    g.DrawPolygon(pen, pts);
                }
            }
            return bmp;
        }

        static PointF[] StarPoints(float cx, float cy, float outer, float inner)
        {
            var pts = new PointF[10];
            for (int i = 0; i < 10; i++)
            {
                double a = -Math.PI / 2 + i * Math.PI / 5;
                float r = (i % 2 == 0) ? outer : inner;
                pts[i] = new PointF(cx + (float)(Math.Cos(a) * r), cy + (float)(Math.Sin(a) * r));
            }
            return pts;
        }

        DateTime? PromptAskAfterDays(DateTime? current)
        {
            int defDays = 3;
            if (current.HasValue && current.Value.Date >= DateTime.Today)
                defDays = Math.Max(0, (current.Value.Date - DateTime.Today).Days);
            string input = PromptText(I18n.AskAfterPrompt, defDays.ToString());
            if (input == null) return current; // cancel
            input = input.Trim();
            if (input.Length == 0) return null;
            int days;
            if (int.TryParse(input, out days))
                return DateTime.Today.AddDays(Math.Max(0, days));
            DateTime dt;
            if (DateTime.TryParse(input, out dt)) return dt.Date;
            return current;
        }

        void AddState(ToolStripMenuItem parent, TaskItem task, string label, TaskState state, Image icon)
        {
            ToolStripMenuItem mi = new ToolStripMenuItem(label, icon);
            mi.Checked = MatrixModel.EffectiveState(task) == state;
            TaskState captured = state;
            mi.Click += delegate
            {
                if (TaskSetState != null) TaskSetState(task, captured);
            };
            parent.DropDownItems.Add(mi);
        }

        static Image MenuImg(params Image[] candidates)
        {
            if (candidates == null) return null;
            foreach (Image img in candidates)
                if (img != null) return img;
            return null;
        }

        void AddCat(ToolStripMenuItem parent, TaskItem task, string label, string categoryName, Color color)
        {
            Bitmap bmp = new Bitmap(12, 12);
            using (Graphics g = Graphics.FromImage(bmp))
            using (SolidBrush b = new SolidBrush(color))
                g.FillRectangle(b, 0, 0, 12, 12);
            ToolStripMenuItem mi = new ToolStripMenuItem(label, bmp);
            string captured = categoryName;
            mi.Checked = MatrixModel.HasCategory(task.Categories, captured);
            mi.CheckOnClick = false;
            mi.Click += delegate
            {
                // Toggle вЂ” original keeps several categories on one item
                string next = MatrixModel.ToggleCategory(task.Categories, captured);
                if (TaskSetCategory != null) TaskSetCategory(task, next);
            };
            parent.DropDownItems.Add(mi);
        }

        TaskItem GetDragTask(IDataObject data)
        {
            // Prefer in-memory ref вЂ” reliable inside Outlook Custom Task Pane
            if (_dragTask != null) return _dragTask;
            if (data == null) return null;
            try
            {
                if (data.GetDataPresent(typeof(TaskItem)))
                {
                    var t = data.GetData(typeof(TaskItem)) as TaskItem;
                    if (t != null) return t;
                }
            }
            catch { }
            try
            {
                string text = null;
                if (data.GetDataPresent(DataFormats.Text, false))
                    text = data.GetData(DataFormats.Text, false) as string;
                else if (data.GetDataPresent(DataFormats.UnicodeText, false))
                    text = data.GetData(DataFormats.UnicodeText, false) as string;
                if (!string.IsNullOrEmpty(text))
                {
                    string id = null;
                    if (text.StartsWith("TC|", StringComparison.Ordinal)) id = text.Substring(3);
                    else if (text.StartsWith("tc:", StringComparison.OrdinalIgnoreCase)) id = text.Substring(3);
                    if (!string.IsNullOrEmpty(id))
                    {
                        foreach (TaskItem t in _tasks)
                            if (string.Equals(t.EntryId, id, StringComparison.Ordinal))
                                return t;
                    }
                }
            }
            catch { }
            return null;
        }

        protected override void OnDragEnter(DragEventArgs drgevent)
        {
            base.OnDragEnter(drgevent);
            UpdateDragEffect(drgevent);
        }

        protected override void OnDragOver(DragEventArgs drgevent)
        {
            base.OnDragOver(drgevent);
            if (!UpdateDragEffect(drgevent))
            {
                _dropCellKey = null;
                _dropInsertIndex = -1;
                return;
            }
            Point pt = PointToClient(new Point(drgevent.X, drgevent.Y));
            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem hit;
            RectangleF cell;
            if (HitTest(pt, out imp, out col, out hit, out cell) && col != null)
            {
                string key = Key(imp, col.Id);
                int insert = GetDragTask(drgevent.Data) != null
                    ? InsertIndexAt(key, cell, pt)
                    : -1; // mail drop: whole cell highlight, no insert marker
                if (_dropCellKey != key || _dropInsertIndex != insert)
                {
                    _dropCellKey = key;
                    _dropInsertIndex = insert;
                    Invalidate();
                }
            }
            else if (_dropCellKey != null)
            {
                _dropCellKey = null;
                _dropInsertIndex = -1;
                Invalidate();
            }
        }

        bool UpdateDragEffect(DragEventArgs drgevent)
        {
            if (GetDragTask(drgevent.Data) != null)
            {
                drgevent.Effect = DragDropEffects.Move;
                return true;
            }
            if (IsOutlookMailDrag(drgevent.Data))
            {
                drgevent.Effect = DragDropEffects.Copy;
                return true;
            }
            drgevent.Effect = DragDropEffects.None;
            return false;
        }

        bool IsOutlookMailDrag(IDataObject data)
        {
            if (_dragTask != null || _dragging) return false;
            if (LooksLikeOutlookMailFormats(data)) return true;
            try
            {
                if (CanAcceptOutlookMail != null && CanAcceptOutlookMail())
                    return true;
            }
            catch { }
            return false;
        }

        static bool LooksLikeOutlookMailFormats(IDataObject data)
        {
            if (data == null) return false;
            try
            {
                string[] formats = data.GetFormats(false);
                if (formats == null) return false;
                foreach (string f in formats)
                {
                    if (string.IsNullOrEmpty(f)) continue;
                    string u = f.ToUpperInvariant();
                    if (u.IndexOf("RENPRIVATE", StringComparison.Ordinal) >= 0) return true;
                    if (u.IndexOf("OUTLOOK", StringComparison.Ordinal) >= 0) return true;
                    if (u == "FILEGROUPDESCRIPTOR" || u == "FILEGROUPDESCRIPTORW") return true;
                    if (u.IndexOf("FILECONTENTS", StringComparison.Ordinal) >= 0) return true;
                    if (u.IndexOf("OBJECT DESCRIPTOR", StringComparison.Ordinal) >= 0) return true;
                }
            }
            catch { }
            return false;
        }

        protected override void OnDragLeave(EventArgs e)
        {
            base.OnDragLeave(e);
            _dropCellKey = null;
            _dropInsertIndex = -1;
            Invalidate();
        }

        protected override void OnDragDrop(DragEventArgs drgevent)
        {
            base.OnDragDrop(drgevent);
            TaskItem task = GetDragTask(drgevent.Data);
            Point pt = PointToClient(new Point(drgevent.X, drgevent.Y));
            ImportanceLevel imp;
            MatrixColumn col;
            TaskItem hit;
            RectangleF cell;
            int insertIndex = _dropInsertIndex;
            _dropCellKey = null;
            _dropInsertIndex = -1;
            bool hitOk = HitTest(pt, out imp, out col, out hit, out cell) && col != null;

            // Outlook mail → matrix cell (selection still available in explorer)
            if (task == null && hitOk && IsOutlookMailDrag(drgevent.Data) && OutlookMailDropped != null)
            {
                try
                {
                    int n = OutlookMailDropped(imp, col);
                    AddinLog.Info("DragDrop Outlook mail → " + (col.Title ?? col.Id) + " imp=" + imp + " n=" + n);
                }
                catch (Exception ex)
                {
                    AddinLog.Error("DragDrop Outlook mail", ex);
                }
                Invalidate();
                return;
            }

            if (task != null && hitOk)
            {
                string dstKey = Key(imp, col.Id);
                if (insertIndex < 0) insertIndex = InsertIndexAt(dstKey, cell, pt);
                string srcKey = FindCellKey(task);
                bool sameCell = string.Equals(srcKey, dstKey, StringComparison.Ordinal);

                AddinLog.Info("DragDrop subj=" + Trunc(task.Subject, 50) +
                    " в†’ imp=" + imp + " col=" + (col.Title ?? col.Id) + " period=" + col.Period +
                    " insert=" + insertIndex + (sameCell ? " (reorder)" : ""));

                if (sameCell)
                {
                    List<TaskItem> ordered = new List<TaskItem>(_cells[dstKey]);
                    int from = -1;
                    for (int i = 0; i < ordered.Count; i++)
                        if (SameTask(ordered[i], task)) { from = i; break; }
                    if (from < 0) { Invalidate(); return; }
                    int to = insertIndex;
                    ordered.RemoveAt(from);
                    if (to > from) to--;
                    if (to < 0) to = 0;
                    if (to > ordered.Count) to = ordered.Count;
                    if (to == from)
                    {
                        Invalidate();
                        return; // dropped on itself вЂ” no change
                    }
                    ordered.Insert(to, task);
                    if (TaskReordered != null) TaskReordered(ordered);
                }
                else
                {
                    // Snapshot dest order before Move mutates Outlook (and before any reload).
                    List<TaskItem> dest = new List<TaskItem>();
                    if (_cells.ContainsKey(dstKey))
                    {
                        foreach (TaskItem t in _cells[dstKey])
                            if (!SameTask(t, task)) dest.Add(t);
                    }
                    int to = insertIndex;
                    if (to < 0) to = 0;
                    if (to > dest.Count) to = dest.Count;
                    dest.Insert(to, task);
                    bool movedOk = true;
                    if (TaskMoved != null) movedOk = TaskMoved(task, imp, col);
                    if (movedOk && TaskReordered != null) TaskReordered(dest);
                    else if (!movedOk)
                        AddinLog.Info("DragDrop move failed вЂ” skip ApplySortOrder");
                }
            }
            else
            {
                AddinLog.Info("DragDrop missed task=" + (task != null) + " colHit=" + hitOk +
                    " mailDrag=" + IsOutlookMailDrag(drgevent.Data));
            }
            Invalidate();
        }
    }
}
