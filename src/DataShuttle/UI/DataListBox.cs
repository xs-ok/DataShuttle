using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    public sealed class DataDoubleClickEventArgs : EventArgs
    {
        public DataItem Item;
        public bool NameArea;
    }

    public sealed class DataContextEventArgs : EventArgs
    {
        public DataItem Item;
        public Point ScreenPoint;
    }

    /// <summary>Owner-drawn list of data cards. Left half = locate, right half = insert.</summary>
    public sealed class DataListBox : ListBox
    {
        private sealed class DataListItem
        {
            public DataItem Item;
            public int Count;
            public override string ToString() { return Item.Name + "  " + Item.Value; }
        }

        private readonly List<DataListItem> _all = new List<DataListItem>();
        private string _filter = "";
        private int _hoverIndex = -1;
        public event EventHandler<DataDoubleClickEventArgs> DataDoubleClicked;
        public event EventHandler<DataContextEventArgs> ContextRequested;

        public DataListBox()
        {
            DrawMode = DrawMode.OwnerDrawFixed;
            ItemHeight = Theme.Px(86);
            BorderStyle = BorderStyle.None;
            BackColor = Theme.Background;
            ForeColor = Theme.TextPrimary;
            IntegralHeight = false;
            SelectionMode = SelectionMode.One;
            HorizontalScrollbar = false;
            ScrollAlwaysVisible = false;
            SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
            DoubleBuffered = true;
        }

        public void ApplyScale()
        {
            int height = Theme.Px(86);
            if (ItemHeight != height) ItemHeight = height;
            Invalidate();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            ApplyScale();
        }

        public int TotalCount { get { return _all.Count; } }

        public DataItem SelectedDataItem
        {
            get
            {
                var row = SelectedItem as DataListItem;
                return row == null ? null : row.Item;
            }
        }

        public void SetItems(IEnumerable<DataItem> items, Dictionary<string, int> usageCounts, string filter)
        {
            string selectedId = null;
            var currentlySelected = SelectedDataItem;
            if (currentlySelected != null) selectedId = currentlySelected.Id;
            _all.Clear();
            if (items != null)
            {
                foreach (var item in items)
                {
                    int count = 0;
                    if (usageCounts != null) usageCounts.TryGetValue(item.Id, out count);
                    _all.Add(new DataListItem { Item = item, Count = count });
                }
            }
            _filter = filter ?? "";
            Rebuild(selectedId, false);
        }

        public void SetFilter(string filter)
        {
            _filter = filter ?? "";
            Rebuild(SelectedDataItem == null ? null : SelectedDataItem.Id, false);
        }

        private void Rebuild(string preferredSelectedId, bool preserveScroll)
        {
            string selectedId = preferredSelectedId;
            BeginUpdate();
            try
            {
                Items.Clear();
                bool hasFilter = !string.IsNullOrWhiteSpace(_filter);
                string needle = _filter.Trim();
                int selectedIndex = -1;
                foreach (var row in _all)
                {
                    if (hasFilter &&
                        row.Item.Name.IndexOf(needle, StringComparison.OrdinalIgnoreCase) < 0 &&
                        (row.Item.Value ?? "").IndexOf(needle, StringComparison.OrdinalIgnoreCase) < 0)
                        continue;
                    int index = Items.Add(row);
                    if (selectedId != null && string.Equals(row.Item.Id, selectedId, StringComparison.Ordinal))
                        selectedIndex = index;
                }
                _hoverIndex = -1;
                if (selectedIndex >= 0) SelectedIndex = selectedIndex;
                if (!preserveScroll) TopIndex = 0;
            }
            finally { EndUpdate(); }
            Invalidate();
        }

        public void SelectById(string dataId)
        {
            for (int i = 0; i < Items.Count; i++)
            {
                var row = Items[i] as DataListItem;
                if (row != null && row.Item.Id == dataId)
                {
                    SelectedIndex = i;
                    int visible = Math.Max(1, ClientSize.Height / Math.Max(1, ItemHeight));
                    if (i < TopIndex || i >= TopIndex + visible) TopIndex = i;
                    return;
                }
            }
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            base.OnDrawItem(e);
            if (e.Index < 0 || e.Index >= Items.Count) return;
            var row = Items[e.Index] as DataListItem;
            if (row == null) return;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var bounds = e.Bounds;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            bool hover = e.Index == _hoverIndex;
            var card = new Rectangle(bounds.X + Theme.Px(12), bounds.Y + Theme.Px(4),
                bounds.Width - Theme.Px(24), bounds.Height - Theme.Px(8));
            Color fill = selected ? Color.FromArgb(240, 246, 255) : (hover ? Color.FromArgb(250, 252, 255) : Theme.Surface);
            Color border = selected ? Color.FromArgb(147, 197, 253) : (hover ? Color.FromArgb(191, 219, 254) : Theme.Border);
            Theme.FillRound(g, card, Theme.Px(12), fill);
            Theme.DrawRound(g, card, Theme.Px(12), border);

            DataItem item = row.Item;
            Color? fixedColor = item.GetFixedColor();
            int padding = Theme.Px(14);
            int left = card.Left + padding;
            int right = card.Right - padding;
            int top = card.Top + Theme.Px(11);
            int leftColumnWidth = (int)(card.Width * 0.43) - padding;
            int nameLeft = left;
            if (fixedColor.HasValue)
            {
                using (var brush = new SolidBrush(fixedColor.Value))
                    g.FillEllipse(brush, left, top + Theme.Px(9), Theme.Px(7), Theme.Px(7));
                nameLeft += Theme.Px(13);
                leftColumnWidth -= Theme.Px(13);
            }
            using (var nameFontObj = Theme.Font(10.1f, FontStyle.Bold))
            {
                TextRenderer.DrawText(g, item.Name, nameFontObj,
                    new Rectangle(nameLeft, top, Math.Max(Theme.Px(10), leftColumnWidth), Theme.Px(22)), Theme.TextPrimary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            using (var small = Theme.Font(8.2f))
            {
                if (item.Missing)
                {
                    TextRenderer.DrawText(g, "已从Excel删除 · 保留旧值", small,
                        new Rectangle(left, top + Theme.Px(29), Math.Max(Theme.Px(20), leftColumnWidth + (fixedColor.HasValue ? Theme.Px(13) : 0)), Theme.Px(18)),
                        Theme.Warning,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
                else
                {
                    string usage = row.Count > 0 ? "使用 " + row.Count + " 次" : "尚未使用";
                    Color usageColor = row.Count > 0 ? Theme.Primary : Theme.TextMuted;
                    TextRenderer.DrawText(g, usage, small,
                        new Rectangle(left, top + Theme.Px(29), Math.Max(Theme.Px(20), leftColumnWidth + (fixedColor.HasValue ? Theme.Px(13) : 0)), Theme.Px(18)),
                        usageColor,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.NoPrefix);
                }
            }

            int rightLeft = left + leftColumnWidth + (fixedColor.HasValue ? Theme.Px(13) : 0) + Theme.Px(12);
            int rightWidth = right - rightLeft;
            using (var pen = new Pen(Color.FromArgb(234, 238, 246), 1f))
                g.DrawLine(pen, rightLeft - Theme.Px(7), card.Top + Theme.Px(16), rightLeft - Theme.Px(7), card.Bottom - Theme.Px(16));
            if (string.IsNullOrEmpty(item.Value))
            {
                using (var emptyFont = Theme.Font(10.5f))
                {
                    TextRenderer.DrawText(g, "（空）", emptyFont, new Rectangle(rightLeft, top, Math.Max(Theme.Px(10), rightWidth), Theme.Px(24)),
                        Theme.TextMuted, TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.NoPrefix);
                }
            }
            else
            {
                using (var valueFont = Theme.Font(11.5f, FontStyle.Bold))
                {
                    TextRenderer.DrawText(g, item.Value, valueFont, new Rectangle(rightLeft, top, Math.Max(Theme.Px(10), rightWidth), Theme.Px(25)),
                        selected ? Theme.PrimaryDark : Theme.TextPrimary,
                        TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
            }
            using (var hintFont = Theme.Font(8.0f))
            {
                string hint = fixedColor.HasValue ? "固定颜色 · 双击插入" : "双击插入";
                TextRenderer.DrawText(g, hint, hintFont, new Rectangle(rightLeft, top + Theme.Px(29), Math.Max(Theme.Px(10), rightWidth), Theme.Px(18)),
                    Theme.TextMuted, TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.NoPrefix);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexFromPoint(e.Location);
            if (index >= Items.Count) index = -1;
            if (index != _hoverIndex)
            {
                int previous = _hoverIndex;
                _hoverIndex = index;
                Cursor = index >= 0 ? Cursors.Hand : Cursors.Default;
                // Repaint only the two rows whose hover state changed. Invalidating the whole
                // native ListBox on every row crossing makes every owner-drawn card flash.
                InvalidateRow(previous);
                InvalidateRow(index);
            }
        }

        private void InvalidateRow(int index)
        {
            if (index < 0 || index >= Items.Count) return;
            Rectangle rectangle = GetItemRectangle(index);
            if (rectangle.Width > 0 && rectangle.Height > 0) Invalidate(rectangle);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hoverIndex != -1)
            {
                int previous = _hoverIndex;
                _hoverIndex = -1;
                InvalidateRow(previous);
            }
            Cursor = Cursors.Default;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                int index = IndexFromPoint(e.Location);
                if (index >= 0 && index < Items.Count)
                {
                    SelectedIndex = index;
                    var row = Items[index] as DataListItem;
                    var handler = ContextRequested;
                    if (handler != null && row != null)
                        handler(this, new DataContextEventArgs { Item = row.Item, ScreenPoint = PointToScreen(e.Location) });
                    return;
                }
            }
            base.OnMouseDown(e);
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                int index = IndexFromPoint(e.Location);
                if (index >= 0 && index < Items.Count)
                {
                    var row = Items[index] as DataListItem;
                    if (row != null)
                    {
                        var bounds = GetItemRectangle(index);
                        int cardLeft = bounds.X + Theme.Px(12);
                        int cardWidth = bounds.Width - Theme.Px(24);
                        bool nameArea = e.X < cardLeft + (int)(cardWidth * 0.47);
                        var handler = DataDoubleClicked;
                        if (handler != null)
                            handler(this, new DataDoubleClickEventArgs { Item = row.Item, NameArea = nameArea });
                        return;
                    }
                }
            }
            base.OnMouseDoubleClick(e);
        }
    }
}
