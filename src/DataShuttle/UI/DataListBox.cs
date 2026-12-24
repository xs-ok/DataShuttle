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

    public sealed class DataColorEventArgs : EventArgs
    {
        public DataItem Item;
        public Color Color;
        public Point ScreenPoint;
    }

    /// <summary>
    /// Owner-drawn list of compact data cards. Each card has three zones:
    /// name/usage (double-click = locate), value/hint (double-click = insert),
    /// and a font-colour button (click = apply current colour, double-click = picker).
    /// </summary>
    public sealed class DataListBox : ListBox
    {
        private enum CardZone { None, Name, Value, Color }

        private struct CardLayout
        {
            public Rectangle Card;
            public Rectangle LeftZone;
            public Rectangle ValueZone;
            public Rectangle ColorZone;
        }

        private sealed class DataListItem
        {
            public DataItem Item;
            public int Count;
            public Color DisplayColor;
            public override string ToString() { return Item.Name + "  " + Item.Value; }
        }

        private sealed class ColorHit
        {
            public DataListItem Row;
            public CardZone Zone;
        }

        // Logical layout constants. The source image uses a 900+ px tall canvas;
        // these values are DIPs before Theme.Scale is applied.
        private const int BaseItemHeight = 66;
        private const int BaseLeftWidth = 108;
        private const int BaseValueWidth = 113;
        private const int BaseColorWidth = 38;
        private const int BaseGap = 8;
        private const int BaseHorizontalMargin = 6;
        private const int BaseInnerPadding = 8;

        private readonly List<DataListItem> _all = new List<DataListItem>();
        private Dictionary<string, Color> _referenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
        private string _filter = "";
        private int _hoverIndex = -1;
        private CardZone _hoverZone = CardZone.None;
        private readonly Timer _colorClickTimer;
        private DataListItem _pendingColorRow;
        private int _suppressColorClickUntil;

        public event EventHandler<DataDoubleClickEventArgs> DataDoubleClicked;
        public event EventHandler<DataContextEventArgs> ContextRequested;
        public event EventHandler<DataColorEventArgs> ColorApplyRequested;
        public event EventHandler<DataColorEventArgs> ColorPickerRequested;

        public DataListBox()
        {
            DrawMode = DrawMode.OwnerDrawFixed;
            ItemHeight = Theme.Px(BaseItemHeight);
            BorderStyle = BorderStyle.None;
            BackColor = Theme.Background;
            ForeColor = Theme.TextPrimary;
            IntegralHeight = false;
            SelectionMode = SelectionMode.One;
            HorizontalScrollbar = false;
            ScrollAlwaysVisible = false;
            SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
            DoubleBuffered = true;

            // Apply a single click quickly. A real double click is still reported
            // by Word/WinForms and cancels this short single-click window.
            _colorClickTimer = new Timer
            {
                Interval = Math.Min(300, Math.Max(120, SystemInformation.DoubleClickTime - 40))
            };
            _colorClickTimer.Tick += OnColorClickTimerTick;
        }

        public void ApplyScale()
        {
            int height = Theme.Px(BaseItemHeight);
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

        public void SetItems(IEnumerable<DataItem> items, Dictionary<string, int> usageCounts,
            Dictionary<string, Color> referenceColors, string filter)
        {
            string selectedId = null;
            var currentlySelected = SelectedDataItem;
            if (currentlySelected != null) selectedId = currentlySelected.Id;
            _referenceColors = referenceColors ?? new Dictionary<string, Color>(StringComparer.Ordinal);
            _all.Clear();
            if (items != null)
            {
                foreach (var item in items)
                {
                    int count = 0;
                    if (usageCounts != null) usageCounts.TryGetValue(item.Id, out count);
                    var row = new DataListItem { Item = item, Count = count };
                    Color? fixedColor = item.GetFixedColor();
                    if (fixedColor.HasValue)
                    {
                        row.DisplayColor = fixedColor.Value;
                    }
                    else
                    {
                        Color actual;
                        row.DisplayColor = _referenceColors.TryGetValue(item.Id, out actual) ? actual : Color.Black;
                    }
                    _all.Add(row);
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
            CancelPendingColorClick();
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
                _hoverZone = CardZone.None;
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

        private static CardLayout GetLayout(Rectangle bounds)
        {
            int cardX = bounds.X + Theme.Px(BaseHorizontalMargin);
            int cardY = bounds.Y + Theme.Px(3);
            int cardWidth = bounds.Width - Theme.Px(BaseHorizontalMargin * 2);
            int cardHeight = bounds.Height - Theme.Px(6);
            var layout = new CardLayout();
            layout.Card = new Rectangle(cardX, cardY, cardWidth, cardHeight);

            int innerLeft = cardX + Theme.Px(BaseInnerPadding);
            int innerWidth = cardWidth - Theme.Px(BaseInnerPadding * 2);
            int gap = Theme.Px(BaseGap);
            int baseZones = Theme.Px(BaseLeftWidth + BaseValueWidth + BaseColorWidth + BaseGap * 2);
            int extra = Math.Max(0, innerWidth - baseZones);
            int leftWidth = Theme.Px(BaseLeftWidth) + extra / 2;
            int valueWidth = Theme.Px(BaseValueWidth) + extra - extra / 2;
            int colorWidth = Theme.Px(BaseColorWidth);

            layout.LeftZone = new Rectangle(innerLeft, cardY, leftWidth, cardHeight);
            layout.ValueZone = new Rectangle(layout.LeftZone.Right + gap, cardY, valueWidth, cardHeight);
            layout.ColorZone = new Rectangle(layout.ValueZone.Right + gap, cardY, colorWidth, cardHeight);
            return layout;
        }

        private CardZone GetZone(CardLayout layout, Point point)
        {
            if (point.X >= layout.ValueZone.Right + Theme.Px(BaseGap / 2)) return CardZone.Color;
            if (point.X >= layout.ValueZone.Left) return CardZone.Value;
            return CardZone.Name;
        }

        private ColorHit HitTest(Point point)
        {
            int index = IndexFromPoint(point);
            if (index < 0 || index >= Items.Count) return new ColorHit();
            var row = Items[index] as DataListItem;
            if (row == null) return new ColorHit();
            var layout = GetLayout(GetItemRectangle(index));
            return new ColorHit { Row = row, Zone = GetZone(layout, point) };
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            base.OnDrawItem(e);
            if (e.Index < 0 || e.Index >= Items.Count) return;
            var row = Items[e.Index] as DataListItem;
            if (row == null) return;
            DrawRow(e.Graphics, e.Bounds, row, e.Index,
                (e.State & DrawItemState.Selected) == DrawItemState.Selected);
        }

        private void DrawRow(Graphics g, Rectangle bounds, DataListItem row, int index, bool selected)
        {
            // Paint the complete item rectangle first. Direct hover repaints use
            // the same routine, so no stale card margins can remain on the HWND.
            using (var background = new SolidBrush(BackColor))
                g.FillRectangle(background, bounds);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            bool hover = index == _hoverIndex;
            CardLayout layout = GetLayout(bounds);
            Rectangle card = layout.Card;
            Color fill = selected ? Color.FromArgb(240, 246, 255) : (hover ? Color.FromArgb(250, 252, 255) : Theme.Surface);
            Color border = selected ? Color.FromArgb(147, 197, 253) : (hover ? Color.FromArgb(191, 219, 254) : Theme.Border);
            Theme.FillRound(g, card, Theme.Px(10), fill);
            Theme.DrawRound(g, card, Theme.Px(10), border);

            DataItem item = row.Item;
            int top = card.Top + Theme.Px(9);
            var leftTop = new Rectangle(layout.LeftZone.X, top, Math.Max(Theme.Px(10), layout.LeftZone.Width), Theme.Px(20));
            var leftSub = new Rectangle(layout.LeftZone.X, top + Theme.Px(22), Math.Max(Theme.Px(10), layout.LeftZone.Width), Theme.Px(16));
            var valueRect = new Rectangle(layout.ValueZone.X, top, Math.Max(Theme.Px(10), layout.ValueZone.Width), Theme.Px(21));
            var valueSub = new Rectangle(layout.ValueZone.X, top + Theme.Px(22), Math.Max(Theme.Px(10), layout.ValueZone.Width), Theme.Px(16));

            // Subtle separators keep the compact card readable as three distinct zones.
            using (var pen = new Pen(Color.FromArgb(234, 238, 246), Theme.Scale > 1.01f ? 1.5f : 1f))
            {
                int y1 = card.Top + Theme.Px(11);
                int y2 = card.Bottom - Theme.Px(11);
                g.DrawLine(pen, layout.LeftZone.Right + Theme.Px(BaseGap / 2), y1, layout.LeftZone.Right + Theme.Px(BaseGap / 2), y2);
                g.DrawLine(pen, layout.ValueZone.Right + Theme.Px(BaseGap / 2), y1, layout.ValueZone.Right + Theme.Px(BaseGap / 2), y2);
            }

            using (var nameFont = Theme.Font(9.4f, FontStyle.Bold))
            {
                TextRenderer.DrawText(g, item.Name, nameFont, leftTop, Theme.TextPrimary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            using (var small = Theme.Font(7.9f))
            {
                if (item.Missing)
                {
                    TextRenderer.DrawText(g, "已删除 · 保留旧值", small, leftSub, Theme.Warning,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
                else
                {
                    string usage = row.Count > 0 ? "使用 " + row.Count + " 次" : "尚未使用";
                    Color usageColor = row.Count > 0 ? Theme.Primary : Theme.TextMuted;
                    TextRenderer.DrawText(g, usage, small, leftSub, usageColor,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.NoPrefix);
                }
                string hint = "双击插入";
                TextRenderer.DrawText(g, hint, small, valueSub, Theme.TextMuted,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.NoPrefix);
            }

            using (var valueFont = Theme.Font(string.IsNullOrEmpty(item.Value) ? 9.5f : 10.1f, string.IsNullOrEmpty(item.Value) ? FontStyle.Regular : FontStyle.Bold))
            {
                TextRenderer.DrawText(g, string.IsNullOrEmpty(item.Value) ? "（空）" : item.Value, valueFont, valueRect,
                    string.IsNullOrEmpty(item.Value) ? Theme.TextMuted : (selected ? Theme.PrimaryDark : Theme.TextPrimary),
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }

            // Third zone: the font-colour button. The little bar underneath the A is
            // always the colour actually used by this item's references (or its fixed
            // colour when it has been explicitly pinned).
            if (hover && _hoverZone == CardZone.Color)
            {
                var pill = new Rectangle(layout.ColorZone.X + Theme.Px(2), layout.ColorZone.Top + Theme.Px(6),
                    layout.ColorZone.Width - Theme.Px(4), layout.ColorZone.Height - Theme.Px(12));
                Theme.FillRound(g, pill, Theme.Px(9), selected ? Theme.Surface : Theme.PrimarySoft);
            }
            using (var letterFont = new Font("Segoe UI", 12.5f, FontStyle.Bold, GraphicsUnit.Point))
            {
                var letterRect = new Rectangle(layout.ColorZone.X, card.Top + Theme.Px(10), layout.ColorZone.Width, Theme.Px(26));
                TextRenderer.DrawText(g, "A", letterFont, letterRect, Theme.TextPrimary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            int barWidth = Theme.Px(15);
            int barHeight = Math.Max(2, Theme.Px(3));
            var colorBar = new Rectangle(layout.ColorZone.X + (layout.ColorZone.Width - barWidth) / 2,
                card.Top + Theme.Px(37), barWidth, barHeight);
            Theme.FillRound(g, colorBar, Math.Max(1, barHeight / 2), row.DisplayColor);
            Theme.DrawRound(g, colorBar, Math.Max(1, barHeight / 2), Color.FromArgb(42, 0, 0, 0));
        }

        private void CancelPendingColorClick()
        {
            if (_colorClickTimer != null) _colorClickTimer.Stop();
            _pendingColorRow = null;
        }

        private void OnColorClickTimerTick(object sender, EventArgs e)
        {
            _colorClickTimer.Stop();
            var row = _pendingColorRow;
            _pendingColorRow = null;
            if (row == null) return;
            var handler = ColorApplyRequested;
            if (handler != null) handler(this, new DataColorEventArgs { Item = row.Item, Color = row.DisplayColor });
        }

        private void InvalidateRow(int index)
        {
            if (index < 0 || index >= Items.Count) return;
            Rectangle rectangle = GetItemRectangle(index);
            if (rectangle.Width > 0 && rectangle.Height > 0) Invalidate(rectangle);
        }

        /// <summary>
        /// Repaint only the old/new hovered cards directly into the control's
        /// window surface. Going through ListBox.Invalidate makes the native
        /// control erase and redraw the owner-drawn surface asynchronously,
        /// which is visible as hover flicker at high DPI. Drawing the two changed
        /// rows in one synchronous pass avoids that intermediate erased frame;
        /// normal scrolling and selection painting still use OnDrawItem.
        /// </summary>
        private void RepaintHover(int previous, int next)
        {
            if (!IsHandleCreated || IsDisposed || !Visible)
            {
                InvalidateRow(previous);
                if (next != previous) InvalidateRow(next);
                return;
            }
            bool ok = BlitRow(previous);
            if (next != previous) ok &= BlitRow(next);
            if (!ok)
            {
                InvalidateRow(previous);
                if (next != previous) InvalidateRow(next);
            }
        }

        private bool BlitRow(int index)
        {
            if (index < 0 || index >= Items.Count) return true;
            var row = Items[index] as DataListItem;
            if (row == null) return true;
            Rectangle bounds = GetItemRectangle(index);
            Rectangle clip = Rectangle.Intersect(ClientRectangle, bounds);
            if (clip.Width <= 0 || clip.Height <= 0) return true;
            var local = new Rectangle(bounds.X - clip.X, bounds.Y - clip.Y, bounds.Width, bounds.Height);
            bool selected = index == SelectedIndex;
            return RowSurfacePainter.Blit(Handle, clip, BackColor,
                delegate(Graphics g) { DrawRow(g, local, row, index, selected); });
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexFromPoint(e.Location);
            CardZone zone = CardZone.None;
            if (index >= 0 && index < Items.Count)
                zone = GetZone(GetLayout(GetItemRectangle(index)), e.Location);
            else
                index = -1;
            if (index != _hoverIndex || zone != _hoverZone)
            {
                int previousIndex = _hoverIndex;
                _hoverIndex = index;
                _hoverZone = zone;
                Cursor = index >= 0 ? Cursors.Hand : Cursors.Default;
                RepaintHover(previousIndex, index);
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hoverIndex != -1)
            {
                int previous = _hoverIndex;
                _hoverIndex = -1;
                _hoverZone = CardZone.None;
                RepaintHover(previous, -1);
            }
            Cursor = Cursors.Default;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                var hit = HitTest(e.Location);
                if (hit.Row != null)
                {
                    SelectedItem = hit.Row;
                    var handler = ContextRequested;
                    if (handler != null)
                        handler(this, new DataContextEventArgs { Item = hit.Row.Item, ScreenPoint = PointToScreen(e.Location) });
                    return;
                }
            }
            base.OnMouseDown(e);
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                var hit = HitTest(e.Location);
                if (hit.Row != null && hit.Zone == CardZone.Color)
                {
                    if (_suppressColorClickUntil != 0 &&
                        unchecked(_suppressColorClickUntil - Environment.TickCount) > 0)
                        return;
                    _pendingColorRow = hit.Row;
                    _colorClickTimer.Stop();
                    _colorClickTimer.Start();
                    return;
                }
            }
            base.OnMouseClick(e);
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                var hit = HitTest(e.Location);
                if (hit.Row != null)
                {
                    if (hit.Zone == CardZone.Color)
                    {
                        _suppressColorClickUntil = unchecked(Environment.TickCount +
                            SystemInformation.DoubleClickTime + 150);
                        CancelPendingColorClick();
                        var colorHandler = ColorPickerRequested;
                        if (colorHandler != null)
                            colorHandler(this, new DataColorEventArgs
                            {
                                Item = hit.Row.Item,
                                Color = hit.Row.DisplayColor,
                                ScreenPoint = PointToScreen(e.Location)
                            });
                    }
                    else
                    {
                        var handler = DataDoubleClicked;
                        if (handler != null)
                            handler(this, new DataDoubleClickEventArgs { Item = hit.Row.Item, NameArea = hit.Zone == CardZone.Name });
                    }
                    return;
                }
            }
            base.OnMouseDoubleClick(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                CancelPendingColorClick();
                if (_colorClickTimer != null) _colorClickTimer.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
