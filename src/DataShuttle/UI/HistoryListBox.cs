using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    public sealed class HistoryChangeClickedEventArgs : EventArgs
    {
        public ChangeRecord Change;
    }

    /// <summary>A compact timeline of update batches and their individual changes.</summary>
    public sealed class HistoryListBox : ListBox
    {
        private abstract class HistoryRow
        {
            public abstract int Height { get; }
        }

        private sealed class GroupRow : HistoryRow
        {
            public UpdateRecord Record;
            public override int Height { get { return Theme.Px(72); } }
        }

        private sealed class ChangeRow : HistoryRow
        {
            public ChangeRecord Change;
            public override int Height { get { return Theme.Px(60); } }
        }

        private int _hoverIndex = -1;
        public event EventHandler<HistoryChangeClickedEventArgs> ChangeClicked;

        public HistoryListBox()
        {
            DrawMode = DrawMode.OwnerDrawVariable;
            BorderStyle = BorderStyle.None;
            BackColor = Theme.Background;
            ForeColor = Theme.TextPrimary;
            IntegralHeight = false;
            SelectionMode = SelectionMode.One;
            HorizontalScrollbar = false;
            SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
            DoubleBuffered = true;
        }

        public void ApplyScale()
        {
            // Row heights are measured from Theme.Scale each time rows are added.
            Invalidate();
        }

        public void SetRecords(IEnumerable<UpdateRecord> records)
        {
            BeginUpdate();
            try
            {
                Items.Clear();
                if (records != null)
                {
                    foreach (var record in records)
                    {
                        Items.Add(new GroupRow { Record = record });
                        if (record.Changes != null)
                        {
                            foreach (var change in record.Changes)
                                Items.Add(new ChangeRow { Change = change });
                        }
                    }
                }
                _hoverIndex = -1;
                TopIndex = 0;
            }
            finally { EndUpdate(); }
            Invalidate();
        }

        public int ChangeCount { get; private set; }
        public int GroupCount { get; private set; }

        protected override void OnMeasureItem(MeasureItemEventArgs e)
        {
            base.OnMeasureItem(e);
            if (e.Index < 0 || e.Index >= Items.Count) { e.ItemHeight = Theme.Px(60); return; }
            var row = Items[e.Index] as HistoryRow;
            e.ItemHeight = row == null ? Theme.Px(60) : row.Height;
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            base.OnDrawItem(e);
            if (e.Index < 0 || e.Index >= Items.Count) return;
            var row = Items[e.Index] as HistoryRow;
            if (row == null) return;
            DrawRow(e.Graphics, e.Bounds, e.Index);
        }

        private void DrawRow(Graphics g, Rectangle bounds, int index)
        {
            var row = Items[index] as HistoryRow;
            if (row == null) return;
            using (var background = new SolidBrush(BackColor))
                g.FillRectangle(background, bounds);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (row is GroupRow) DrawGroup(g, bounds, ((GroupRow)row).Record);
            else DrawChange(g, bounds, ((ChangeRow)row).Change, index == _hoverIndex);
        }

        private static void DrawGroup(Graphics g, Rectangle bounds, UpdateRecord record)
        {
            int left = bounds.X + Theme.Px(16);
            int right = bounds.Right - Theme.Px(16);
            using (var timeFont = Theme.Font(9.2f, FontStyle.Bold))
            {
                TextRenderer.DrawText(g, TimeText.Format(record.Time), timeFont,
                    new Rectangle(left, bounds.Top + Theme.Px(8), Math.Max(Theme.Px(40), right - left - Theme.Px(60)), Theme.Px(20)), Theme.TextPrimary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            string tag = record.IsImport ? "首次导入" : "更新";
            using (var tagFont = Theme.Font(7.9f, FontStyle.Bold))
            {
                int width = Theme.Measure(tag, tagFont) + Theme.Px(14);
                var tagRect = new Rectangle(right - width, bounds.Top + Theme.Px(10), width, Theme.Px(17));
                Theme.FillRound(g, tagRect, Theme.Px(8), record.IsImport ? Theme.SuccessSoft : Theme.PrimarySoft);
                TextRenderer.DrawText(g, tag, tagFont, tagRect,
                    record.IsImport ? Color.FromArgb(2, 122, 72) : Theme.PrimaryDark,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            using (var detailFont = Theme.Font(8.3f))
            {
                string summary;
                if (record.IsImport)
                    summary = "导入 " + record.Changes.Count + " 项数据 · 更新 " + record.ReferencesUpdated + " 处引用";
                else if (record.Changes.Count == 0)
                    summary = "本次没有数据变化 · 更新 " + record.ReferencesUpdated + " 处引用";
                else
                    summary = "共 " + record.Changes.Count + " 项变化 · 更新 " + record.ReferencesUpdated + " 处引用";
                TextRenderer.DrawText(g, summary, detailFont, new Rectangle(left, bounds.Top + Theme.Px(28), right - left, Theme.Px(18)),
                    Theme.TextSecondary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                string source = "来源：" + (record.WorkbookName ?? "") + " · " + (record.SheetName ?? "");
                TextRenderer.DrawText(g, source, detailFont, new Rectangle(left, bounds.Top + Theme.Px(46), right - left, Theme.Px(18)),
                    Theme.TextMuted,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            using (var pen = new Pen(Theme.Border, 1f))
                g.DrawLine(pen, left, bounds.Bottom - Theme.Px(3), right, bounds.Bottom - Theme.Px(3));
        }

        private static void DrawChange(Graphics g, Rectangle bounds, ChangeRecord change, bool hover)
        {
            var card = new Rectangle(bounds.X + Theme.Px(14), bounds.Top + Theme.Px(3),
                bounds.Width - Theme.Px(28), bounds.Height - Theme.Px(6));
            Theme.FillRound(g, card, Theme.Px(10), hover ? Color.FromArgb(247, 250, 255) : Theme.Surface);
            Theme.DrawRound(g, card, Theme.Px(10), hover ? Color.FromArgb(191, 219, 254) : Theme.Border);
            Color accent, soft, textColor;
            string label;
            switch (change.Kind)
            {
                case "added":
                    accent = Theme.Success; soft = Theme.SuccessSoft; textColor = Color.FromArgb(2, 122, 72); label = "新增"; break;
                case "deleted":
                    accent = Theme.Danger; soft = Theme.DangerSoft; textColor = Theme.Danger; label = "删除"; break;
                case "restored":
                    accent = Theme.Warning; soft = Theme.WarningSoft; textColor = Theme.Warning; label = "恢复"; break;
                case "changed":
                    accent = Theme.Primary; soft = Theme.PrimarySoft; textColor = Theme.PrimaryDark; label = "变更"; break;
                default:
                    accent = Theme.TextSecondary; soft = Theme.SurfaceMuted; textColor = Theme.TextSecondary; label = "信息"; break;
            }
            using (var bar = new SolidBrush(accent))
            {
                var barRect = new Rectangle(card.Left, card.Top + Theme.Px(12), Theme.Px(3), card.Height - Theme.Px(24));
                Theme.FillRound(g, barRect, Theme.Px(2), accent);
            }
            using (var pillFont = Theme.Font(7.9f, FontStyle.Bold))
            {
                int pillWidth = Theme.Measure(label, pillFont) + Theme.Px(14);
                var pill = new Rectangle(card.Left + Theme.Px(12), card.Top + Theme.Px(8), pillWidth, Theme.Px(17));
                Theme.FillRound(g, pill, Theme.Px(8), soft);
                TextRenderer.DrawText(g, label, pillFont, pill, textColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                using (var nameFont = Theme.Font(9.3f, FontStyle.Bold))
                {
                    int nameLeft = pill.Right + Theme.Px(7);
                    TextRenderer.DrawText(g, change.Name, nameFont,
                        new Rectangle(nameLeft, card.Top + Theme.Px(6), Math.Max(Theme.Px(10), card.Right - nameLeft - Theme.Px(10)), Theme.Px(21)),
                        Theme.TextPrimary,
                        TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                        TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                }
            }
            using (var valueFont = Theme.Font(8.5f))
            {
                string oldText = string.IsNullOrEmpty(change.OldValue) ? "（空）" : change.OldValue;
                string newText;
                if (change.Kind == "deleted") newText = "已从Excel删除";
                else if (change.Kind == "added") newText = string.IsNullOrEmpty(change.NewValue) ? "（空）" : change.NewValue;
                else newText = string.IsNullOrEmpty(change.NewValue) ? "（空）" : change.NewValue;
                string transition = oldText + "  →  " + newText;
                int maxWidth = card.Width - Theme.Px(26);
                transition = Theme.FitText(g, transition, valueFont, maxWidth);
                TextRenderer.DrawText(g, transition, valueFont,
                    new Rectangle(card.Left + Theme.Px(12), card.Top + Theme.Px(29), maxWidth, Theme.Px(18)), Theme.TextSecondary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                    TextFormatFlags.NoPrefix);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexFromPoint(e.Location);
            bool isChange = index >= 0 && index < Items.Count && Items[index] is ChangeRow;
            int next = isChange ? index : -1;
            if (next != _hoverIndex)
            {
                int previous = _hoverIndex;
                _hoverIndex = next;
                Cursor = isChange ? Cursors.Hand : Cursors.Default;
                // Only the old and new hovered rows need repainting. A full ListBox
                // invalidation here causes all owner-drawn update cards to flicker.
                RepaintHover(previous, next);
            }
        }

        private void InvalidateRow(int index)
        {
            if (index < 0 || index >= Items.Count) return;
            Rectangle rectangle = GetItemRectangle(index);
            if (rectangle.Width > 0 && rectangle.Height > 0) Invalidate(rectangle);
        }

        /// <summary>
        /// Synchronous direct repaint of only the old/new hovered rows. Native
        /// ListBox invalidation erases and asynchronously redraws owner-drawn
        /// rows, which shows up as hover flicker at high DPI even for a one-row
        /// invalid rectangle. Scrolling and selection paint still use OnDrawItem.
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
            var row = Items[index] as HistoryRow;
            if (row == null) return true;
            Rectangle bounds = GetItemRectangle(index);
            Rectangle clip = Rectangle.Intersect(ClientRectangle, bounds);
            if (clip.Width <= 0 || clip.Height <= 0) return true;
            var local = new Rectangle(bounds.X - clip.X, bounds.Y - clip.Y, bounds.Width, bounds.Height);
            return RowSurfacePainter.Blit(Handle, clip, BackColor,
                delegate(Graphics g) { DrawRow(g, local, index); });
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hoverIndex != -1)
            {
                int previous = _hoverIndex;
                _hoverIndex = -1;
                RepaintHover(previous, -1);
            }
            Cursor = Cursors.Default;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                int index = IndexFromPoint(e.Location);
                if (index >= 0 && index < Items.Count)
                {
                    var row = Items[index] as ChangeRow;
                    if (row != null)
                    {
                        var handler = ChangeClicked;
                        if (handler != null) handler(this, new HistoryChangeClickedEventArgs { Change = row.Change });
                        return;
                    }
                }
            }
            base.OnMouseDown(e);
        }
    }
}
