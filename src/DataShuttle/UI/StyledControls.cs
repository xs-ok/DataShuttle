using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    public sealed class CardPanel : Panel
    {
        public int CornerRadius { get; set; } = 14;
        public Color CardColor { get; set; } = Theme.Surface;
        public Color CardBorderColor { get; set; } = Theme.Border;

        public CardPanel()
        {
            BackColor = Theme.Background;
            DoubleBuffered = true;
            ResizeRedraw = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
            Theme.FillRound(e.Graphics, new Rectangle(0, 0, Width - 1, Height - 1), Theme.Px(CornerRadius), CardColor);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Theme.DrawRound(e.Graphics, new Rectangle(0, 0, Width - 1, Height - 1), Theme.Px(CornerRadius), CardBorderColor);
        }
    }

    public sealed class RoundedButton : Control
    {
        public Color NormalFill { get; set; } = Theme.Primary;
        public Color HoverFill { get; set; } = Theme.PrimaryDark;
        public Color PressFill { get; set; } = Color.FromArgb(23, 64, 178);
        public Color ButtonTextColor { get; set; } = Color.White;
        public Color DisabledFill { get; set; } = Color.FromArgb(228, 231, 236);
        public Color DisabledTextColor { get; set; } = Theme.TextMuted;
        public int CornerRadius { get; set; } = 9;
        public bool ShowBorder { get; set; } = false;
        public Color OutlineColor { get; set; } = Theme.BorderStrong;

        private bool _hover, _down;

        public RoundedButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
            Font = Theme.Font(9.5f, FontStyle.Bold);
            Cursor = Cursors.Hand;
            TabStop = true;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            Color fill = !Enabled ? DisabledFill : (_down ? PressFill : (_hover ? HoverFill : NormalFill));
            Theme.FillRound(g, rect, Theme.Px(CornerRadius), fill);
            if (ShowBorder)
                Theme.DrawRound(g, rect, Theme.Px(CornerRadius), _hover ? Theme.Primary : OutlineColor);
            Color text = Enabled ? ButtonTextColor : DisabledTextColor;
            int textPad = Theme.Px(4);
            TextRenderer.DrawText(g, Text, Font, new Rectangle(textPad, 0, Width - textPad * 2, Height), text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            if (Focused && ShowFocusCues && Enabled)
            {
                int focusInset = Theme.Px(4);
                var focus = new Rectangle(focusInset, focusInset, Width - focusInset * 2 - 1, Height - focusInset * 2 - 1);
                ControlPaint.DrawFocusRectangle(g, focus, Color.White, Color.Transparent);
            }
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs mevent) { _down = true; Invalidate(); base.OnMouseDown(mevent); }
        protected override void OnMouseUp(MouseEventArgs mevent) { _down = false; Invalidate(); base.OnMouseUp(mevent); }
        protected override void OnEnabledChanged(EventArgs e)
        {
            _hover = false; _down = false;
            Cursor = Enabled ? Cursors.Hand : Cursors.Default;
            Invalidate();
            base.OnEnabledChanged(e);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (Enabled && (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space))
            {
                OnClick(EventArgs.Empty);
                e.Handled = true;
            }
        }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }
    }

    public sealed class TextButton : Control
    {
        public Color TextColor { get; set; } = Theme.Primary;
        public Color HoverTextColor { get; set; } = Theme.PrimaryDark;
        public Color HoverBackColor { get; set; } = Theme.PrimarySoft;
        public bool Underline { get; set; } = false;
        public int CornerRadius { get; set; } = 6;
        private bool _hover;

        public TextButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.SupportsTransparentBackColor, true);
            Font = Theme.Font(8.5f);
            Cursor = Cursors.Hand;
            TabStop = false;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
            if (_hover && Enabled)
                Theme.FillRound(e.Graphics, new Rectangle(0, 0, Width - 1, Height - 1), Theme.Px(CornerRadius), HoverBackColor);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Color color = Enabled ? (_hover ? HoverTextColor : TextColor) : Theme.TextMuted;
            var flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                        TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
            if (Underline && _hover)
                flags |= TextFormatFlags.Bottom;
            int inset = Theme.Px(1);
            TextRenderer.DrawText(e.Graphics, Text, Font, new Rectangle(inset, 0, Width - inset * 2, Height), color, flags);
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
    }

    public sealed class TabButton : Control
    {
        public bool Active { get; set; }
        public string BadgeText { get; set; } = "";
        private bool _hover;
        private readonly Font _activeFont;
        private readonly Font _badgeFont;

        public TabButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
            BackColor = Theme.Background;
            Font = Theme.Font(10f);
            _activeFont = Theme.Font(10f, FontStyle.Bold);
            _badgeFont = Theme.Font(7.8f, FontStyle.Bold);
            Cursor = Cursors.Hand;
            TabStop = false;
        }

        protected override void OnPaintBackground(PaintEventArgs e) { e.Graphics.Clear(BackColor); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color color = Active ? Theme.Primary : (_hover ? Theme.TextPrimary : Theme.TextSecondary);
            Font font = Active ? _activeFont : Font;
            Size textSize = TextRenderer.MeasureText(g, Text, font, new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
            int left = Theme.Px(6);
            int textY = (Height - textSize.Height) / 2 - Theme.Px(1);
            TextRenderer.DrawText(g, Text, font, new Point(left, textY), color, BackColor);
            int badgeX = left + textSize.Width + Theme.Px(7);
            if (!string.IsNullOrEmpty(BadgeText))
            {
                Size badgeSize = TextRenderer.MeasureText(g, BadgeText, _badgeFont, new Size(int.MaxValue, int.MaxValue),
                    TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
                int bw = Math.Max(Theme.Px(18), badgeSize.Width + Theme.Px(10));
                int bh = Theme.Px(17);
                var badgeRect = new Rectangle(badgeX, (Height - Theme.Px(2) - bh) / 2, bw, bh);
                Theme.FillRound(g, badgeRect, bh / 2, Active ? Theme.PrimarySoftStrong : Color.FromArgb(236, 240, 246));
                TextRenderer.DrawText(g, BadgeText, _badgeFont, badgeRect,
                    Active ? Theme.PrimaryDark : Theme.TextSecondary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            if (Active)
            {
                int underlineWidth = Math.Max(Theme.Px(24), Math.Min(textSize.Width + Theme.Px(8), Width - Theme.Px(12)));
                var rect = new Rectangle(left, Height - Theme.Px(3), underlineWidth, Theme.Px(3));
                Theme.FillRound(g, rect, Theme.Px(2), Theme.Primary);
            }
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
    }

    public sealed class SearchBox : UserControl
    {
        private readonly TextBox _box;
        public event EventHandler SearchTextChanged;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        public string SearchText
        {
            get { return _box.Text; }
            set { _box.Text = value ?? ""; }
        }

        public SearchBox()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Background;
            DoubleBuffered = true;
            _box = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Theme.Surface,
                ForeColor = Theme.TextPrimary,
                Font = Theme.Font(9.5f),
                AutoSize = false
            };
            Controls.Add(_box);
            _box.TextChanged += delegate
            {
                var handler = SearchTextChanged;
                if (handler != null) handler(this, EventArgs.Empty);
            };
            _box.GotFocus += delegate { Invalidate(); };
            _box.LostFocus += delegate { Invalidate(); };
            _box.HandleCreated += delegate
            {
                try { SendMessage(_box.Handle, 0x1501, (IntPtr)1, "搜索数据名称或数值"); } catch { }
            };
        }

        public void Clear()
        {
            _box.Clear();
        }

        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            int textHeight = Theme.Px(23);
            _box.SetBounds(Theme.Px(36), Math.Max(0, (Height - textHeight) / 2),
                Math.Max(Theme.Px(10), Width - Theme.Px(48)), textHeight);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            Theme.FillRound(g, rect, Theme.Px(10), Theme.Surface);
            Theme.DrawRound(g, rect, Theme.Px(10), _box.Focused ? Theme.Primary : Theme.Border);
            using (var pen = new Pen(_box.Focused ? Theme.Primary : Theme.TextMuted, 1.5f * Theme.Scale))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                int cy = Height / 2;
                g.DrawEllipse(pen, Theme.Px(12), cy - Theme.Px(7), Theme.Px(10), Theme.Px(10));
                g.DrawLine(pen, Theme.Px(20), cy + Theme.Px(1), Theme.Px(24), cy + Theme.Px(5));
            }
        }
    }

    public sealed class SelectorButton : Control
    {
        public event Action<string> SheetChosen;
        private List<string> _items = new List<string>();
        private string _selected = "";
        private bool _hover;
        private bool _menuOpen;

        public SelectorButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
            BackColor = Theme.Surface;
            Font = Theme.Font(9f);
            Cursor = Cursors.Hand;
            TabStop = false;
        }

        public void SetItems(IEnumerable<string> items, string selected)
        {
            _items = items == null ? new List<string>() : new List<string>(items);
            _selected = selected ?? "";
            Invalidate();
        }

        protected override void OnPaintBackground(PaintEventArgs e) { e.Graphics.Clear(BackColor); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            Theme.FillRound(g, rect, Theme.Px(8), _hover ? Color.FromArgb(243, 247, 255) : Theme.SurfaceMuted);
            Theme.DrawRound(g, rect, Theme.Px(8), _hover || _menuOpen ? Theme.Primary : Theme.BorderStrong);
            // Small sheet/grid glyph.
            using (var pen = new Pen(Theme.Primary, 1.3f * Theme.Scale))
            {
                int glyphLeft = Theme.Px(11), glyphTop = (Height - Theme.Px(14)) / 2;
                g.DrawRectangle(pen, glyphLeft, glyphTop, Theme.Px(14), Theme.Px(14));
                g.DrawLine(pen, glyphLeft, glyphTop + Theme.Px(5), glyphLeft + Theme.Px(14), glyphTop + Theme.Px(5));
                g.DrawLine(pen, Theme.Px(16), glyphTop, Theme.Px(16), glyphTop + Theme.Px(14));
            }
            string shown = string.IsNullOrEmpty(_selected) ? "请选择工作表" : _selected;
            bool selectedStillExists = false;
            foreach (string existing in _items)
            {
                if (string.Equals(existing, _selected, StringComparison.OrdinalIgnoreCase))
                {
                    selectedStillExists = true;
                    break;
                }
            }
            if (!string.IsNullOrEmpty(_selected) && !selectedStillExists) shown += "（当前）";
            Color textColor = string.IsNullOrEmpty(_selected) ? Theme.TextMuted : Theme.TextPrimary;
            int textWidth = Width - Theme.Px(36) - Theme.Px(24);
            string fitted = Theme.FitText(g, shown, Font, textWidth);
            TextRenderer.DrawText(g, fitted, Font, new Rectangle(Theme.Px(34), 0, textWidth, Height), textColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
            using (var pen = new Pen(Theme.TextSecondary, 1.5f * Theme.Scale))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                int cx = Width - Theme.Px(17), cy = Height / 2;
                g.DrawLine(pen, cx - Theme.Px(4), cy - Theme.Px(2), cx, cy + Theme.Px(2));
                g.DrawLine(pen, cx, cy + Theme.Px(2), cx + Theme.Px(4), cy - Theme.Px(2));
            }
        }

        protected override void OnClick(EventArgs e)
        {
            base.OnClick(e);
            if (!Enabled || _items.Count == 0) return;
            var menu = new ContextMenuStrip
            {
                ShowImageMargin = false,
                ShowCheckMargin = true,
                Font = Theme.Font(9f),
                RenderMode = ToolStripRenderMode.System,
                AutoSize = true,
                MinimumSize = new Size(Theme.Px(200), 0)
            };
            foreach (string itemName in _items)
            {
                string captured = itemName;
                var menuItem = new ToolStripMenuItem(captured);
                menuItem.Checked = string.Equals(captured, _selected, StringComparison.OrdinalIgnoreCase);
                menuItem.Click += delegate
                {
                    var handler = SheetChosen;
                    if (handler != null) handler(captured);
                };
                menu.Items.Add(menuItem);
            }
            _menuOpen = true;
            menu.Closed += delegate
            {
                _menuOpen = false;
                Invalidate();
                // The item's Click handler runs inside the menu's message loop.
                // Dispose after that loop unwinds, otherwise the ToolStrip throws
                // "Cannot access a disposed object" while completing the click.
                try { BeginInvoke(new Action(delegate { try { menu.Dispose(); } catch { } })); }
                catch { }
            };
            menu.Show(this, new Point(0, Height + Theme.Px(3)));
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
    }

    public sealed class StatusBanner : Control
    {
        public Color BannerBackColor { get; set; } = Theme.PrimarySoft;
        public Color BannerTextColor { get; set; } = Theme.PrimaryDark;
        public Color BannerDotColor { get; set; } = Theme.Primary;
        private string _message = "";
        public string MessageText
        {
            get { return _message; }
            set { _message = value ?? ""; Invalidate(); }
        }
        public StatusBanner()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Background;
            Font = Theme.Font(8.3f);
        }

        protected override void OnPaintBackground(PaintEventArgs e) { e.Graphics.Clear(BackColor); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            Theme.FillRound(g, rect, Theme.Px(9), BannerBackColor);
            using (var brush = new SolidBrush(BannerDotColor))
                g.FillEllipse(brush, Theme.Px(11), Height / 2 - Theme.Px(3), Theme.Px(6), Theme.Px(6));
            TextRenderer.DrawText(g, _message, Font, new Rectangle(Theme.Px(25), Theme.Px(1), Width - Theme.Px(34), Height - Theme.Px(2)), BannerTextColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
        }
    }

    public sealed class EmptyStatePanel : Control
    {
        public string Title { get; set; } = "";
        public string Body { get; set; } = "";
        public string Glyph { get; set; } = "search";
        public EmptyStatePanel()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw, true);
            BackColor = Theme.Background;
        }

        protected override void OnPaintBackground(PaintEventArgs e) { e.Graphics.Clear(BackColor); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int centerX = Width / 2;
            int top = Math.Max(Theme.Px(18), (Height - Theme.Px(176)) / 2);
            int circleSize = Theme.Px(68);
            var circle = new Rectangle(centerX - circleSize / 2, top, circleSize, circleSize);
            Theme.FillRound(g, circle, Theme.Px(22), Theme.PrimarySoft);
            using (var pen = new Pen(Theme.Primary, 1.8f * Theme.Scale))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                int cx = centerX, cy = top + Theme.Px(34);
                if (Glyph == "clock")
                {
                    g.DrawEllipse(pen, cx - Theme.Px(14), cy - Theme.Px(14), Theme.Px(28), Theme.Px(28));
                    g.DrawLine(pen, cx, cy - Theme.Px(8), cx, cy);
                    g.DrawLine(pen, cx, cy, cx + Theme.Px(6), cy + Theme.Px(4));
                }
                else if (Glyph == "table")
                {
                    var page = new Rectangle(cx - Theme.Px(12), cy - Theme.Px(15), Theme.Px(24), Theme.Px(30));
                    Theme.DrawRound(g, page, Theme.Px(3), Theme.Primary, 1.8f * Theme.Scale);
                    g.DrawLine(pen, cx - Theme.Px(7), cy - Theme.Px(6), cx + Theme.Px(7), cy - Theme.Px(6));
                    g.DrawLine(pen, cx - Theme.Px(7), cy + Theme.Px(1), cx + Theme.Px(7), cy + Theme.Px(1));
                    g.DrawLine(pen, cx - Theme.Px(7), cy + Theme.Px(8), cx + Theme.Px(7), cy + Theme.Px(8));
                    g.DrawLine(pen, cx - Theme.Px(1), cy - Theme.Px(10), cx - Theme.Px(1), cy + Theme.Px(11));
                }
                else
                {
                    g.DrawEllipse(pen, cx - Theme.Px(14), cy - Theme.Px(14), Theme.Px(22), Theme.Px(22));
                    g.DrawLine(pen, cx + Theme.Px(3), cy + Theme.Px(3), cx + Theme.Px(13), cy + Theme.Px(13));
                    using (var soft = new SolidBrush(Theme.PrimarySoft))
                        g.FillEllipse(soft, cx - Theme.Px(7), cy - Theme.Px(7), Theme.Px(8), Theme.Px(8));
                }
            }
            using (var titleFont = Theme.Font(11f, FontStyle.Bold))
            using (var bodyFont = Theme.Font(8.6f))
            {
                int y = top + Theme.Px(84);
                int titleHeight = Theme.Px(24);
                TextRenderer.DrawText(g, Title, titleFont, new Rectangle(Theme.Px(10), y, Width - Theme.Px(20), titleHeight), Theme.TextPrimary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                y += titleHeight + Theme.Px(6);
                TextRenderer.DrawText(g, Body, bodyFont, new Rectangle(Theme.Px(26), y, Width - Theme.Px(52), Math.Max(Theme.Px(20), Height - y - Theme.Px(12))),
                    Theme.TextSecondary,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            }
        }
    }
}
