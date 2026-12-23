using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    internal sealed class ColorPaletteSelectedEventArgs : EventArgs
    {
        public bool Automatic;
        public Color Color;
    }

    /// <summary>
    /// A compact Office-style colour palette opened by double-clicking a data card's
    /// font-colour button. It offers automatic (clear fixed colour), the theme grid,
    /// standard colours, and access to the system colour picker for arbitrary colours.
    /// </summary>
    internal sealed class ColorPaletteForm : Form
    {
        private enum PaletteHit { None, Automatic, Theme, Standard, OtherColors }

        private static readonly Color[] ThemeBaseColors =
        {
            Color.FromArgb(255, 255, 255), Color.FromArgb(0, 0, 0), Color.FromArgb(231, 230, 230), Color.FromArgb(68, 84, 106),
            Color.FromArgb(68, 114, 196), Color.FromArgb(237, 125, 49), Color.FromArgb(165, 165, 165), Color.FromArgb(255, 192, 0),
            Color.FromArgb(91, 155, 213), Color.FromArgb(112, 173, 71)
        };

        private static readonly Color[] StandardColors =
        {
            Color.FromArgb(192, 0, 0), Color.FromArgb(255, 0, 0), Color.FromArgb(255, 192, 0), Color.FromArgb(255, 255, 0),
            Color.FromArgb(146, 208, 80), Color.FromArgb(0, 176, 80), Color.FromArgb(0, 176, 240), Color.FromArgb(0, 112, 192),
            Color.FromArgb(0, 32, 96), Color.FromArgb(112, 48, 160)
        };

        private static readonly float[] TintMix = { 0f, 0.18f, 0.36f, 0.54f, 0.72f, 0.88f };

        private readonly Color _currentColor;
        private readonly Rectangle _autoRect, _themeGridRect, _standardRect, _otherRect;
        private readonly Rectangle _themeLabelRect, _standardLabelRect;
        private readonly int _cellSize, _gridGap, _cols;
        private PaletteHit _hoverKind = PaletteHit.None;
        private int _hoverRow = -1, _hoverCol = -1;
        private bool _selectionMade, _selectedAutomatic, _otherColorsOpen, _shown;

        /// <summary>Raised only after a swatch/automatic/other-colour choice was accepted.</summary>
        public event EventHandler<ColorPaletteSelectedEventArgs> ColorSelected;

        public ColorPaletteForm(Color currentColor, Point screenPoint)
        {
            _currentColor = currentColor;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DoubleBuffered = true;
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            KeyPreview = true;
            BackColor = Color.FromArgb(248, 249, 251);
            Font = Theme.Font(9.2f);
            Text = "字体颜色";

            _cols = ThemeBaseColors.Length;
            _cellSize = Theme.Px(20);
            _gridGap = Theme.Px(4);
            int gridWidth = _cols * _cellSize + (_cols - 1) * _gridGap;
            int padding = Theme.Px(22);
            int top = Theme.Px(8);
            int autoHeight = Theme.Px(30);
            _autoRect = new Rectangle(padding, top, gridWidth, autoHeight);
            top += autoHeight + Theme.Px(6);
            _themeLabelRect = new Rectangle(padding, top, gridWidth, Theme.Px(24));
            top += Theme.Px(24);
            _themeGridRect = new Rectangle(padding, top, gridWidth, 6 * _cellSize + 5 * _gridGap);
            top += _themeGridRect.Height + Theme.Px(12);
            _standardLabelRect = new Rectangle(padding, top, gridWidth, Theme.Px(24));
            top += Theme.Px(24);
            _standardRect = new Rectangle(padding, top, gridWidth, _cellSize);
            top += _cellSize + Theme.Px(12);
            _otherRect = new Rectangle(padding, top, gridWidth, Theme.Px(30));
            top += Theme.Px(30) + Theme.Px(8);
            ClientSize = new Size(gridWidth + padding * 2, top);
            Location = CalculateLocation(screenPoint);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
            using (var pen = new Pen(Color.FromArgb(180, 187, 199), Math.Max(1f, Theme.Scale)))
                e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            if (_hoverKind == PaletteHit.Automatic) DrawHover(g, _autoRect);
            if (_hoverKind == PaletteHit.OtherColors) DrawHover(g, _otherRect);

            // Automatic / clear fixed colour row.
            int autoSize = Theme.Px(16);
            var autoSwatch = new Rectangle(_autoRect.Left + Theme.Px(2),
                _autoRect.Top + (_autoRect.Height - autoSize) / 2, autoSize, autoSize);
            DrawSwatch(g, autoSwatch, Color.Black, false);
            using (var font = Theme.Font(9.6f))
                TextRenderer.DrawText(g, "自动(A)", font,
                    new Rectangle(autoSwatch.Right + Theme.Px(10), _autoRect.Top, _autoRect.Width - autoSize - Theme.Px(12), _autoRect.Height),
                    Theme.TextPrimary, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);

            DrawSectionTitle(g, _themeLabelRect, "主题颜色");
            for (int row = 0; row < 6; row++)
            {
                for (int col = 0; col < _cols; col++)
                {
                    Rectangle cell = ThemeCell(row, col);
                    Color color = GetThemeColor(row, col);
                    bool hover = _hoverKind == PaletteHit.Theme && _hoverRow == row && _hoverCol == col;
                    DrawSwatch(g, cell, color, hover);
                }
            }

            DrawSectionTitle(g, _standardLabelRect, "标准色");
            for (int col = 0; col < StandardColors.Length; col++)
            {
                Rectangle cell = StandardCell(col);
                bool hover = _hoverKind == PaletteHit.Standard && _hoverCol == col;
                DrawSwatch(g, cell, StandardColors[col], hover);
            }

            DrawOtherColors(g, _otherRect);
        }

        private static void DrawSectionTitle(Graphics g, Rectangle rect, string text)
        {
            using (var font = Theme.Font(9.4f, FontStyle.Bold))
                TextRenderer.DrawText(g, text, font, rect, Theme.TextPrimary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        private static void DrawHover(Graphics g, Rectangle rect)
        {
            using (var path = Theme.RoundRect(rect, Theme.Px(6)))
            using (var brush = new SolidBrush(Theme.PrimarySoft))
                g.FillPath(brush, path);
        }

        private static void DrawSwatch(Graphics g, Rectangle rect, Color color, bool hover)
        {
            using (var fill = new SolidBrush(color))
                g.FillRectangle(fill, rect);
            Color borderColor = hover ? Theme.Primary : Color.FromArgb(42, 0, 0, 0);
            using (var pen = new Pen(borderColor, hover ? Math.Max(2f, Theme.Scale * 1.5f) : 1f))
                g.DrawRectangle(pen, rect.X, rect.Y, rect.Width - 1, rect.Height - 1);
        }

        private void DrawOtherColors(Graphics g, Rectangle rect)
        {
            int icon = Theme.Px(16);
            var iconRect = new Rectangle(rect.Left + Theme.Px(2), rect.Top + (rect.Height - icon) / 2, icon, icon);
            using (var fill = new SolidBrush(Theme.Surface))
                g.FillEllipse(fill, iconRect);
            using (var pen = new Pen(Theme.TextSecondary, Math.Max(1f, Theme.Scale)))
                g.DrawEllipse(pen, iconRect);
            using (var red = new SolidBrush(Color.FromArgb(217, 45, 32)))
                g.FillEllipse(red, iconRect.X + Theme.Px(3), iconRect.Y + Theme.Px(4), Theme.Px(4), Theme.Px(4));
            using (var amber = new SolidBrush(Color.FromArgb(217, 119, 6)))
                g.FillEllipse(amber, iconRect.X + Theme.Px(8), iconRect.Y + Theme.Px(3), Theme.Px(4), Theme.Px(4));
            using (var blue = new SolidBrush(Theme.Primary))
                g.FillEllipse(blue, iconRect.X + Theme.Px(5), iconRect.Y + Theme.Px(9), Theme.Px(4), Theme.Px(4));
            using (var font = Theme.Font(9.4f))
                TextRenderer.DrawText(g, "其他颜色(M)...", font,
                    new Rectangle(iconRect.Right + Theme.Px(10), rect.Top, rect.Width - icon - Theme.Px(12), rect.Height),
                    Theme.TextPrimary, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        private Rectangle ThemeCell(int row, int col)
        {
            return new Rectangle(_themeGridRect.Left + col * (_cellSize + _gridGap),
                _themeGridRect.Top + row * (_cellSize + _gridGap), _cellSize, _cellSize);
        }

        private Rectangle StandardCell(int col)
        {
            return new Rectangle(_standardRect.Left + col * (_cellSize + _gridGap),
                _standardRect.Top, _cellSize, _cellSize);
        }

        private static Color GetThemeColor(int row, int col)
        {
            Color baseColor = ThemeBaseColors[col];
            float mix = TintMix[Math.Max(0, Math.Min(TintMix.Length - 1, row))];
            if (mix <= 0f) return baseColor;
            return Color.FromArgb(
                (int)Math.Round(baseColor.R + (255 - baseColor.R) * mix),
                (int)Math.Round(baseColor.G + (255 - baseColor.G) * mix),
                (int)Math.Round(baseColor.B + (255 - baseColor.B) * mix));
        }

        private Point CalculateLocation(Point screenPoint)
        {
            Screen screen = Screen.FromPoint(screenPoint);
            Rectangle area = screen.WorkingArea;
            int margin = Theme.Px(8);
            int x = Math.Max(area.Left + margin, Math.Min(screenPoint.X - Theme.Px(20), area.Right - Width - margin));
            int y = screenPoint.Y + Theme.Px(12);
            if (y + Height > area.Bottom - margin)
                y = Math.Max(area.Top + margin, screenPoint.Y - Height - Theme.Px(12));
            return new Point(x, y);
        }

        private void HitTest(Point point, out PaletteHit kind, out int row, out int col)
        {
            kind = PaletteHit.None;
            row = -1;
            col = -1;
            if (_autoRect.Contains(point)) { kind = PaletteHit.Automatic; return; }
            if (_otherRect.Contains(point)) { kind = PaletteHit.OtherColors; return; }
            if (_themeGridRect.Contains(point))
            {
                for (int r = 0; r < 6; r++)
                {
                    for (int c = 0; c < _cols; c++)
                    {
                        if (ThemeCell(r, c).Contains(point))
                        {
                            kind = PaletteHit.Theme; row = r; col = c; return;
                        }
                    }
                }
            }
            if (_standardRect.Contains(point))
            {
                for (int c = 0; c < StandardColors.Length; c++)
                {
                    if (StandardCell(c).Contains(point)) { kind = PaletteHit.Standard; row = 0; col = c; return; }
                }
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            PaletteHit kind;
            int row, col;
            HitTest(e.Location, out kind, out row, out col);
            if (kind != _hoverKind || row != _hoverRow || col != _hoverCol)
            {
                _hoverKind = kind;
                _hoverRow = row;
                _hoverCol = col;
                Cursor = kind == PaletteHit.None ? Cursors.Default : Cursors.Hand;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hoverKind != PaletteHit.None)
            {
                _hoverKind = PaletteHit.None;
                _hoverRow = _hoverCol = -1;
                Cursor = Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            PaletteHit kind;
            int row, col;
            HitTest(e.Location, out kind, out row, out col);
            if (kind == PaletteHit.None) return;
            if (kind == PaletteHit.Automatic)
            {
                FinishSelection(true, Color.Black);
                return;
            }
            if (kind == PaletteHit.Theme)
            {
                FinishSelection(false, GetThemeColor(row, col));
                return;
            }
            if (kind == PaletteHit.Standard)
            {
                FinishSelection(false, StandardColors[col]);
                return;
            }
            if (kind == PaletteHit.OtherColors)
            {
                _otherColorsOpen = true;
                try
                {
                    using (var dialog = new ColorDialog())
                    {
                        dialog.AllowFullOpen = true;
                        dialog.FullOpen = true;
                        dialog.AnyColor = true;
                        dialog.SolidColorOnly = false;
                        dialog.Color = _currentColor;
                        if (dialog.ShowDialog(this) == DialogResult.OK)
                            FinishSelection(false, dialog.Color);
                    }
                }
                finally { _otherColorsOpen = false; }
            }
        }

        private void FinishSelection(bool automatic, Color color)
        {
            _selectedAutomatic = automatic;
            _selectedColor = color;
            _selectionMade = true;
            Close();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            _shown = true;
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            // Modeless flyout: clicking anywhere outside (Word, the task pane,
            // another application or the desktop) dismisses it without applying.
            // Keep it alive while its owned system colour dialog is open.
            if (_shown && !_selectionMade && !_otherColorsOpen && Visible && !IsDisposed)
                Close();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);
            if (!_selectionMade) return;
            var handler = ColorSelected;
            if (handler != null)
                handler(this, new ColorPaletteSelectedEventArgs { Automatic = _selectedAutomatic, Color = _selectedColor });
        }

        private Color _selectedColor;

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Escape)
            {
                _selectionMade = false;
                Close();
            }
        }
    }
}
