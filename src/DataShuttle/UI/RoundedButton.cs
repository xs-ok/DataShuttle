using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    internal sealed class DialogRoundedButton : Button
    {
        public bool Primary { get; set; }
        public bool Selected { get; set; }
        public int CornerRadius { get; set; }

        public DialogRoundedButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            CornerRadius = Theme.Px(6);
            Cursor = Cursors.Hand;
            BackColor = Color.White;
            UseVisualStyleBackColor = false;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.Clear(BackColor);
            var rect = new Rectangle(0, 0, Width, Height);
            bool hover = ClientRectangle.Contains(PointToClient(Cursor.Position));
            Color fill;
            Color border;
            Color text;
            if (!Enabled)
            {
                fill = Color.FromArgb(245, 247, 250);
                border = Theme.Border;
                text = Theme.TextMuted;
            }
            else if (Selected)
            {
                fill = Theme.PrimarySoft;
                border = Theme.Primary;
                text = Theme.PrimaryDark;
            }
            else if (Primary)
            {
                fill = hover ? Theme.PrimaryDark : Theme.Primary;
                border = fill;
                text = Color.White;
            }
            else
            {
                fill = hover ? Theme.PrimarySoft : Color.White;
                border = hover ? Theme.Primary : Theme.BorderStrong;
                text = Theme.TextPrimary;
            }
            Theme.FillRound(g, rect, CornerRadius, fill);
            Theme.DrawRound(g, rect, CornerRadius, border, Math.Max(1f, Theme.Scale));
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); Invalidate(); }
        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }
        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); Invalidate(); }
    }
}
