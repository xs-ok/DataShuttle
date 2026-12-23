using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    internal static class Theme
    {
        /// <summary>
        /// Word hosts the pane at the monitor DPI (often 192 on a 4K display).
        /// GDI+ point-sized fonts scale automatically; layout geometry is scaled
        /// through Px() so the control is readable and not clipped at any DPI.
        /// </summary>
        public static float Scale = 1f;
        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        public static int GetDpi(IntPtr hwnd)
        {
            try
            {
                if (hwnd != IntPtr.Zero)
                {
                    uint dpi = GetDpiForWindow(hwnd);
                    if (dpi >= 72) return (int)dpi;
                }
            }
            catch { }
            return 96;
        }

        public static int Px(int value) { return (int)Math.Round(value * Scale); }
        public static int Px(float value) { return (int)Math.Round(value * Scale); }
        public static Point Point(int x, int y) { return new Point(Px(x), Px(y)); }

        public static readonly Color Background = Color.FromArgb(245, 247, 251);
        public static readonly Color Surface = Color.White;
        public static readonly Color SurfaceMuted = Color.FromArgb(249, 250, 251);
        public static readonly Color Border = Color.FromArgb(228, 231, 236);
        public static readonly Color BorderStrong = Color.FromArgb(208, 213, 221);
        public static readonly Color TextPrimary = Color.FromArgb(24, 34, 48);
        public static readonly Color TextSecondary = Color.FromArgb(102, 112, 133);
        public static readonly Color TextMuted = Color.FromArgb(152, 162, 179);
        public static readonly Color Primary = Color.FromArgb(37, 99, 235);
        public static readonly Color PrimaryDark = Color.FromArgb(29, 78, 216);
        public static readonly Color PrimarySoft = Color.FromArgb(234, 242, 255);
        public static readonly Color PrimarySoftStrong = Color.FromArgb(219, 234, 254);
        public static readonly Color Success = Color.FromArgb(18, 183, 106);
        public static readonly Color SuccessSoft = Color.FromArgb(236, 253, 243);
        public static readonly Color Danger = Color.FromArgb(217, 45, 32);
        public static readonly Color DangerSoft = Color.FromArgb(254, 243, 242);
        public static readonly Color Warning = Color.FromArgb(217, 119, 6);
        public static readonly Color WarningSoft = Color.FromArgb(255, 250, 235);
        public static readonly Color Highlight = Color.FromArgb(20, 115, 230);

        private static string _fontFamily;
        public static string UiFontFamily
        {
            get
            {
                if (_fontFamily == null)
                {
                    _fontFamily = "Microsoft YaHei UI";
                    try
                    {
                        using (var test = new Font(_fontFamily, 9f))
                        {
                            if (!string.Equals(test.Name, _fontFamily, StringComparison.OrdinalIgnoreCase))
                                _fontFamily = "Microsoft YaHei";
                        }
                    }
                    catch { _fontFamily = "Segoe UI"; }
                }
                return _fontFamily;
            }
        }

        public static Font Font(float size, FontStyle style = FontStyle.Regular)
        {
            return new Font(UiFontFamily, size, style, GraphicsUnit.Point);
        }

        public static GraphicsPath RoundRect(Rectangle rect, int radius)
        {
            var path = new GraphicsPath();
            if (rect.Width <= 0 || rect.Height <= 0) return path;
            int r = Math.Max(0, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2));
            if (r == 0)
            {
                path.AddRectangle(rect);
                path.CloseFigure();
                return path;
            }
            int d = r * 2;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static void FillRound(Graphics g, Rectangle rect, int radius, Color color)
        {
            using (var path = RoundRect(rect, radius))
            using (var brush = new SolidBrush(color))
            {
                g.FillPath(brush, path);
            }
        }

        public static void DrawRound(Graphics g, Rectangle rect, int radius, Color color, float width = 1f)
        {
            using (var path = RoundRect(rect, radius))
            using (var pen = new Pen(color, width))
            {
                pen.Alignment = PenAlignment.Inset;
                g.DrawPath(pen, path);
            }
        }

        public static void FillRound(Graphics g, RectangleF rect, float radius, Color color)
        {
            using (var path = RoundRectF(rect, radius))
            using (var brush = new SolidBrush(color))
            {
                g.FillPath(brush, path);
            }
        }

        private static GraphicsPath RoundRectF(RectangleF rect, float radius)
        {
            var path = new GraphicsPath();
            float r = Math.Max(0, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2f));
            if (r <= 0) { path.AddRectangle(rect); return path; }
            float d = r * 2;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static string FitText(Graphics g, string text, Font font, int maxWidth)
        {
            if (text == null) return "";
            if (maxWidth <= 8) return "";
            if (TextRenderer.MeasureText(g, text, font, new Size(int.MaxValue, int.MaxValue),
                    TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width <= maxWidth)
                return text;
            if (maxWidth <= 22) return "…";
            int lo = 0, hi = text.Length;
            while (lo < hi)
            {
                int mid = (lo + hi + 1) / 2;
                if (TextRenderer.MeasureText(g, text.Substring(0, mid) + "…", font,
                        new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width <= maxWidth)
                    lo = mid;
                else
                    hi = mid - 1;
            }
            return text.Substring(0, Math.Max(0, lo)) + "…";
        }

        public static int Measure(string text, Font font)
        {
            return TextRenderer.MeasureText(text ?? "", font, new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width;
        }

        public static Color WithAlpha(Color color, int alpha)
        {
            return Color.FromArgb(Math.Max(0, Math.Min(255, alpha)), color);
        }
    }
}
