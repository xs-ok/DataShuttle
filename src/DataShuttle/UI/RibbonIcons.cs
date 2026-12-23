using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    /// <summary>
    /// Crisp, dependency-free Ribbon icons painted into 32-DIP bitmaps at the
    /// monitor's actual DPI. Keeping them in code avoids shipping loose image files
    /// and makes the add-in easy to package and update.
    /// </summary>
    internal static class RibbonIcons
    {
        private static readonly Dictionary<string, Bitmap> Cache = new Dictionary<string, Bitmap>();

        public static Bitmap Get(string id, float scale)
        {
            if (string.IsNullOrEmpty(id)) return null;
            string key = id + "@" + scale.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
            Bitmap bitmap;
            if (!Cache.TryGetValue(key, out bitmap))
            {
                bitmap = Create(id, scale);
                Cache[key] = bitmap;
            }
            return bitmap;
        }

        private static Bitmap Create(string id, float scale)
        {
            int pixels = (int)Math.Round(32f * scale);
            var bitmap = new Bitmap(pixels, pixels, PixelFormat.Format32bppArgb);
            bitmap.SetResolution(96f * scale, 96f * scale);
            using (Graphics g = Graphics.FromImage(bitmap))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.ScaleTransform(scale, scale);
                switch (id)
                {
                    case "DS_ChooseExcel": DrawExcel(g); break;
                    case "DS_Sheet": DrawSheetSwitch(g); break;
                    case "DS_Update": DrawUpdate(g); break;
                    case "DS_ShowData": DrawDataList(g); break;
                    case "DS_ShowHistory": DrawHistory(g); break;
                    case "DS_Highlight": DrawLetter(g, "A", Color.FromArgb(245, 158, 11), Color.FromArgb(217, 119, 6), true); break;
                    case "DS_Black": DrawLetter(g, "A", Color.FromArgb(71, 85, 105), Color.FromArgb(30, 41, 59), false); break;
                    case "DS_Help": DrawLetter(g, "?", Color.FromArgb(99, 102, 241), Color.FromArgb(67, 56, 202), false); break;
                    default: return null;
                }
            }
            return bitmap;
        }

        private static void Tile(Graphics g, Color top, Color bottom)
        {
            var rect = new Rectangle(1, 1, 30, 30);
            using (var path = Theme.RoundRect(rect, 8))
            using (var brush = new LinearGradientBrush(rect, top, bottom, 125f))
                g.FillPath(brush, path);
            // subtle top highlight
            using (var highlight = new Pen(Color.FromArgb(28, Color.White), 1f))
            using (var path = Theme.RoundRect(new Rectangle(2, 2, 28, 28), 7))
                g.DrawPath(highlight, path);
        }

        private static void DrawExcel(Graphics g)
        {
            Tile(g, Color.FromArgb(24, 163, 101), Color.FromArgb(16, 124, 65));
            // faint sheet grid behind the X
            using (var gridPen = new Pen(Color.FromArgb(70, Color.White), 1f))
            {
                g.DrawLine(gridPen, 7, 11, 25, 11);
                g.DrawLine(gridPen, 7, 16, 25, 16);
                g.DrawLine(gridPen, 7, 21, 25, 21);
                g.DrawLine(gridPen, 12, 7, 12, 25);
                g.DrawLine(gridPen, 20, 7, 20, 25);
            }
            using (var white = new SolidBrush(Color.White))
            using (var font = new Font("Segoe UI", 20f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var format = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                g.DrawString("X", font, white, new RectangleF(1, 1, 30, 30), format);
        }

        private static void DrawSheetSwitch(Graphics g)
        {
            Tile(g, Color.FromArgb(59, 130, 246), Color.FromArgb(37, 99, 235));
            using (var white = new SolidBrush(Color.White))
            using (var font = new Font("Segoe UI Symbol", 22f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var format = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                g.DrawString("⇄", font, white, new RectangleF(0, 1, 32, 30), format);
        }

        private static void DrawUpdate(Graphics g)
        {
            Tile(g, Color.FromArgb(59, 130, 246), Color.FromArgb(29, 78, 216));
            using (var pen = new Pen(Color.White, 2.6f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawArc(pen, 8, 8, 17, 17, -50, 245);
                g.DrawArc(pen, 8, 8, 17, 17, 130, 245);
                using (var brush = new SolidBrush(Color.White))
                {
                    g.FillPolygon(brush, new[] { new PointF(23.5f, 7.5f), new PointF(24.5f, 16f), new PointF(17f, 12f) });
                    g.FillPolygon(brush, new[] { new PointF(8.5f, 24.5f), new PointF(7.5f, 16f), new PointF(15f, 20f) });
                }
            }
        }

        private static void DrawDataList(Graphics g)
        {
            Tile(g, Color.FromArgb(56, 189, 248), Color.FromArgb(2, 132, 199));
            using (var pen = new Pen(Color.White, 2.3f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                foreach (int y in new[] { 10, 16, 22 })
                {
                    g.DrawLine(pen, 14, y, 24, y);
                    using (var dot = new SolidBrush(Color.White))
                        g.FillEllipse(dot, 7, y - 1.6f, 3.2f, 3.2f);
                }
            }
        }

        private static void DrawHistory(Graphics g)
        {
            Tile(g, Color.FromArgb(45, 212, 191), Color.FromArgb(13, 148, 136));
            using (var pen = new Pen(Color.White, 2.4f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawEllipse(pen, 7, 7, 18, 18);
                g.DrawLine(pen, 16, 10, 16, 16);
                g.DrawLine(pen, 16, 16, 20, 18.5f);
            }
        }

        private static void DrawLetter(Graphics g, string glyph, Color top, Color bottom, bool underline)
        {
            Tile(g, top, bottom);
            using (var white = new SolidBrush(Color.White))
            using (var font = new Font("Segoe UI", 20f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var format = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                g.DrawString(glyph, font, white, new RectangleF(0, glyph == "A" ? -1 : 0, 32, 29), format);
            if (underline)
            {
                using (var pen = new Pen(Color.White, 2.4f))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    g.DrawLine(pen, 10, 25, 22, 25);
                }
            }
        }
    }

    internal sealed class PictureConverter : AxHost
    {
        private PictureConverter() : base("00000000-0000-0000-0000-000000000000") { }

        public static object ToPictureDisp(Image image)
        {
            return GetIPictureDispFromPicture(image);
        }
    }
}
