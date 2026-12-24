using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    /// <summary>
    /// Ribbon icons. Every button uses the same Tabler Icons outline family, rendered as
    /// white glyphs on a rounded theme-coloured tile. Keeping the source SVGs and their
    /// license next to this file makes the icon set easy to audit and update.
    /// The product logo is a separate brand asset under UI/Logo.
    /// </summary>
    internal static class RibbonIcons
    {
        private sealed class IconSpec
        {
            public string GlyphFile;
            public Color Top;
            public Color Bottom;
        }

        private static readonly Dictionary<string, IconSpec> Specs = new Dictionary<string, IconSpec>(StringComparer.Ordinal)
        {
            // Source: https://tabler.io/icons/icon/file-spreadsheet
            { "DS_ChooseExcel", new IconSpec { GlyphFile = "file-spreadsheet.png", Top = Color.FromArgb(24, 163, 101), Bottom = Color.FromArgb(16, 124, 65) } },
            // Source: https://tabler.io/icons/icon/table-shortcut
            { "DS_Sheet", new IconSpec { GlyphFile = "table-shortcut.png", Top = Color.FromArgb(56, 189, 248), Bottom = Color.FromArgb(2, 132, 199) } },
            // Source: https://tabler.io/icons/icon/refresh
            { "DS_Update", new IconSpec { GlyphFile = "refresh.png", Top = Color.FromArgb(59, 130, 246), Bottom = Color.FromArgb(29, 78, 216) } },
            // Source: https://tabler.io/icons/icon/layout-dashboard
            { "DS_ShowData", new IconSpec { GlyphFile = "layout-dashboard.png", Top = Color.FromArgb(14, 165, 233), Bottom = Color.FromArgb(3, 105, 161) } },
            // Source: https://tabler.io/icons/icon/history
            { "DS_ShowHistory", new IconSpec { GlyphFile = "history.png", Top = Color.FromArgb(45, 212, 191), Bottom = Color.FromArgb(13, 148, 136) } },
            // Same glyph as one-click black; only the tile colour differs. The blue
            // matches the colour applied by "highlight" (Theme.Highlight).
            { "DS_Highlight", new IconSpec { GlyphFile = "text-color.png", Top = Theme.Highlight, Bottom = Theme.Highlight } },
            // Source: https://tabler.io/icons/icon/text-color
            { "DS_Black", new IconSpec { GlyphFile = "text-color.png", Top = Color.FromArgb(71, 85, 105), Bottom = Color.FromArgb(30, 41, 59) } },
            // Source: https://tabler.io/icons/icon/table
            { "DS_TableStyleApply", new IconSpec { GlyphFile = "table.png", Top = Color.FromArgb(245, 158, 11), Bottom = Color.FromArgb(217, 119, 6) } },
            // Source: https://tabler.io/icons/icon/settings
            { "DS_TableStyleConfig", new IconSpec { GlyphFile = "settings.png", Top = Color.FromArgb(99, 102, 241), Bottom = Color.FromArgb(67, 56, 202) } },
            // Source: https://tabler.io/icons/icon/help-circle
            { "DS_Help", new IconSpec { GlyphFile = "help-circle.png", Top = Color.FromArgb(99, 102, 241), Bottom = Color.FromArgb(67, 56, 202) } }
        };

        private const string ResourcePrefix = "DataShuttle.UI.Icons.";
        private static readonly Dictionary<string, Bitmap> GlyphCache = new Dictionary<string, Bitmap>();
        private static readonly Dictionary<string, Bitmap> IconCache = new Dictionary<string, Bitmap>();

        public static Bitmap Get(string id, float scale)
        {
            if (string.IsNullOrEmpty(id)) return null;
            string key = id + "@" + scale.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
            Bitmap bitmap;
            if (!IconCache.TryGetValue(key, out bitmap))
            {
                bitmap = Create(id, scale);
                if (bitmap != null) IconCache[key] = bitmap;
            }
            return bitmap;
        }

        private static Bitmap Create(string id, float scale)
        {
            IconSpec spec;
            if (!Specs.TryGetValue(id, out spec)) return null;
            Bitmap glyph = GetGlyph(spec.GlyphFile);
            if (glyph == null) return null;

            int pixels = (int)Math.Round(32f * scale);
            var bitmap = new Bitmap(pixels, pixels, PixelFormat.Format32bppArgb);
            bitmap.SetResolution(96f * scale, 96f * scale);
            using (Graphics g = Graphics.FromImage(bitmap))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.ScaleTransform(scale, scale);

                var tile = new Rectangle(1, 1, 30, 30);
                using (var path = Theme.RoundRect(tile, 8))
                using (var brush = new LinearGradientBrush(tile, spec.Top, spec.Bottom, 125f))
                    g.FillPath(brush, path);
                using (var highlight = new Pen(Color.FromArgb(28, Color.White), 1f))
                using (var path = Theme.RoundRect(new Rectangle(2, 2, 28, 28), 7))
                    g.DrawPath(highlight, path);

                // Tabler draws at 24 units with a 2-unit stroke. Drawing the glyph at
                // 23 logical units inside the 32-unit tile keeps a clean, even margin.
                const float glyphSize = 23f;
                var destination = new RectangleF((32f - glyphSize) / 2f, (32f - glyphSize) / 2f, glyphSize, glyphSize);
                g.DrawImage(glyph, destination);
            }
            return bitmap;
        }

        private static Bitmap GetGlyph(string fileName)
        {
            Bitmap glyph;
            if (GlyphCache.TryGetValue(fileName, out glyph)) return glyph;
            try
            {
                using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(ResourcePrefix + fileName))
                {
                    if (stream == null) return null;
                    using (var image = Image.FromStream(stream))
                        glyph = new Bitmap(image);
                }
            }
            catch { return null; }
            GlyphCache[fileName] = glyph;
            return glyph;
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
