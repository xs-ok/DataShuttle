using System;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace DataShuttle
{
    public sealed class TableStyleFontConfig
    {
        public string chinese { get; set; }
        public string western { get; set; }
        public double? sizePt { get; set; }
        public bool? bold { get; set; }
    }

    public sealed class TableStyleConfig
    {
        public double? rowHeightCm { get; set; }
        public string cellAlignment { get; set; }
        public TableStyleFontConfig headerFont { get; set; }
        public TableStyleFontConfig bodyFont { get; set; }
        public bool? repeatHeader { get; set; }
        public bool? threeLineTable { get; set; }
    }

    internal static class TableStyleConfigStore
    {
        public static string ConfigDirectory
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "DataShuttle"); }
        }

        public static string ConfigPath
        {
            get { return Path.Combine(ConfigDirectory, "table-style-config.json"); }
        }

        public static TableStyleConfig Load()
        {
            try
            {
                if (!File.Exists(ConfigPath)) return new TableStyleConfig();
                string text = File.ReadAllText(ConfigPath, Encoding.UTF8);
                if (string.IsNullOrWhiteSpace(text)) return new TableStyleConfig();
                var serializer = new JavaScriptSerializer();
                TableStyleConfig config = serializer.Deserialize<TableStyleConfig>(text);
                return Normalize(config);
            }
            catch
            {
                return new TableStyleConfig();
            }
        }

        public static void Save(TableStyleConfig config)
        {
            TableStyleConfig normalized = Normalize(config ?? new TableStyleConfig());
            Directory.CreateDirectory(ConfigDirectory);
            var serializer = new JavaScriptSerializer();
            File.WriteAllText(ConfigPath, serializer.Serialize(normalized), new UTF8Encoding(false));
        }

        public static TableStyleConfig Normalize(TableStyleConfig config)
        {
            if (config == null) config = new TableStyleConfig();
            if (config.rowHeightCm.HasValue && config.rowHeightCm.Value <= 0) config.rowHeightCm = null;
            config.cellAlignment = NormalizeCellAlignment(config.cellAlignment);
            config.headerFont = NormalizeFont(config.headerFont);
            config.bodyFont = NormalizeFont(config.bodyFont);
            return config;
        }

        private static TableStyleFontConfig NormalizeFont(TableStyleFontConfig font)
        {
            if (font == null) return null;
            if (string.IsNullOrWhiteSpace(font.chinese)) font.chinese = null;
            if (string.IsNullOrWhiteSpace(font.western)) font.western = null;
            if (font.sizePt.HasValue && font.sizePt.Value <= 0) font.sizePt = null;
            return font;
        }

        public static bool HasFont(TableStyleFontConfig font)
        {
            return font != null &&
                   (!string.IsNullOrWhiteSpace(font.chinese) || !string.IsNullOrWhiteSpace(font.western) ||
                    font.sizePt.HasValue || font.bold.HasValue);
        }

        public static bool HasAny(TableStyleConfig config)
        {
            if (config == null) return false;
            return config.rowHeightCm.HasValue ||
                   !string.IsNullOrWhiteSpace(config.cellAlignment) ||
                   config.repeatHeader.HasValue ||
                   config.threeLineTable.HasValue ||
                   HasFont(config.headerFont) ||
                   HasFont(config.bodyFont);
        }

        private static string NormalizeCellAlignment(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return null;
            string normalized = value.Trim().ToLowerInvariant();
            switch (normalized)
            {
                case "left-top": case "center-top": case "right-top":
                case "left-center": case "center-center": case "right-center":
                case "left-bottom": case "center-bottom": case "right-bottom":
                    return normalized;
                default:
                    return null;
            }
        }
    }
}
