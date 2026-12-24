using System;
using System.Collections.Generic;
using System.Drawing;
using System.Web.Script.Serialization;
using Word = Microsoft.Office.Interop.Word;

namespace DataShuttle
{
    /// <summary>Raised for errors that are useful to show to the end user.</summary>
    public sealed class ShuttleException : Exception
    {
        public ShuttleException(string message) : base(message) { }
        public ShuttleException(string message, Exception inner) : base(message, inner) { }
    }

    /// <summary>The part of the add-in state that is embedded in a Word document.</summary>
    public sealed class DocumentState
    {
        public int SchemaVersion { get; set; } = 1;
        public string WorkbookPath { get; set; } = "";
        public string SheetName { get; set; } = "";
        /// <summary>Length + UTC last-write ticks of the workbook copy that produced Items.</summary>
        public string SourceStamp { get; set; } = "";
        public DateTime? LastUpdatedAt { get; set; }
        public List<DataItem> Items { get; set; } = new List<DataItem>();
        public List<UpdateRecord> History { get; set; } = new List<UpdateRecord>();

        [ScriptIgnore]
        public bool HasSource { get { return !string.IsNullOrWhiteSpace(WorkbookPath); } }

        [ScriptIgnore]
        public string WorkbookName
        {
            get
            {
                if (string.IsNullOrWhiteSpace(WorkbookPath)) return "";
                try { return System.IO.Path.GetFileName(WorkbookPath); }
                catch { return WorkbookPath; }
            }
        }

        public DataItem FindByName(string name)
        {
            if (name == null) return null;
            foreach (var item in Items)
            {
                if (string.Equals(item.Name, name, StringComparison.Ordinal)) return item;
            }
            return null;
        }

        public DataItem FindById(string id)
        {
            if (id == null) return null;
            foreach (var item in Items)
            {
                if (string.Equals(item.Id, id, StringComparison.Ordinal)) return item;
            }
            return null;
        }
    }

    public sealed class DataItem
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public string Value { get; set; } = "";
        public bool Missing { get; set; }
        public int? FixedColorArgb { get; set; }

        [ScriptIgnore]
        public string Tag { get { return ReferenceTag.Prefix + Id; } }

        [ScriptIgnore]
        public bool HasFixedColor { get { return FixedColorArgb.HasValue; } }

        public Color? GetFixedColor()
        {
            if (!FixedColorArgb.HasValue) return null;
            return Color.FromArgb(FixedColorArgb.Value);
        }
    }

    public sealed class UpdateRecord
    {
        public string Id { get; set; } = "";
        public DateTime Time { get; set; }
        public string WorkbookPath { get; set; } = "";
        public string WorkbookName { get; set; } = "";
        public string SheetName { get; set; } = "";
        public bool IsImport { get; set; }
        public int ValuesUpdated { get; set; }
        public int ReferencesUpdated { get; set; }
        public List<ChangeRecord> Changes { get; set; } = new List<ChangeRecord>();
    }

    public sealed class ChangeRecord
    {
        public string DataId { get; set; } = "";
        public string Name { get; set; } = "";
        public string Kind { get; set; } = ""; // added, changed, deleted, restored
        public string OldValue { get; set; } = "";
        public string NewValue { get; set; } = "";
    }

    public static class ReferenceTag
    {
        public const string Prefix = "DS:";

        public static bool TryGetId(string tag, out string id)
        {
            id = null;
            if (string.IsNullOrEmpty(tag) || !tag.StartsWith(Prefix, StringComparison.Ordinal)) return false;
            id = tag.Substring(Prefix.Length);
            return id.Length > 0;
        }
    }

    public sealed class ReferenceInfo
    {
        public string DataId;
        public string Tag;
        public Word.ContentControl Control;
        public Word.Field Field;
        public int Start;
        public int End;
    }

    public sealed class LocateResult
    {
        public bool Found;
        public int Ordinal;
        public int Total;
        public string Message = "";
    }

    public sealed class ExcelRow
    {
        public int RowNumber;
        public string Name = "";
        public string Value = "";
    }

    public sealed class ExcelSnapshot
    {
        public string SheetName = "";
        public List<ExcelRow> Rows = new List<ExcelRow>();
        public List<string> Warnings = new List<string>();
    }

    public sealed class ImportResult
    {
        public UpdateRecord Record;
        public List<string> Warnings = new List<string>();
        public int RowCount;
        public DocumentState State;
        public bool UsedCache;
        public Dictionary<string, int> UsageCounts = new Dictionary<string, int>(StringComparer.Ordinal);
        public Dictionary<string, Color> ReferenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
    }

    /// <summary>
    /// A cheap fingerprint for the saved workbook. Comparing length and UTC last-write
    /// ticks lets an update skip Excel entirely when nothing was saved since the last read.
    /// </summary>
    public static class SourceFingerprint
    {
        public static string Compute(string path)
        {
            try
            {
                var file = new System.IO.FileInfo(path);
                if (!file.Exists) return "";
                return file.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" +
                       file.LastWriteTimeUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            catch { return ""; }
        }
    }

    public static class TimeText
    {
        /// <summary>
        /// JavaScriptSerializer turns DateTime values into UTC on round-trip.
        /// Convert them back to the Word user's local time before showing them.
        /// </summary>
        public static DateTime ToLocal(DateTime value)
        {
            if (value.Kind == DateTimeKind.Local) return value;
            if (value.Kind == DateTimeKind.Unspecified)
                return DateTime.SpecifyKind(value, DateTimeKind.Utc).ToLocalTime();
            return value.ToLocalTime();
        }

        public static string Format(DateTime value)
        {
            return ToLocal(value).ToString("yyyy-MM-dd HH:mm:ss");
        }
    }
}
