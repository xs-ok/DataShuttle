using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace DataShuttle
{
    /// <summary>
    /// DOCVARIABLE field carrier: required in binary .doc and also read in OOXML
    /// documents so references survive .doc -> .docx conversion. The instruction
    /// embeds the data id; a per-data document variable holds the current display
    /// value, which also lets Word refresh the field itself without the add-in.
    /// </summary>
    public sealed partial class ShuttleEngine
    {
        private const string LegacyValueVariablePrefix = "DSV_";
        private static readonly Regex LegacyDocVariablePattern = new Regex(
            "^\\s*DOCVARIABLE\\s+(?:\"([^\"]+)\"|([^\\s\\\\]+))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static bool IsLegacyDocument(Word.Document doc)
        {
            try { return (int)doc.SaveFormat == (int)Word.WdSaveFormat.wdFormatDocument; }
            catch { return false; }
        }

        private List<ReferenceInfo> CollectLegacyReferences(Word.Document doc)
        {
            var result = new List<ReferenceInfo>();
            Word.Fields fields = doc.Fields;
            try
            {
                int count = fields.Count;
                for (int i = 1; i <= count; i++)
                {
                    Word.Field field = null;
                    try
                    {
                        field = (Word.Field)fields[i];
                        string id;
                        if (!TryGetLegacyFieldId(field, out id)) continue;
                        Word.Range code = field.Code;
                        Word.Range display = field.Result;
                        int start = Math.Min(code.Start, display.Start);
                        int end = Math.Max(code.End, display.End);
                        result.Add(new ReferenceInfo
                        {
                            DataId = id,
                            Tag = ReferenceTag.Prefix + id,
                            Field = field,
                            Start = start,
                            End = end
                        });
                    }
                    catch
                    {
                        // A field can be locked or removed between enumeration steps.
                    }
                }
            }
            finally { Release(fields); }
            result.Sort((a, b) => a.Start.CompareTo(b.Start));
            return result;
        }

        private static bool TryGetLegacyFieldId(Word.Field field, out string id)
        {
            id = null;
            try
            {
                if (field == null || (int)field.Type != (int)Word.WdFieldType.wdFieldDocVariable) return false;
                Word.Range code = field.Code;
                string text = code == null ? null : code.Text;
                if (string.IsNullOrEmpty(text)) return false;
                Match match = LegacyDocVariablePattern.Match(text);
                if (!match.Success) return false;
                string variableName = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;
                if (string.IsNullOrEmpty(variableName) ||
                    !variableName.StartsWith(LegacyValueVariablePrefix, StringComparison.OrdinalIgnoreCase))
                    return false;
                string candidate = variableName.Substring(LegacyValueVariablePrefix.Length);
                if (candidate.Length == 0) return false;
                id = candidate;
                return true;
            }
            catch { return false; }
        }

        private static void EnsureLegacyValueVariable(Word.Document doc, DataItem item)
        {
            string name = LegacyValueVariablePrefix + item.Id;
            string value = item.Value ?? "";
            try
            {
                doc.Variables[name].Value = value;
                return;
            }
            catch { }
            try
            {
                doc.Variables.Add(name, value);
            }
            catch (Exception ex)
            {
                throw new ShuttleException("无法在文档中写入引用字段的数据。请确认文档未受保护，然后重试。", ex);
            }
        }

        private void InsertLegacyReference(Word.Document doc, Word.Range insertion, DataItem item)
        {
            EnsureLegacyValueVariable(doc, item);
            Word.Field field;
            try
            {
                field = doc.Fields.Add(insertion, Word.WdFieldType.wdFieldDocVariable,
                    LegacyValueVariablePrefix + item.Id, true);
                field.Update();
            }
            catch (Exception ex)
            {
                throw new ShuttleException("无法在文档中插入引用字段。请确认文档未受保护，然后重试。", ex);
            }
            if (item.GetFixedColor().HasValue)
                ApplyColor(field.Result, item.GetFixedColor().Value);
            try
            {
                int afterPosition = field.Result.End + 1;
                Word.Range after = doc.Range(afterPosition, afterPosition);
                after.Select();
            }
            catch { /* cursor positioning is a convenience */ }
        }

        private bool SetLegacyFieldText(Word.Document doc, Word.Field field, DataItem item)
        {
            Word.Range before = field.Result;
            string current = before == null ? "" : (before.Text ?? "");
            string desired = item.Value ?? "";
            bool changed = !string.Equals(current, desired, StringComparison.Ordinal);
            EnsureLegacyValueVariable(doc, item);
            if (!changed)
            {
                if (item.GetFixedColor().HasValue) ApplyColor(field.Result, item.GetFixedColor().Value);
                return false;
            }

            FontSnapshot snapshot = CaptureFont(before);
            try { field.Update(); }
            catch (Exception ex)
            {
                throw new ShuttleException("更新文档中的引用字段时失败。请确认文档未受保护，然后重试。", ex);
            }
            RestoreFont(field.Result, snapshot);
            if (item.GetFixedColor().HasValue) ApplyColor(field.Result, item.GetFixedColor().Value);
            return true;
        }
    }
}
