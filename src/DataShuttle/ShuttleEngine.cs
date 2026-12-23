using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace DataShuttle
{
    /// <summary>
    /// The document-facing logic. Every value that belongs to Excel is a rich-text
    /// ContentControl tagged with a stable data id. Updates always go through that id,
    /// never through Find &amp; Replace, so a manually typed equal value stays untouched.
    /// </summary>
    public sealed class ShuttleEngine : IDisposable
    {
        public static readonly Color HighlightColor = Color.FromArgb(20, 115, 230);
        private const int MaxHistory = 60;
        private const int WdUndefined = 9999999;

        private readonly Word.Application _app;
        private readonly ExcelReader _excel = new ExcelReader();

        public ShuttleEngine(Word.Application app)
        {
            if (app == null) throw new ArgumentNullException("app");
            _app = app;
        }

        public void Dispose()
        {
            try { _excel.Dispose(); }
            catch { }
        }

        public DocumentState LoadState(Word.Document doc)
        {
            RequireDocument(doc);
            return DocumentStore.Load(doc);
        }

        public void SaveState(Word.Document doc, DocumentState state)
        {
            RequireDocument(doc);
            DocumentStore.Save(doc, state);
        }

        public List<string> GetSheetNames(string path)
        {
            return _excel.GetSheetNames(path);
        }

        public List<ReferenceInfo> CollectReferences(Word.Document doc)
        {
            RequireDocument(doc);
            var result = new List<ReferenceInfo>();
            Word.ContentControls controls = doc.ContentControls;
            try
            {
                int count = controls.Count;
                for (int i = 1; i <= count; i++)
                {
                    Word.ContentControl cc = null;
                    try
                    {
                        cc = (Word.ContentControl)controls[i];
                        string tag = null;
                        try { tag = cc.Tag as string; }
                        catch { }
                        string id;
                        if (!ReferenceTag.TryGetId(tag, out id)) continue;
                        Word.Range range = cc.Range;
                        result.Add(new ReferenceInfo
                        {
                            DataId = id,
                            Tag = tag,
                            Control = cc,
                            Start = range.Start,
                            End = range.End
                        });
                    }
                    catch
                    {
                        // A control can be locked or removed by another operation.
                    }
                }
            }
            finally { Release(controls); }
            result.Sort((a, b) => a.Start.CompareTo(b.Start));
            return result;
        }

        public Dictionary<string, int> GetUsageCounts(Word.Document doc, DocumentState state)
        {
            Dictionary<string, Color> ignoredColors;
            return GetUsageCounts(doc, state, out ignoredColors);
        }

        public Dictionary<string, int> GetUsageCounts(Word.Document doc, DocumentState state,
            out Dictionary<string, Color> referenceColors)
        {
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var item in state.Items) counts[item.Id] = 0;
            referenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
            foreach (var reference in CollectReferences(doc))
            {
                int count;
                counts.TryGetValue(reference.DataId, out count);
                counts[reference.DataId] = count + 1;
                if (!referenceColors.ContainsKey(reference.DataId))
                    referenceColors[reference.DataId] = ReadControlColor(reference.Control);
            }
            return counts;
        }

        public ImportResult UpdateData(Word.Document doc, string workbookPath, string sheetName, DocumentState state = null)
        {
            RequireDocument(doc);
            if (string.IsNullOrWhiteSpace(workbookPath))
                throw new ShuttleException("请先选择Excel工作簿。");
            if (string.IsNullOrWhiteSpace(sheetName))
                throw new ShuttleException("请先选择Excel工作表。");

            if (state == null) state = DocumentStore.Load(doc);
            string stamp = SourceFingerprint.Compute(workbookPath);

            // The snapshot cache is deliberately limited to the currently selected sheet of
            // this document. The document's own Items ARE that cache; no workbook-wide or
            // all-sheet cache is kept. An unchanged saved workbook skips Excel entirely.
            bool cacheHit = state.Items.Count > 0 && state.LastUpdatedAt.HasValue &&
                            !string.IsNullOrEmpty(state.SourceStamp) &&
                            string.Equals(state.SourceStamp, stamp, StringComparison.Ordinal) &&
                            string.Equals(state.WorkbookPath, workbookPath, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(state.SheetName, sheetName, StringComparison.OrdinalIgnoreCase);
            if (cacheHit)
                return RestoreFromCurrentSheetCache(doc, state, workbookPath, sheetName);

            ExcelSnapshot snapshot = _excel.Read(workbookPath, sheetName);
            bool firstImport = state.History.Count == 0 && state.Items.Count == 0;

            state.WorkbookPath = workbookPath;
            state.SheetName = sheetName;
            state.SourceStamp = stamp;

            var now = DateTime.Now;
            var record = new UpdateRecord
            {
                Id = Guid.NewGuid().ToString("N"),
                Time = now,
                WorkbookPath = workbookPath,
                WorkbookName = System.IO.Path.GetFileName(workbookPath),
                SheetName = sheetName,
                IsImport = firstImport
            };

            var byName = new Dictionary<string, DataItem>(StringComparer.Ordinal);
            foreach (var existing in state.Items)
            {
                if (!byName.ContainsKey(existing.Name)) byName[existing.Name] = existing;
            }
            var presentIds = new HashSet<string>(StringComparer.Ordinal);

            foreach (ExcelRow row in snapshot.Rows)
            {
                DataItem item;
                if (!byName.TryGetValue(row.Name, out item))
                {
                    item = new DataItem
                    {
                        Id = Guid.NewGuid().ToString("N"),
                        Name = row.Name,
                        Value = row.Value,
                        Missing = false
                    };
                    state.Items.Add(item);
                    byName[row.Name] = item;
                    presentIds.Add(item.Id);
                    record.Changes.Add(new ChangeRecord
                    {
                        DataId = item.Id,
                        Name = item.Name,
                        Kind = "added",
                        OldValue = "",
                        NewValue = row.Value
                    });
                    continue;
                }

                presentIds.Add(item.Id);
                bool wasMissing = item.Missing;
                string oldValue = item.Value ?? "";
                string newValue = row.Value ?? "";
                item.Missing = false;
                item.Value = newValue;
                if (wasMissing)
                {
                    record.Changes.Add(new ChangeRecord
                    {
                        DataId = item.Id,
                        Name = item.Name,
                        Kind = "restored",
                        OldValue = oldValue,
                        NewValue = newValue
                    });
                }
                else if (!string.Equals(oldValue, newValue, StringComparison.Ordinal))
                {
                    record.Changes.Add(new ChangeRecord
                    {
                        DataId = item.Id,
                        Name = item.Name,
                        Kind = "changed",
                        OldValue = oldValue,
                        NewValue = newValue
                    });
                }
            }

            foreach (DataItem item in state.Items)
            {
                if (presentIds.Contains(item.Id) || item.Missing) continue;
                item.Missing = true;
                record.Changes.Add(new ChangeRecord
                {
                    DataId = item.Id,
                    Name = item.Name,
                    Kind = "deleted",
                    OldValue = item.Value ?? "",
                    NewValue = ""
                });
            }

            int referencesUpdated;
            int unresolvedReferences;
            Dictionary<string, int> usageCounts;
            Dictionary<string, Color> referenceColors;
            ApplyValuesToDocument(doc, state, out referencesUpdated, out unresolvedReferences, out usageCounts, out referenceColors);
            record.ReferencesUpdated = referencesUpdated;
            record.ValuesUpdated = record.Changes.Count;

            state.LastUpdatedAt = now;
            state.History.Insert(0, record);
            if (state.History.Count > MaxHistory)
                state.History.RemoveRange(MaxHistory, state.History.Count - MaxHistory);
            DocumentStore.Save(doc, state);

            var result = new ImportResult
            {
                Record = record,
                State = state,
                RowCount = snapshot.Rows.Count,
                UsedCache = false,
                UsageCounts = usageCounts,
                ReferenceColors = referenceColors
            };
            result.Warnings.AddRange(snapshot.Warnings);
            return result;
        }

        private ImportResult RestoreFromCurrentSheetCache(Word.Document doc, DocumentState state, string workbookPath, string sheetName)
        {
            var now = DateTime.Now;
            var record = new UpdateRecord
            {
                Id = Guid.NewGuid().ToString("N"),
                Time = now,
                WorkbookPath = workbookPath,
                WorkbookName = System.IO.Path.GetFileName(workbookPath),
                SheetName = sheetName,
                IsImport = false
            };

            int referencesUpdated;
            int unresolvedReferences;
            Dictionary<string, int> usageCounts;
            Dictionary<string, Color> referenceColors;
            ApplyValuesToDocument(doc, state, out referencesUpdated, out unresolvedReferences, out usageCounts, out referenceColors);
            record.ReferencesUpdated = referencesUpdated;
            record.ValuesUpdated = 0;

            state.LastUpdatedAt = now;
            state.History.Insert(0, record);
            if (state.History.Count > MaxHistory)
                state.History.RemoveRange(MaxHistory, state.History.Count - MaxHistory);
            DocumentStore.Save(doc, state);

            return new ImportResult
            {
                Record = record,
                State = state,
                RowCount = state.Items.Count,
                UsedCache = true,
                UsageCounts = usageCounts,
                ReferenceColors = referenceColors
            };
        }

        public int ApplyValuesToDocument(Word.Document doc, DocumentState state, out int referencesUpdated, out int unresolvedReferences,
            out Dictionary<string, int> usageCounts, out Dictionary<string, Color> referenceColors)
        {
            int updated = 0;
            int unresolved = 0;
            usageCounts = new Dictionary<string, int>(StringComparer.Ordinal);
            referenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
            foreach (var item in state.Items) usageCounts[item.Id] = 0;

            // One scan gives both the controls to update and the usage counts returned to
            // the pane, avoiding a second full traversal immediately after every update.
            foreach (var reference in CollectReferences(doc))
            {
                int count;
                usageCounts.TryGetValue(reference.DataId, out count);
                usageCounts[reference.DataId] = count + 1;

                bool firstColorForItem = !referenceColors.ContainsKey(reference.DataId);
                DataItem item = state.FindById(reference.DataId);
                if (item == null)
                {
                    unresolved++;
                }
                else if (!item.Missing)
                {
                    if (SetControlText(reference.Control, item.Value ?? "", item.GetFixedColor())) updated++;
                }
                // Read the actual colour from the first reference after it has been
                // updated, so the card's colour button reflects Word's real formatting.
                if (firstColorForItem)
                    referenceColors[reference.DataId] = ReadControlColor(reference.Control);
            }
            referencesUpdated = updated;
            unresolvedReferences = unresolved;
            return updated;
        }

        private static Color ReadControlColor(Word.ContentControl control)
        {
            try
            {
                int ole = Convert.ToInt32(control.Range.Font.Color);
                // wdColorAutomatic is negative; treat it as Word's default black.
                if (ole < 0) return Color.Black;
                Color translated = ColorTranslator.FromOle(ole);
                return Color.FromArgb(255, translated.R, translated.G, translated.B);
            }
            catch { return Color.Black; }
        }

        /// <summary>Inserts a reference at the current caret. Returns the data id inserted.</summary>
        public string InsertAtSelection(Word.Document doc, string dataId)
        {
            RequireDocument(doc);
            var state = DocumentStore.Load(doc);
            DataItem item = state.FindById(dataId);
            if (item == null) throw new ShuttleException("这项数据已不在当前文档的数据列表中，请先更新数据。");

            Word.Window window = _app.ActiveWindow;
            if (window == null) throw new ShuttleException("请先激活一个Word文档。");
            Word.Selection selection = window.Selection;
            if (selection.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new ShuttleException("目前只能在正文和表格中插入引用。请把光标移到正文或表格单元格中。");

            Word.Range selectionRange = selection.Range;
            bool collapsed = selectionRange.Start == selectionRange.End;
            var references = CollectReferences(doc);
            foreach (var reference in references)
            {
                bool overlaps = collapsed
                    ? (selectionRange.Start > reference.Start && selectionRange.Start < reference.End)
                    : (selectionRange.Start < reference.End && selectionRange.End > reference.Start);
                if (overlaps)
                    throw new ShuttleException("光标或选区位于已有引用中。请先把光标移到普通文本位置，或选中普通文本后再插入。");
            }
            Word.Range insertion = selectionRange.Duplicate;
            if (!collapsed)
            {
                insertion.Delete();
                insertion = selection.Range.Duplicate;
            }
            insertion.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            Word.ContentControl control = insertion.ContentControls.Add(Word.WdContentControlType.wdContentControlRichText);
            control.Tag = item.Tag;
            control.Title = "数据穿梭：" + item.Name;
            control.Range.Text = item.Value ?? "";
            if (item.GetFixedColor().HasValue)
                ApplyColor(control.Range, item.GetFixedColor().Value);

            // Word's ContentControl.Range.End includes the control's closing marker.
            // A point one character further is outside the control, where the caret
            // can continue typing ordinary text without being trapped inside the field.
            try
            {
                int afterPosition = control.Range.End + 1;
                Word.Range after = doc.Range(afterPosition, afterPosition);
                after.Select();
            }
            catch { /* selection position is a convenience; insertion already succeeded */ }
            return item.Id;
        }

        public LocateResult LocateNext(Word.Document doc, string dataId, int previousOrdinal)
        {
            RequireDocument(doc);
            var matches = CollectReferences(doc).Where(r => r.DataId == dataId).OrderBy(r => r.Start).ToList();
            if (matches.Count == 0)
            {
                return new LocateResult { Found = false, Message = "这项数据还没有在文档中使用。可以把光标放到需要的位置，再双击数据卡片中的数值插入。" };
            }
            int next = previousOrdinal + 1;
            if (next < 1 || next > matches.Count) next = 1;
            Word.Range range = matches[next - 1].Control.Range;
            range.Select();
            try
            {
                if (_app.ActiveWindow != null)
                    _app.ActiveWindow.ScrollIntoView(range, true);
            }
            catch { }
            return new LocateResult { Found = true, Ordinal = next, Total = matches.Count };
        }

        public int Highlight(Word.Document doc)
        {
            RequireDocument(doc);
            var state = DocumentStore.Load(doc);
            int count = 0;
            foreach (var reference in CollectReferences(doc))
            {
                DataItem item = state.FindById(reference.DataId);
                if (item == null || item.HasFixedColor) continue;
                ApplyColor(reference.Control.Range, HighlightColor);
                count++;
            }
            return count;
        }

        public int MakeBlack(Word.Document doc)
        {
            RequireDocument(doc);
            var state = DocumentStore.Load(doc);
            int count = 0;
            foreach (var reference in CollectReferences(doc))
            {
                DataItem item = state.FindById(reference.DataId);
                if (item == null || item.HasFixedColor) continue;
                ApplyColor(reference.Control.Range, Color.Black);
                count++;
            }
            return count;
        }

        /// <summary>Sets or clears a per-data fixed colour. Clearing returns the refs to black.</summary>
        public int SetFixedColor(Word.Document doc, string dataId, Color? color)
        {
            RequireDocument(doc);
            var state = DocumentStore.Load(doc);
            DataItem item = state.FindById(dataId);
            if (item == null) throw new ShuttleException("找不到这项数据，请先更新数据。");
            item.FixedColorArgb = color.HasValue ? (int?)color.Value.ToArgb() : null;
            DocumentStore.Save(doc, state);
            int count = 0;
            Color actual = color ?? Color.Black;
            foreach (var reference in CollectReferences(doc))
            {
                if (reference.DataId != dataId) continue;
                ApplyColor(reference.Control.Range, actual);
                count++;
            }
            return count;
        }

        private static bool SetControlText(Word.ContentControl control, string newValue, Color? forcedColor)
        {
            Word.Range range = control.Range;
            string current = range.Text ?? "";
            bool changed = !string.Equals(current, newValue, StringComparison.Ordinal);
            if (!changed)
            {
                if (forcedColor.HasValue) ApplyColor(range, forcedColor.Value);
                return false;
            }

            FontSnapshot snapshot = CaptureFont(range);
            try { range.Text = newValue; }
            catch (Exception ex)
            {
                throw new ShuttleException("更新文档中的一项引用时失败。请确认文档没有处于保护状态，然后重试。", ex);
            }
            RestoreFont(control.Range, snapshot);
            if (forcedColor.HasValue) ApplyColor(control.Range, forcedColor.Value);
            return true;
        }

        private struct FontSnapshot
        {
            public bool Valid;
            public int Bold, Italic;
            public string Name;
            public float Size;
            public int Underline, Color, Highlight;
        }

        private static FontSnapshot CaptureFont(Word.Range range)
        {
            var snapshot = new FontSnapshot();
            try
            {
                Word.Font font = range.Font;
                snapshot.Bold = font.Bold;
                snapshot.Italic = font.Italic;
                snapshot.Name = font.Name;
                snapshot.Size = font.Size;
                snapshot.Underline = (int)font.Underline;
                snapshot.Color = (int)font.Color;
                snapshot.Highlight = (int)range.HighlightColorIndex;
                snapshot.Valid = true;
            }
            catch { snapshot.Valid = false; }
            return snapshot;
        }

        private static void RestoreFont(Word.Range range, FontSnapshot snapshot)
        {
            if (!snapshot.Valid) return;
            try
            {
                Word.Font font = range.Font;
                if (snapshot.Bold != WdUndefined) font.Bold = snapshot.Bold;
                if (snapshot.Italic != WdUndefined) font.Italic = snapshot.Italic;
                if (!string.IsNullOrEmpty(snapshot.Name)) font.Name = snapshot.Name;
                if (snapshot.Size > 0 && snapshot.Size != WdUndefined) font.Size = snapshot.Size;
                if (snapshot.Underline != WdUndefined) font.Underline = (Word.WdUnderline)snapshot.Underline;
                if (snapshot.Color != WdUndefined) font.Color = (Word.WdColor)snapshot.Color;
                if (snapshot.Highlight != WdUndefined) range.HighlightColorIndex = (Word.WdColorIndex)snapshot.Highlight;
            }
            catch { }
        }

        private static void ApplyColor(Word.Range range, Color color)
        {
            try { range.Font.Color = (Word.WdColor)ColorTranslator.ToOle(color); }
            catch (Exception ex)
            {
                throw new ShuttleException("无法修改引用的字体颜色。请确认文档没有处于保护状态。", ex);
            }
        }

        private static void RequireDocument(Word.Document doc)
        {
            if (doc == null) throw new ShuttleException("请先打开一个Word文档。");
        }

        private static void Release(object value)
        {
            if (value == null) return;
            try
            {
                if (System.Runtime.InteropServices.Marshal.IsComObject(value))
                    System.Runtime.InteropServices.Marshal.FinalReleaseComObject(value);
            }
            catch { }
        }
    }
}
