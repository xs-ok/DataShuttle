using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using DataShuttle.UI;
using Extensibility;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace DataShuttle
{
    [ComVisible(true)]
    [Guid(AddInClassId)]
    [ProgId("DataShuttle.AddIn")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class AddIn : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        public const string AddInClassId = "C9F4E3B2-6A1D-4A87-9B2C-8E6F5D4A3C21";
        public const string ProgId = "DataShuttle.AddIn";
        public const string TaskPaneProgId = "DataShuttle.PaneHost";
        private const int DefaultPaneLogicalWidth = 320;

        internal static AddIn Current;

        private Word.Application _app;
        private Word.ApplicationEvents4_Event _events;
        private Office.ICTPFactory _ctpFactory;
        private Office.IRibbonUI _ribbon;
        private Office.CustomTaskPane _pane;
        private int _paneWindowHandle = 0;
        private ShuttlePaneView _view;
        private ShuttleEngine _engine;

        private string _sheetCachePath;
        private DateTime _sheetCacheTimeUtc;
        private List<string> _sheetCache = new List<string>();

        internal Word.Application WordApplication { get { return _app; } }
        internal ShuttleEngine Engine { get { return _engine; } }
        internal ShuttlePaneView View { get { return _view; } }

        // ---------------------------------------------------------------------
        // IDTExtensibility2
        // ---------------------------------------------------------------------

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                _app = Application as Word.Application;
                if (_app == null)
                {
                    Diagnostics.Error("OnConnection: Application is not Word", null);
                    return;
                }
                Current = this;
                _engine = new ShuttleEngine(_app);
                HookApplicationEvents();
                Diagnostics.Info("Connected to Word " + _app.Version + "; mode=" + ConnectMode);
            }
            catch (Exception ex)
            {
                Diagnostics.Error("OnConnection failed", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Diagnostics.Info("Disconnecting; mode=" + RemoveMode);
            try
            {
                if (_events != null)
                {
                    _events.WindowActivate -= OnWindowActivate;
                    _events.DocumentOpen -= OnDocumentOpened;
                    _events.NewDocument -= OnDocumentOpened;
                    _events = null;
                }
            }
            catch (Exception ex) { Diagnostics.Error("Detach events", ex); }
            try
            {
                if (_pane != null)
                {
                    _pane.Visible = false;
                    _pane.Delete();
                }
            }
            catch (Exception ex) { Diagnostics.Error("Remove task pane", ex); }
            _pane = null;
            _view = null;
            _ctpFactory = null;
            _ribbon = null;
            try { if (_engine != null) _engine.Dispose(); }
            catch (Exception ex) { Diagnostics.Error("Dispose engine", ex); }
            _engine = null;
            _app = null;
            if (ReferenceEquals(Current, this)) Current = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom)
        {
            try { if (_ribbon != null) _ribbon.Invalidate(); } catch { }
        }
        public void OnBeginShutdown(ref Array custom) { }

        // ---------------------------------------------------------------------
        // Office.IRibbonExtensibility / ICustomTaskPaneConsumer
        // ---------------------------------------------------------------------

        public string GetCustomUI(string ribbonID)
        {
            Diagnostics.Info("GetCustomUI requested for " + ribbonID);
            return RibbonXml.CustomUI;
        }

        public void CTPFactoryAvailable(Office.ICTPFactory CTPFactoryInst)
        {
            _ctpFactory = CTPFactoryInst;
        }

        public void OnRibbonLoad(Office.IRibbonUI ribbon)
        {
            _ribbon = ribbon;
            Diagnostics.Info("Ribbon loaded");
        }

        public object GetRibbonImage(Office.IRibbonControl control)
        {
            try
            {
                if (control == null) return null;
                float scale = 1f;
                try
                {
                    if (_app != null)
                    {
                        int hwnd = _app.ActiveWindow.Hwnd;
                        scale = Theme.GetDpi(new IntPtr(hwnd)) / 96f;
                    }
                }
                catch { }
                Bitmap bitmap = RibbonIcons.Get(control.Id, scale);
                return bitmap == null ? null : PictureConverter.ToPictureDisp(bitmap);
            }
            catch (Exception ex)
            {
                Diagnostics.Error("GetRibbonImage:" + control.Id, ex);
                return null;
            }
        }

        public void OnRibbonAction(Office.IRibbonControl control)
        {
            if (control == null) return;
            try
            {
                switch (control.Id)
                {
                    case "DS_ChooseExcel":
                        ChooseWorkbookFromDialog();
                        break;
                    case "DS_Sheet":
                        CycleSheetFromRibbon();
                        break;
                    case "DS_Update":
                        RunUpdate();
                        break;
                    case "DS_ShowData":
                        ShowPane("data");
                        break;
                    case "DS_ShowHistory":
                        ShowPane("history");
                        break;
                    case "DS_Highlight":
                        HighlightFromRibbon();
                        break;
                    case "DS_Black":
                        BlackFromRibbon();
                        break;
                    case "DS_TableStyleApply":
                        ResetTableStylesFromRibbon();
                        break;
                    case "DS_TableStyleConfig":
                        ShowTableStyleConfigDialog();
                        break;
                    case "DS_Help":
                        ShowHelp();
                        break;
                }
            }
            catch (Exception ex)
            {
                HandleUiException("OnRibbonAction:" + control.Id, ex);
            }
        }

        private void CycleSheetFromRibbon()
        {
            var doc = RequireActiveDocument();
            var state = _engine.LoadState(doc);
            if (!state.HasSource) throw new ShuttleException("请先点击“选择Excel”，选择包含数据的工作簿。");
            var names = GetSheetNamesCached(ResolveWorkbookPath(doc, state.WorkbookPath));
            if (names.Count == 0) throw new ShuttleException("这个Excel工作簿中没有可用的工作表。");
            int index = names.FindIndex(n => string.Equals(n, state.SheetName, StringComparison.OrdinalIgnoreCase));
            index = (index + 1) % names.Count;
            string next = names[index];
            bool changed = !string.Equals(next, state.SheetName, StringComparison.Ordinal);
            if (changed)
            {
                state.SheetName = next;
                _engine.SaveState(doc, state);
            }
            string message = changed
                ? "已切换到工作表“" + next + "”。点击“更新数据”导入或刷新文档。"
                : "当前工作簿只有一张工作表：“" + next + "”。";
            SetWordStatus("数据穿梭：" + message);
            SafeRefreshPane();
            if (_view != null) _view.SetStatus(message, false);
            InvalidateRibbon();
        }

        // ---------------------------------------------------------------------
        // Ribbon / pane operations
        // ---------------------------------------------------------------------

        internal Word.Document ActiveDocOrNull()
        {
            try
            {
                if (_app == null) return null;
                return _app.ActiveDocument;
            }
            catch { return null; }
        }

        internal Word.Document RequireActiveDocument()
        {
            var doc = ActiveDocOrNull();
            if (doc == null) throw new ShuttleException("请先打开一个Word文档。");
            return doc;
        }

        internal DocumentState LoadStateOrEmpty()
        {
            var doc = ActiveDocOrNull();
            if (doc == null) return new DocumentState();
            try { return _engine.LoadState(doc); }
            catch (Exception ex)
            {
                Diagnostics.Error("LoadStateOrEmpty", ex);
                return new DocumentState();
            }
        }

        internal void ChooseWorkbookFromDialog()
        {
            var doc = RequireActiveDocument();
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "选择Excel工作簿";
                dialog.Filter = "Excel工作簿 (*.xlsx;*.xlsm;*.xlsb;*.xls)|*.xlsx;*.xlsm;*.xlsb;*.xls|所有文件 (*.*)|*.*";
                dialog.CheckFileExists = true;
                dialog.Multiselect = false;
                dialog.RestoreDirectory = true;
                try
                {
                    var state = _engine.LoadState(doc);
                    if (state.HasSource)
                    {
                        string directory = Path.GetDirectoryName(state.WorkbookPath);
                        if (!string.IsNullOrEmpty(directory) && Directory.Exists(directory)) dialog.InitialDirectory = directory;
                    }
                }
                catch { }
                if (dialog.ShowDialog() != DialogResult.OK) return;
                SelectWorkbook(dialog.FileName, true);
            }
        }

        internal void SelectWorkbook(string path, bool openPane)
        {
            var doc = RequireActiveDocument();
            if (!ExcelReader.IsSupportedFile(path)) throw new ShuttleException("请选择Excel工作簿（.xlsx、.xlsm、.xlsb或.xls）。");
            if (!File.Exists(path)) throw new ShuttleException("找不到所选工作簿，请重新选择。");
            Cursor previousCursor = Cursor.Current;
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                var names = _engine.GetSheetNames(path);
                if (names.Count == 0) throw new ShuttleException("这个Excel工作簿中没有工作表。");
                var state = _engine.LoadState(doc);
                state.WorkbookPath = path;
                state.SheetName = names[0];
                _engine.SaveState(doc, state);
                CacheSheetNames(path, names);
                InvalidateRibbon();
                if (openPane)
                {
                    EnsurePane();
                    if (_view != null)
                    {
                        _view.ShowTab("data");
                        _view.RefreshFromDocument();
                        _view.SetStatus("已选择“" + state.WorkbookName + "”，默认使用第一张工作表“" + state.SheetName + "”。可切换工作表，然后点击“更新数据”。", false);
                    }
                }
                else
                {
                    SafeRefreshPane();
                }
            }
            finally
            {
                Cursor.Current = previousCursor;
            }
        }

        internal void ChangeSheetFromPane(string sheetName)
        {
            var doc = RequireActiveDocument();
            var state = _engine.LoadState(doc);
            if (!string.Equals(state.SheetName, sheetName, StringComparison.Ordinal))
            {
                state.SheetName = sheetName;
                _engine.SaveState(doc, state);
                InvalidateRibbon();
                SetWordStatus("数据穿梭：已选择工作表“" + sheetName + "”。点击“更新数据”导入或刷新。");
            }
        }

        internal ImportResult RunUpdate()
        {
            var doc = RequireActiveDocument();
            var state = _engine.LoadState(doc);
            if (!state.HasSource) throw new ShuttleException("请先点击“选择Excel”，选择数据所在的工作簿。");
            string workbookPath = ResolveWorkbookPath(doc, state.WorkbookPath);
            if (!File.Exists(workbookPath)) throw new ShuttleException("找不到上次选择的Excel工作簿：\n" + state.WorkbookPath + "\n请重新选择工作簿。");
            if (string.IsNullOrWhiteSpace(state.SheetName)) throw new ShuttleException("请先在数据窗格的“工作表”选择器中选定工作表，或点击“切换Sheet”。");

            Cursor previousCursor = Cursor.Current;
            bool previousScreenUpdating = true;
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                try { previousScreenUpdating = _app.ScreenUpdating; _app.ScreenUpdating = false; } catch { }
                SetWordStatus("数据穿梭：正在更新数据…");
                ImportResult result = _engine.UpdateData(doc, workbookPath, state.SheetName, state);
                try { _app.ScreenUpdating = previousScreenUpdating; } catch { }
                // Reuse the state and usage counts already produced by the update, instead
                // of reopening the document state and scanning all content controls again.
                ShowPaneWithSnapshot("history", result.State, result.UsageCounts, result.ReferenceColors);
                string message;
                if (result.Record.IsImport)
                {
                    message = "首次导入完成：共 " + result.RowCount + " 项数据。";
                }
                else if (result.Record.Changes.Count == 0)
                {
                    if (result.Record.ReferencesUpdated > 0)
                        message = "更新完成：数据没有变化，恢复了 " + result.Record.ReferencesUpdated + " 处引用。";
                    else if (result.UsedCache)
                        message = "更新完成：Excel文件未变化，文档引用均为最新。";
                    else
                        message = "更新完成：数据没有变化。";
                }
                else
                {
                    message = "更新完成：有 " + result.Record.Changes.Count + " 项变化，更新了 " + result.Record.ReferencesUpdated + " 处引用。";
                }
                SetWordStatus("数据穿梭：" + message);
                if (_view != null) _view.SetStatus(message, false);
                if (result.Warnings.Count > 0)
                {
                    string warningText = "数据已更新，但有 " + result.Warnings.Count + " 行被跳过：\n\n";
                    int shown = Math.Min(8, result.Warnings.Count);
                    for (int i = 0; i < shown; i++) warningText += "· " + result.Warnings[i] + "\n";
                    if (result.Warnings.Count > shown) warningText += "……还有 " + (result.Warnings.Count - shown) + " 条提示，详见更新日志。\n";
                    Diagnostics.Info(warningText);
                    MessageBox.Show(warningText, "数据穿梭", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return result;
            }
            finally
            {
                try { _app.ScreenUpdating = previousScreenUpdating; } catch { }
                Cursor.Current = previousCursor;
            }
        }

        internal LocateResult LocateNext(string dataId, int previousOrdinal)
        {
            var doc = RequireActiveDocument();
            return _engine.LocateNext(doc, dataId, previousOrdinal);
        }

        internal int InsertDataFromPane(string dataId)
        {
            var doc = RequireActiveDocument();
            var state = _engine.LoadState(doc);
            var item = state.FindById(dataId);
            if (item == null) throw new ShuttleException("这项数据已不在当前文档的数据列表中，请先更新数据。");
            _engine.InsertAtSelection(doc, dataId);
            SafeRefreshPane();
            SetWordStatus("数据穿梭：已插入“" + item.Name + "”。保存文档后会保留引用。");
            if (_view != null)
            {
                _view.SetStatus("已插入“" + item.Name + "”。需要再次插入时，把光标移到下一处，再双击数据卡片中的数值。", false);
            }
            return 1;
        }

        internal int SetFixedColor(string dataId, Color? color)
        {
            var doc = RequireActiveDocument();
            int count = _engine.SetFixedColor(doc, dataId, color);
            SafeRefreshPane();
            return count;
        }

        internal void HighlightFromPane()
        {
            HighlightFromButton();
        }

        internal void BlackFromPane()
        {
            BlackFromButton();
        }

        private void HighlightFromRibbon()
        {
            HighlightFromButton();
        }

        private void BlackFromRibbon()
        {
            BlackFromButton();
        }

        private void HighlightFromButton()
        {
            var doc = RequireActiveDocument();
            int count = _engine.Highlight(doc);
            SafeRefreshPane();
            string message = count == 0
                ? "文档中还没有可突出显示的引用。请先从数据窗格插入引用。"
                : "已突出显示 " + count + " 处引用。手动填写的内容不受影响；设置了固定颜色的数据保持自己的颜色。";
            SetWordStatus("数据穿梭：" + message);
            if (_view != null) _view.SetStatus(message, false);
        }

        private void BlackFromButton()
        {
            var doc = RequireActiveDocument();
            int count = _engine.MakeBlack(doc);
            SafeRefreshPane();
            string message = count == 0
                ? "文档中还没有可恢复为黑色的引用。"
                : "已将 " + count + " 处引用恢复为黑色，与Excel的关联仍然保留。固定颜色的数据不受影响。";
            SetWordStatus("数据穿梭：" + message);
            if (_view != null) _view.SetStatus(message, false);
        }

        private void ResetTableStylesFromRibbon()
        {
            var doc = RequireActiveDocument();
            var selection = _app.Selection;
            var tables = CollectSelectedTables(doc, selection);
            if (tables.Count == 0)
            {
                string empty = "请先选中一个或多个表格，或将光标放在表格中，再点击“样式重置”。";
                SetWordStatus("数据穿梭：" + empty);
                if (_view != null) _view.SetStatus(empty, false);
                return;
            }
            TableStyleConfig styleConfig = TableStyleConfigStore.Load();
            foreach (Word.Table table in tables)
            {
                ResetTableParagraphFormat(table.Range.ParagraphFormat);
                ApplyTableStyleConfig(table, styleConfig);
            }
            // Also reset through the selection range. Some WPS builds ignore
            // format writes on Table.Range while the whole table is selected
            // via its top-left move handle; the selection path still works.
            try
            {
                var selected = selection.Range;
                bool insideTable = false;
                foreach (Word.Table table in tables)
                {
                    Word.Range range = table.Range;
                    if (range.Start <= selected.Start && range.End >= selected.End)
                    {
                        insideTable = true;
                        break;
                    }
                }
                if (insideTable) ResetTableParagraphFormat(selection.ParagraphFormat);
            }
            catch { }
            SafeRefreshPane();
            string message = "已调整 " + tables.Count + " 个表格的样式：左右缩进0、特殊格式无、段前段后间距0、单倍行距，并取消“对齐到网格”和“自动调整右缩进”";
            message += TableStyleConfigStore.HasAny(styleConfig) ? "，并应用了样式配置。" : "。";
            SetWordStatus("数据穿梭：" + message);
            if (_view != null) _view.SetStatus(message, false);
        }

        private void ShowTableStyleConfigDialog()
        {
            try
            {
                Word.Window window = _app.ActiveWindow;
                if (window != null)
                {
                    float scale = Theme.GetDpi(new IntPtr(window.Hwnd)) / 96f;
                    if (scale >= 0.75f) Theme.Scale = scale;
                }
            }
            catch { }
            TableStyleConfig current = TableStyleConfigStore.Load();
            using (var dialog = new TableStyleConfigDialog(current))
            {
                if (dialog.ShowDialog() == DialogResult.OK && dialog.Result != null)
                {
                    TableStyleConfigStore.Save(dialog.Result);
                    SetWordStatus("数据穿梭：表格样式配置已保存。");
                }
            }
        }

        private static void ApplyTableStyleConfig(Word.Table table, TableStyleConfig config)
        {
            if (config == null) return;
            if (config.rowHeightCm.HasValue)
            {
                try
                {
                    table.Rows.Height = (float)(config.rowHeightCm.Value * 28.3464566929);
                    table.Rows.HeightRule = Word.WdRowHeightRule.wdRowHeightAtLeast;
                }
                catch { }
            }
            if (!string.IsNullOrWhiteSpace(config.cellAlignment))
            {
                try { ApplyCellAlignment(table, config.cellAlignment); } catch { }
            }
            if (TableStyleConfigStore.HasFont(config.headerFont))
            {
                try { ApplyFontConfig(table.Rows[1].Range.Font, config.headerFont); } catch { }
            }
            if (TableStyleConfigStore.HasFont(config.bodyFont))
            {
                try
                {
                    for (int i = 2; i <= table.Rows.Count; i++)
                        ApplyFontConfig(table.Rows[i].Range.Font, config.bodyFont);
                }
                catch { }
            }
            if (config.repeatHeader.HasValue)
            {
                try { table.Rows[1].HeadingFormat = config.repeatHeader.Value ? -1 : 0; } catch { }
            }
            if (config.threeLineTable.HasValue)
            {
                try { ApplyTableBorderStyle(table, config.threeLineTable.Value); } catch { }
            }
        }

        private static void ApplyCellAlignment(Word.Table table, string code)
        {
            string[] parts = code.Split('-');
            if (parts.Length != 2) return;
            Word.WdParagraphAlignment horizontal = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            if (parts[0] == "center") horizontal = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            else if (parts[0] == "right") horizontal = Word.WdParagraphAlignment.wdAlignParagraphRight;
            Word.WdCellVerticalAlignment vertical = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            if (parts[1] == "center") vertical = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            else if (parts[1] == "bottom") vertical = Word.WdCellVerticalAlignment.wdCellAlignVerticalBottom;
            foreach (Word.Cell cell in table.Range.Cells)
            {
                try { cell.Range.ParagraphFormat.Alignment = horizontal; } catch { }
                try { cell.VerticalAlignment = vertical; } catch { }
            }
        }

        private static void ApplyTableBorderStyle(Word.Table table, bool threeLine)
        {
            if (!threeLine)
            {
                table.Borders.Enable = -1;
                return;
            }
            table.Borders.Enable = 0;
            int rowCount = table.Rows.Count;
            foreach (Word.Cell cell in table.Rows[1].Cells)
                SetCellBorder(cell, Word.WdBorderType.wdBorderTop, true);
            foreach (Word.Cell cell in table.Rows[1].Cells)
                SetCellBorder(cell, Word.WdBorderType.wdBorderBottom, false);
            if (rowCount > 1)
            {
                foreach (Word.Cell cell in table.Rows[rowCount].Cells)
                    SetCellBorder(cell, Word.WdBorderType.wdBorderBottom, true);
            }
        }

        private static void SetCellBorder(Word.Cell cell, Word.WdBorderType type, bool thick)
        {
            Word.Border border = cell.Borders[type];
            border.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
            border.LineWidth = thick ? Word.WdLineWidth.wdLineWidth150pt : Word.WdLineWidth.wdLineWidth075pt;
            border.Visible = true;
        }

        private static void ApplyFontConfig(Word.Font font, TableStyleFontConfig config)
        {
            if (!string.IsNullOrWhiteSpace(config.chinese))
            {
                font.NameFarEast = config.chinese;
            }
            if (!string.IsNullOrWhiteSpace(config.western))
            {
                font.NameAscii = config.western;
                try { font.NameOther = config.western; } catch { }
            }
            if (config.sizePt.HasValue) font.Size = (float)config.sizePt.Value;
            if (config.bold.HasValue) font.Bold = config.bold.Value ? 1 : 0;
        }

        private static List<Word.Table> CollectSelectedTables(Word.Document doc, Word.Selection selection)
        {
            var result = new List<Word.Table>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            Action<Word.Table> add = delegate(Word.Table table)
            {
                if (table == null) return;
                int start = table.Range.Start;
                int end = table.Range.End;
                string key = start + ":" + end;
                if (seen.Add(key)) result.Add(table);
            };
            try { foreach (Word.Table table in selection.Tables) add(table); } catch { }
            if (result.Count == 0)
            {
                try { foreach (Word.Table table in selection.Range.Tables) add(table); } catch { }
            }
            if (result.Count == 0)
            {
                try
                {
                    if (selection.Paragraphs.Count > 0)
                        foreach (Word.Table table in selection.Paragraphs[1].Range.Tables) add(table);
                }
                catch { }
            }
            if (result.Count == 0)
            {
                try
                {
                    Word.Range selected = selection.Range;
                    foreach (Word.Table table in doc.Tables)
                    {
                        Word.Range range = table.Range;
                        if (range.Start <= selected.End && range.End >= selected.Start) add(table);
                    }
                }
                catch { }
            }
            return result;
        }

        private static void ResetTableParagraphFormat(Word.ParagraphFormat format)
        {
            format.LeftIndent = 0f;
            format.RightIndent = 0f;
            format.CharacterUnitLeftIndent = 0f;
            format.CharacterUnitRightIndent = 0f;
            format.FirstLineIndent = 0f;
            format.CharacterUnitFirstLineIndent = 0f;
            format.SpaceBefore = 0f;
            format.SpaceAfter = 0f;
            format.SpaceBeforeAuto = 0;
            format.SpaceAfterAuto = 0;
            format.LineUnitBefore = 0f;
            format.LineUnitAfter = 0f;
            format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
            format.AutoAdjustRightIndent = 0;
            format.DisableLineHeightGrid = 0;
        }

        private void ShowHelp()
        {
            string text =
                "数据穿梭 · 快速使用说明\n\n" +
                "1. 在Excel中准备数据：新建一个工作表，A列填写数据名称，B列填写数值或公式。从第1行开始，不要添加表头；名称不能包含空格且不能重复。\n\n" +
                "2. 在Word中点击“选择Excel”，选择工作簿；可在右侧数据窗格的“工作表”列表中选择工作表，或点击功能区的“切换Sheet”。点击“更新数据”读取已保存的Excel数据。\n\n" +
                "3. 把光标放在需要填写的位置，在右侧数据窗格中双击数据卡片的数值，即可插入引用。双击数据名称可在各个使用位置之间定位。\n\n" +
                "4. 在Excel中修改并保存工作簿，回到Word点击“更新数据”。所有通过插件插入的引用会一起更新，手填的数字不会被改动。\n\n" +
                "5. 数据卡片右侧是字体颜色按钮：单击可应用当前颜色并固定，双击可打开色盘选择颜色；也可右键设置或清除固定颜色。“突出显示”把所有非固定引用的颜色变为蓝色；“一键黑色”恢复为黑色，都不会解除关联。\n\n" +
                "6. 选中一个或多个表格（或将光标放在表格中），点击功能区的“样式调整”，会把表格内段落设为左右缩进0、特殊格式无、段前段后间距0、单倍行距，并取消“对齐到网格”和“自动调整右缩进”。点击按钮右侧下拉箭头中的“样式配置”，还可设置表格高度、单元格内文字的9种对齐方式、标题/正文的中文字体/西文字体/字号/加粗、重复标题行和三线格，未配置的项目保持原样。\n\n" +
                "提示：只有通过本插件插入的引用才会联动更新；引用数据保存在当前Word文档中，可保存为 .docx、.docm 或旧版 .doc。";
            MessageBox.Show(text, "数据穿梭 · 使用说明", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // ---------------------------------------------------------------------
        // Task pane lifecycle
        // ---------------------------------------------------------------------

        internal void AttachPaneView(ShuttlePaneView view)
        {
            _view = view;
        }

        internal void ShowPane(string tab)
        {
            EnsurePane();
            if (_view == null) throw new ShuttleException("任务窗格尚未就绪，请稍后重试。");
            _view.RefreshFromDocument();
            _view.ShowTab(tab);
        }

        private void ShowPaneWithSnapshot(string tab, DocumentState state, Dictionary<string, int> usageCounts,
            Dictionary<string, Color> referenceColors)
        {
            EnsurePane();
            if (_view == null) throw new ShuttleException("任务窗格尚未就绪，请稍后重试。");
            _view.ApplySnapshot(state, usageCounts, referenceColors);
            _view.ShowTab(tab);
        }

        private void EnsurePane()
        {
            if (_app == null) throw new ShuttleException("插件尚未连接到Word，请重启Word后重试。");
            Word.Window window;
            try { window = _app.ActiveWindow; }
            catch { window = null; }
            if (window == null) throw new ShuttleException("请先打开一个Word文档窗口。");

            try
            {
                if (_pane != null && _paneWindowHandle != window.Hwnd)
                {
                    try { _pane.Visible = false; _pane.Delete(); } catch { }
                    _pane = null;
                    _view = null;
                    _paneWindowHandle = 0;
                }
                if (_pane == null)
                {
                    if (_ctpFactory == null) throw new ShuttleException("Word的任务窗格服务尚未就绪，请重启Word后重试。");
                    // Passing Type.Missing lets Word use its ActiveWindow as the host.
                    // Passing the raw HWND integer is rejected by CreateCTP as an invalid parent.
                    _pane = _ctpFactory.CreateCTP(TaskPaneProgId, "数据穿梭", Type.Missing);
                    _paneWindowHandle = window.Hwnd;
                    try { _pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight; } catch { }
                    try
                    {
                        // Office's CTP width is in pixels in this host. Scale the design
                        // width for high-DPI displays such as 4K at 200%. 320 logical px
                        // keeps the source header/update label fully visible while making
                        // the pane noticeably narrower than the original 366 px default.
                        int dpi = Theme.GetDpi(new IntPtr(window.Hwnd));
                        Diagnostics.Info("CreateCTP: view=" + (_view != null) + ", dpi=" + dpi +
                                         ", window.Hwnd=" + window.Hwnd);
                        _pane.Width = (int)Math.Round(DefaultPaneLogicalWidth * dpi / 96.0);
                        Diagnostics.Info("CTP.Width set to " + _pane.Width);
                    }
                    catch (Exception ex) { Diagnostics.Error("Set pane width", ex); }
                }
                _pane.Visible = true;
            }
            catch (ShuttleException) { throw; }
            catch (Exception ex)
            {
                Diagnostics.Error("EnsurePane", ex);
                throw new ShuttleException("无法打开“数据穿梭”任务窗格。请重启Word后重试；如果问题仍然存在，请查看日志：" + Diagnostics.LogDirectory, ex);
            }
        }

        private void SafeRefreshPane()
        {
            if (_view != null)
            {
                try { _view.RefreshFromDocument(); }
                catch (Exception ex) { Diagnostics.Error("Refresh pane", ex); }
            }
            InvalidateRibbon();
        }

        internal void InvalidateRibbon()
        {
            try { if (_ribbon != null) _ribbon.Invalidate(); } catch { }
        }

        // ---------------------------------------------------------------------
        // Sheet name cache and Word events
        // ---------------------------------------------------------------------

        private void HookApplicationEvents()
        {
            try
            {
                _events = _app as Word.ApplicationEvents4_Event;
                if (_events == null) return;
                _events.WindowActivate += OnWindowActivate;
                _events.DocumentOpen += OnDocumentOpened;
                _events.NewDocument += OnDocumentOpened;
            }
            catch (Exception ex) { Diagnostics.Error("HookApplicationEvents", ex); }
        }

        private void OnWindowActivate(Word.Document doc, Word.Window window)
        {
            try
            {
                if (_view != null) _view.RefreshFromDocument();
                InvalidateRibbon();
            }
            catch (Exception ex) { Diagnostics.Error("OnWindowActivate", ex); }
        }

        private void OnDocumentOpened(Word.Document doc)
        {
            try
            {
                if (_view != null) _view.RefreshFromDocument();
                InvalidateRibbon();
            }
            catch (Exception ex) { Diagnostics.Error("OnDocumentOpened", ex); }
        }

        /// <summary>
        /// Documents stay portable: if the stored absolute workbook path is gone,
        /// look for a workbook with the same file name next to the Word document.
        /// </summary>
        internal string ResolveWorkbookPath(Word.Document doc, string storedPath)
        {
            if (string.IsNullOrWhiteSpace(storedPath)) return storedPath;
            if (File.Exists(storedPath)) return storedPath;
            try
            {
                string documentPath = doc == null ? null : doc.FullName;
                string directory = string.IsNullOrEmpty(documentPath) ? null : Path.GetDirectoryName(documentPath);
                if (!string.IsNullOrEmpty(directory))
                {
                    string candidate = Path.Combine(directory, Path.GetFileName(storedPath));
                    if (File.Exists(candidate)) return candidate;
                }
            }
            catch { }
            return storedPath;
        }

        internal List<string> GetSheetNamesCached(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return new List<string>();
            DateTime mtime;
            try { mtime = File.GetLastWriteTimeUtc(path); }
            catch { return new List<string>(); }
            if (string.Equals(path, _sheetCachePath, StringComparison.OrdinalIgnoreCase) &&
                mtime == _sheetCacheTimeUtc && _sheetCache.Count > 0)
            {
                return new List<string>(_sheetCache);
            }
            var names = _engine.GetSheetNames(path);
            CacheSheetNames(path, names);
            return new List<string>(names);
        }

        internal List<string> GetSheetNamesForDisplay(Word.Document doc, string path)
        {
            try { return GetSheetNamesCached(ResolveWorkbookPath(doc, path)); }
            catch (Exception ex)
            {
                Diagnostics.Error("GetSheetNamesForDisplay", ex);
                return new List<string>();
            }
        }

        private void CacheSheetNames(string path, List<string> names)
        {
            _sheetCachePath = path;
            try { _sheetCacheTimeUtc = File.GetLastWriteTimeUtc(path); } catch { _sheetCacheTimeUtc = DateTime.MinValue; }
            _sheetCache = new List<string>(names ?? new List<string>());
        }

        internal void SetWordStatus(string text)
        {
            try { if (_app != null) _app.StatusBar = text; } catch { }
        }

        internal void HandleUiException(string context, Exception ex)
        {
            if (ex is ShuttleException)
            {
                Diagnostics.Info(context + ": " + ex.Message);
                MessageBox.Show(ex.Message, "数据穿梭", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (ex is COMException)
            {
                Diagnostics.Error(context, ex);
                MessageBox.Show("操作未能完成。请确认Word和Excel处于正常状态，然后重试。\n\n详细信息已写入日志：" + Diagnostics.LogDirectory,
                    "数据穿梭", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Diagnostics.Error(context, ex);
            MessageBox.Show("操作未能完成：" + ex.Message + "\n\n详细信息已写入日志：" + Diagnostics.LogDirectory,
                "数据穿梭", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
