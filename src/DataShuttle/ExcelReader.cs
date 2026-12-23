using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Xml;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataShuttle
{
    /// <summary>
    /// Reads a saved workbook through one reusable private Excel instance. A temporary copy is
    /// kept open for the current workbook so sheet switching does not start Excel or copy the
    /// file again. The instance and copy are released when the add-in disconnects.
    /// </summary>
    public sealed class ExcelReader : IDisposable
    {
        private static readonly string[] AllowedExtensions = { ".xlsx", ".xlsm", ".xlsb", ".xls" };

        private Excel.Application _app;
        private Excel.Workbook _workbook;
        private string _workbookSourcePath = "";
        private string _workbookStamp = "";
        private string _tempDir;
        private bool _calculated;
        private bool _disposed;

        public static bool IsSupportedFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return false;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            foreach (string candidate in AllowedExtensions)
            {
                if (candidate == ext) return true;
            }
            return false;
        }

        public List<string> GetSheetNames(string path)
        {
            ThrowIfDisposed();
            ValidateWorkbookPath(path);
            // xlsx/xlsm are ZIP packages. Reading workbook.xml gives the sheet list in
            // milliseconds, without starting Excel or copying the file.
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".xlsx" || ext == ".xlsm")
            {
                try
                {
                    List<string> fastNames = TryReadOpenXmlSheetNames(path);
                    if (fastNames != null && fastNames.Count > 0) return fastNames;
                }
                catch
                {
                    // Encrypted/exotic packages fall back to Excel below.
                }
            }
            EnsureWorkbook(path);
            return GetSheetNamesFromWorkbook(_workbook);
        }

        public ExcelSnapshot Read(string path, string sheetName)
        {
            ThrowIfDisposed();
            ValidateWorkbookPath(path);
            EnsureWorkbook(path);
            EnsureCalculated();

            var snapshot = new ExcelSnapshot { SheetName = sheetName };
            Excel.Worksheet ws = FindWorksheet(_workbook, sheetName);
            if (ws == null)
            {
                throw new ShuttleException("在Excel中找不到工作表“" + sheetName + "”。请在数据窗格的“工作表”选择器中重新选择工作表。");
            }
            try
            {
                // Phase 1 keeps the existing display-text reader. Column-width optimization
                // (B-only and only when #### is returned) is planned for the next phase.
                try { ws.Range["A:B"].EntireColumn.AutoFit(); }
                catch { }

                int lastRow = GetLastDataRow(ws);
                var names = new HashSet<string>(StringComparer.Ordinal);
                for (int row = 1; row <= lastRow; row++)
                {
                    object nameObj = null;
                    object textObj = null;
                    try
                    {
                        nameObj = ((Excel.Range)ws.Cells[row, 1]).Value2;
                        textObj = ((Excel.Range)ws.Cells[row, 2]).Text;
                    }
                    catch (COMException ex)
                    {
                        snapshot.Warnings.Add("第" + row + "行读取失败，已跳过：" + ex.Message);
                        continue;
                    }

                    string name = nameObj == null ? "" : Convert.ToString(nameObj, CultureInfo.CurrentCulture);
                    string value = textObj == null || textObj == DBNull.Value
                        ? ""
                        : Convert.ToString(textObj, CultureInfo.CurrentCulture);
                    if (name == null) name = "";
                    if (value == null) value = "";

                    bool nameBlank = string.IsNullOrWhiteSpace(name);
                    bool valueBlank = string.IsNullOrWhiteSpace(value);
                    if (nameBlank && valueBlank) continue;
                    if (nameBlank)
                    {
                        snapshot.Warnings.Add("第" + row + "行缺少数据名称，已跳过。");
                        continue;
                    }
                    if (HasWhitespace(name))
                    {
                        snapshot.Warnings.Add("第" + row + "行的数据名称包含空格，已跳过：" + Abbreviate(name, 24));
                        continue;
                    }
                    if (!names.Add(name))
                    {
                        snapshot.Warnings.Add("第" + row + "行的数据名称重复，已跳过：" + Abbreviate(name, 24));
                        continue;
                    }
                    snapshot.Rows.Add(new ExcelRow { RowNumber = row, Name = name, Value = value });
                }
            }
            finally { Release(ws); }

            if (snapshot.Rows.Count == 0)
            {
                throw new ShuttleException("工作表“" + sheetName + "”中没有可导入的数据。请在A列填写数据名称、B列填写对应的数值，并从第1行开始，不要添加表头。");
            }
            return snapshot;
        }

        /// <summary>Stops the reusable hidden Excel instance and removes the temporary copy.</summary>
        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try { CloseWorkbook(); }
            catch { }
            if (_app != null)
            {
                try { _app.Quit(); } catch { }
                Release(_app);
                _app = null;
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private void EnsureWorkbook(string path)
        {
            string fullPath = Path.GetFullPath(path);
            string stamp = SourceFingerprint.Compute(path);
            if (_workbook != null && _app != null &&
                string.Equals(_workbookSourcePath, fullPath, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(_workbookStamp, stamp, StringComparison.Ordinal))
            {
                return;
            }

            // A different workbook (or a newer saved version) replaces the current copy.
            CloseWorkbook();
            EnsureApplication();
            try
            {
                OpenWorkbookCopy(path, fullPath, stamp);
            }
            catch
            {
                CloseWorkbook();
                throw;
            }
        }

        private void EnsureApplication()
        {
            if (_app != null) return;
            try
            {
                _app = new Excel.Application();
            }
            catch (Exception ex)
            {
                throw new ShuttleException("无法启动Microsoft Excel来读取工作簿。请确认已安装Excel，并且不是仅安装了WPS。", ex);
            }
            _app.Visible = false;
            _app.DisplayAlerts = false;
            _app.ScreenUpdating = false;
            _app.EnableEvents = false;
            _app.AskToUpdateLinks = false;
            try { _app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable; }
            catch { }
        }

        private void OpenWorkbookCopy(string path, string fullPath, string stamp)
        {
            _tempDir = Path.Combine(Path.GetTempPath(), "DataShuttle", "session_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tempDir);
            string tempPath = Path.Combine(_tempDir, Path.GetFileName(path));
            try { File.Copy(path, tempPath, true); }
            catch (Exception ex)
            {
                throw new ShuttleException("无法读取Excel工作簿。请确认文件未被独占，并且当前用户有读取权限。", ex);
            }
            try
            {
                string zone = tempPath + ":Zone.Identifier";
                if (File.Exists(zone)) File.Delete(zone);
            }
            catch { }

            Excel.Workbook workbook = null;
            try
            {
                workbook = _app.Workbooks.Open(Filename: tempPath, UpdateLinks: 0, ReadOnly: true,
                    AddToMru: false, Notify: false, Local: true);
            }
            catch (COMException ex)
            {
                throw new ShuttleException("无法打开Excel工作簿。请确认文件没有密码保护、没有被其他程序独占，并且不是损坏的文件。", ex);
            }
            if (workbook == null) throw new ShuttleException("无法打开Excel工作簿。");
            _workbook = workbook;
            _workbookSourcePath = fullPath;
            _workbookStamp = stamp;
            _calculated = false;
        }

        private void EnsureCalculated()
        {
            if (_calculated) return;
            try { _app.Calculation = Excel.XlCalculation.xlCalculationAutomatic; }
            catch { }
            try { _app.Calculate(); }
            catch { }
            _calculated = true;
        }

        private void CloseWorkbook()
        {
            Excel.Workbook workbook = _workbook;
            _workbook = null;
            _workbookSourcePath = "";
            _workbookStamp = "";
            _calculated = false;
            if (workbook != null)
            {
                try { workbook.Close(false); } catch { }
                Release(workbook);
            }
            if (_tempDir != null)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                for (int attempt = 0; attempt < 3; attempt++)
                {
                    try
                    {
                        if (Directory.Exists(_tempDir)) Directory.Delete(_tempDir, true);
                        break;
                    }
                    catch { System.Threading.Thread.Sleep(120); }
                }
                _tempDir = null;
            }
        }

        private static void ValidateWorkbookPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                throw new ShuttleException("找不到Excel工作簿，请重新选择文件。");
            if (!IsSupportedFile(path))
                throw new ShuttleException("请选择Excel工作簿（.xlsx、.xlsm、.xlsb或.xls）。");
        }

        private void ThrowIfDisposed()
        {
            if (_disposed) throw new ObjectDisposedException("ExcelReader");
        }

        private static List<string> GetSheetNamesFromWorkbook(Excel.Workbook workbook)
        {
            var names = new List<string>();
            Excel.Sheets sheets = workbook.Worksheets;
            try
            {
                int count = sheets.Count;
                for (int i = 1; i <= count; i++)
                {
                    Excel.Worksheet sheet = null;
                    try
                    {
                        sheet = (Excel.Worksheet)sheets[i];
                        names.Add(sheet.Name);
                    }
                    finally { Release(sheet); }
                }
            }
            finally { Release(sheets); }
            return names;
        }

        /// <summary>
        /// Lists worksheet display names directly from the OOXML package. Returns null when
        /// the package layout is not the standard OOXML one; the caller then falls back to Excel.
        /// </summary>
        private static List<string> TryReadOpenXmlSheetNames(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                ZipArchiveEntry workbookEntry = zip.GetEntry("xl/workbook.xml");
                ZipArchiveEntry relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                if (workbookEntry == null || relsEntry == null) return null;

                var relationTypes = new Dictionary<string, string>(StringComparer.Ordinal);
                var rels = new XmlDocument { XmlResolver = null };
                using (Stream s = relsEntry.Open()) rels.Load(s);
                foreach (XmlNode node in rels.SelectNodes("//*[local-name()='Relationship']"))
                {
                    var element = node as XmlElement;
                    if (element == null) continue;
                    string id = element.GetAttribute("Id");
                    if (string.IsNullOrEmpty(id)) continue;
                    relationTypes[id] = element.GetAttribute("Type") ?? "";
                }

                var workbook = new XmlDocument { XmlResolver = null };
                using (Stream s = workbookEntry.Open()) workbook.Load(s);
                XmlNodeList sheetNodes = workbook.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']");
                if (sheetNodes == null) return null;

                var result = new List<string>();
                foreach (XmlNode node in sheetNodes)
                {
                    var sheet = node as XmlElement;
                    if (sheet == null) continue;
                    string name = sheet.GetAttribute("name");
                    string relId = null;
                    foreach (XmlAttribute attribute in sheet.Attributes)
                    {
                        if (attribute.LocalName == "id" &&
                            attribute.NamespaceURI.IndexOf("relationships", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            relId = attribute.Value;
                            break;
                        }
                    }
                    string relationType;
                    if (string.IsNullOrEmpty(relId) || !relationTypes.TryGetValue(relId, out relationType)) return null;
                    if (!relationType.EndsWith("/worksheet", StringComparison.OrdinalIgnoreCase)) continue;
                    if (!string.IsNullOrEmpty(name)) result.Add(name);
                }
                return result;
            }
        }

        private static Excel.Worksheet FindWorksheet(Excel.Workbook workbook, string sheetName)
        {
            Excel.Sheets sheets = workbook.Worksheets;
            try
            {
                int count = sheets.Count;
                for (int i = 1; i <= count; i++)
                {
                    Excel.Worksheet sheet = null;
                    try
                    {
                        sheet = (Excel.Worksheet)sheets[i];
                        if (string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            Excel.Worksheet result = sheet;
                            sheet = null;
                            return result;
                        }
                    }
                    finally { Release(sheet); }
                }
            }
            finally { Release(sheets); }
            return null;
        }

        private static int GetLastDataRow(Excel.Worksheet ws)
        {
            int lastRow = 1;
            try
            {
                Excel.Range lastA = (Excel.Range)ws.Cells[ws.Rows.Count, 1];
                Excel.Range endA = lastA.End[Excel.XlDirection.xlUp];
                if (endA.Row > lastRow) lastRow = endA.Row;
                Release(endA);
                Release(lastA);
                Excel.Range lastB = (Excel.Range)ws.Cells[ws.Rows.Count, 2];
                Excel.Range endB = lastB.End[Excel.XlDirection.xlUp];
                if (endB.Row > lastRow) lastRow = endB.Row;
                Release(endB);
                Release(lastB);
            }
            catch
            {
                Excel.Range used = ws.UsedRange;
                try
                {
                    int candidate = used.Row + used.Rows.Count - 1;
                    if (candidate > lastRow) lastRow = candidate;
                }
                finally { Release(used); }
            }
            return lastRow;
        }

        private static bool HasWhitespace(string value)
        {
            foreach (char c in value)
            {
                if (char.IsWhiteSpace(c)) return true;
            }
            return false;
        }

        private static string Abbreviate(string value, int length)
        {
            if (value == null) return "";
            if (value.Length <= length) return value;
            return value.Substring(0, length) + "…";
        }

        private static void Release(object value)
        {
            if (value == null) return;
            try
            {
                if (Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
            }
            catch { }
        }
    }
}
