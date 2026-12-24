import {
  bytesFingerprint, isSupportedWorkbook, readRowsFromBytes, readSheetNamesFromBytes
} from "../core/workbook.js";
import { ShuttleError } from "../core/engine.js";

export class WpsWorkbookService {
  constructor(app) {
    this.app = app;
    this.bytesCache = new Map();
    this.namesCache = new Map();
  }

  get fileSystem() {
    const fs = this.app && this.app.FileSystem;
    if (!fs) throw new ShuttleError("当前 WPS 环境没有提供本地文件读取接口。");
    return fs;
  }

  async chooseWorkbook() {
    try {
      const dialog = this.app.FileDialog(3); // msoFileDialogFilePicker
      if (!dialog) throw new Error("no FileDialog");
      try { dialog.AllowMultiSelect = false; } catch (e) { /* ignore */ }
      try { dialog.Title = "选择 Excel 工作簿"; } catch (e) { /* ignore */ }
      try {
        dialog.Filters.Clear();
        dialog.Filters.Add("Excel 工作簿", "*.xlsx;*.xlsm;*.xlsb;*.xls", 1);
      } catch (e) { /* some WPS versions expose only Filter */ }
      try { dialog.Filter = "Excel 工作簿|*.xlsx;*.xlsm;*.xlsb;*.xls"; } catch (e) { /* ignore */ }
      const shown = typeof dialog.Show === "function" ? dialog.Show() : -1;
      if (shown === -1) return null;
      let selected = null;
      try {
        const items = dialog.SelectedItems;
        const count = items && items.Count !== undefined ? Number(items.Count) : 0;
        if (count > 0) selected = typeof items.Item === "function" ? items.Item(1) : items[0];
        else if (Array.isArray(items) && items.length) selected = items[0];
      } catch (e) { selected = null; }
      if (!selected) return null;
      const path = String(selected);
      if (!isSupportedWorkbook(path)) {
        throw new ShuttleError("请选择 Excel 工作簿（.xlsx、.xlsm、.xlsb 或 .xls）。");
      }
      return path;
    } catch (e) {
      if (e instanceof ShuttleError) throw e;
      throw new ShuttleError("无法打开工作簿选择对话框。请确认 WPS 的文件访问接口可用。", e);
    }
  }

  async readBytes(path, force) {
    if (!path) throw new ShuttleError("请先选择 Excel 工作簿。");
    if (!force && this.bytesCache.has(path)) return this.bytesCache.get(path);
    let raw;
    try {
      const fs = this.fileSystem;
      const reader = fs.ReadFileAsArrayBuffer || fs.readFileAsArrayBuffer || fs.ReadFile ||
        fs.readFile || fs.ReadFileAsync || fs.readFileAsync;
      if (typeof reader !== "function") throw new Error("ReadFileAsArrayBuffer unavailable");
      raw = reader.call(fs, path);
      raw = await Promise.resolve(raw);
    } catch (e) {
      throw new ShuttleError("无法读取 Excel 工作簿。请确认文件存在、未被独占，并且当前用户有读取权限。", e);
    }
    let bytes;
    if (raw instanceof Uint8Array) bytes = raw;
    else if (raw instanceof ArrayBuffer) bytes = new Uint8Array(raw);
    else if (raw && raw.buffer instanceof ArrayBuffer) bytes = new Uint8Array(raw.buffer, raw.byteOffset || 0, raw.byteLength || raw.length);
    else if (typeof raw === "string") bytes = Uint8Array.from(raw, c => c.charCodeAt(0));
    else throw new ShuttleError("无法读取 Excel 工作簿。文件内容为空或格式不受支持。");
    if (!bytes.length) throw new ShuttleError("工作簿文件为空，无法读取。");
    this.bytesCache.set(path, bytes);
    return bytes;
  }

  async getSheetNames(path) {
    if (this.namesCache.has(path)) return this.namesCache.get(path).slice();
    try {
      const bytes = await this.readBytes(path);
      const names = readSheetNamesFromBytes(bytes);
      this.namesCache.set(path, names.slice());
      return names;
    } catch (e) {
      if (e instanceof ShuttleError) throw e;
      throw new ShuttleError("无法读取这个工作簿的工作表列表。请确认文件没有密码保护且不是损坏的文件。", e);
    }
  }

  async readSheet(path, sheetName) {
    try {
      const bytes = await this.readBytes(path, true);
      this.bytesCache.set(path, bytes);
      this.namesCache.set(path, readSheetNamesFromBytes(bytes).slice());
      const snapshot = readRowsFromBytes(bytes, sheetName);
      snapshot.Stamp = bytesFingerprint(bytes);
      return snapshot;
    } catch (e) {
      if (e instanceof ShuttleError) throw e;
      throw new ShuttleError(e && e.message ? e.message : "无法读取 Excel 工作簿。", e);
    }
  }

  clearCache() {
    this.bytesCache.clear();
    this.namesCache.clear();
  }
}
