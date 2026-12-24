import * as XLSX from "xlsx";

const cjsDefault = XLSX["default"];
const SSF = XLSX.SSF || (cjsDefault && cjsDefault.SSF);

export const SUPPORTED_EXTENSIONS = [".xlsx", ".xlsm", ".xlsb", ".xls"];

export function extensionOf(path) {
  const m = /(\.[^.\/\\]+)$/.exec(String(path || ""));
  return m ? m[1].toLowerCase() : "";
}

export function isSupportedWorkbook(path) {
  return SUPPORTED_EXTENSIONS.includes(extensionOf(path));
}

function cellValueText(cell) {
  if (!cell) return "";
  if (cell.v === undefined || cell.v === null) return "";
  // Excel/WPS allow locale currency symbols as unquoted literals in number
  // formats (for example ¥#,##0.00). SheetJS SSF rejects an unquoted ¥, so
  // wrap currency symbols outside quoted sections before formatting.
  if (cell.z) {
    try {
      const formatted = SSF && SSF.format(normalizeNumberFormat(cell.z), cell.v);
      if (formatted !== undefined && formatted !== null && formatted !== "") return String(formatted);
    } catch (e) { /* use cached text or raw value below */ }
  }
  if (cell.w !== undefined && cell.w !== null && cell.w !== "") return String(cell.w);
  if (cell.v instanceof Date) {
    const p = n => String(n).padStart(2, "0");
    return cell.v.getFullYear() + "-" + p(cell.v.getMonth() + 1) + "-" + p(cell.v.getDate());
  }
  if (typeof cell.v === "number") {
    try {
      if (cell.z && SSF && typeof SSF.format === "function") {
        const formatted = SSF.format(cell.z, cell.v);
        if (formatted) return String(formatted);
      }
    } catch (e) { /* fall back to raw value */ }
  }
  return String(cell.v);
}

function normalizeNumberFormat(format) {
  const text = String(format || "");
  let out = "";
  let quoted = false;
  let brackets = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "\\") {
      out += ch;
      if (i + 1 < text.length) out += text[++i];
      continue;
    }
    if (ch === "\"") { quoted = !quoted; out += ch; continue; }
    if (!quoted && ch === "[") { brackets++; out += ch; continue; }
    if (!quoted && ch === "]") { brackets = Math.max(0, brackets - 1); out += ch; continue; }
    // Excel lets locale letters (年/月/日) and currency symbols stand as
    // literals, while SheetJS requires literals to be double-quoted.
    if (!quoted && brackets === 0 && ch.charCodeAt(0) > 127) {
      let run = ch;
      while (i + 1 < text.length) {
        const next = text[i + 1];
        if (next === "\"" || next === "[" || next === "]" || next === "\\" || next.charCodeAt(0) <= 127) break;
        run += next;
        i++;
      }
      out += "\"" + run.replace(/\"/g, "\"\"") + "\"";
    } else out += ch;
  }
  return out;
}

function workbookFromBytes(bytes) {
  return XLSX.read(bytes, {
    type: "array",
    cellFormula: false,
    cellHTML: false,
    cellNF: true,
    cellText: true,
    cellStyles: false,
    cellDates: false,
    sheetStubs: true,
    dense: false
  });
}

export function readSheetNamesFromBytes(bytes) {
  return workbookFromBytes(bytes).SheetNames || [];
}

function hasWhitespace(text) {
  return /\s/.test(String(text || ""));
}

function abbreviate(text, length) {
  const s = String(text || "");
  return s.length <= length ? s : s.slice(0, length) + "…";
}

export function readRowsFromBytes(bytes, sheetName) {
  const wb = workbookFromBytes(bytes);
  const names = wb.SheetNames || [];
  let actual = names.find(n => n === sheetName);
  if (!actual) actual = names.find(n => n.toLowerCase() === String(sheetName || "").toLowerCase());
  if (!actual) {
    throw new Error("在工作簿中找不到工作表“" + sheetName + "”。请在数据窗格的工作表选择器中重新选择工作表。");
  }
  const ws = wb.Sheets[actual];
  const rows = [];
  const warnings = [];
  if (!ws) return { SheetName: actual, Rows: rows, Warnings: warnings };
  const ref = ws["!ref"];
  if (!ref) {
    throw new Error("工作表“" + actual + "”中没有可导入的数据。请在A列填写数据名称、B列填写对应的数值，并从第1行开始，不要添加表头。");
  }
  const range = XLSX.utils.decode_range(ref);
  let lastRow = range.e.r + 1;
  try {
    if (Array.isArray(ws["!data"])) {
      // Dense sheets report the same range through !ref; the range already includes used rows.
    }
  } catch (e) { /* ignore */ }
  if (lastRow < 1) lastRow = 1;
  const seen = new Set();
  for (let row = 1; row <= lastRow; row++) {
    const a = ws[XLSX.utils.encode_cell({ r: row - 1, c: 0 })];
    const b = ws[XLSX.utils.encode_cell({ r: row - 1, c: 1 })];
    let name = cellValueText(a);
    let value = cellValueText(b);
    if (!name && !value) continue;
    if (!name.trim()) {
      warnings.push("第" + row + "行缺少数据名称，已跳过。");
      continue;
    }
    if (hasWhitespace(name)) {
      warnings.push("第" + row + "行的数据名称包含空格，已跳过：" + abbreviate(name, 24));
      continue;
    }
    if (seen.has(name)) {
      warnings.push("第" + row + "行的数据名称重复，已跳过：" + abbreviate(name, 24));
      continue;
    }
    seen.add(name);
    rows.push({ RowNumber: row, Name: name, Value: value });
  }
  if (rows.length === 0) {
    throw new Error("工作表“" + actual + "”中没有可导入的数据。请在A列填写数据名称、B列填写对应的数值，并从第1行开始，不要添加表头。");
  }
  return { SheetName: actual, Rows: rows, Warnings: warnings };
}

export function bytesFingerprint(bytes) {
  let h = 2166136261;
  for (let i = 0; i < bytes.length; i++) {
    h ^= bytes[i];
    h = Math.imul(h, 16777619);
  }
  return "wps:" + bytes.length + ":" + (h >>> 0).toString(16);
}
