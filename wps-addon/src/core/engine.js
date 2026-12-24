import {
  CHUNK_SIZE, LEGACY_FIELD_TYPE, MAX_HISTORY, RICH_TEXT_CONTROL_TYPE,
  STATE_PREFIX, TAG_PREFIX, VALUE_PREFIX, argb, argbToRgb, findItem, findItemByName,
  makeId, newDataItem, newDocumentState, newUpdateRecord, oleToArgb, rgbToOle
} from "./model.js";
import {
  decodeState, encodeState, splitStateChunks, stateVariableName
} from "./codec.js";

const WD_UNDEFINED = 9999999;
export const HIGHLIGHT_ARGB = argb(20, 115, 230);
export const BLACK_ARGB = argb(0, 0, 0);

export class ShuttleError extends Error {
  constructor(message, cause) {
    super(message);
    this.name = "ShuttleError";
    this.cause = cause;
  }
}

function countOf(collection) {
  if (!collection) return 0;
  try {
    const c = collection.Count;
    if (typeof c === "number") return c;
    return Number(c) || 0;
  } catch (e) { return 0; }
}

function itemOf(collection, index) {
  if (!collection) return null;
  try {
    if (typeof collection.Item === "function") return collection.Item(index);
    return collection[index - 1] ?? collection[index] ?? null;
  } catch (e) { return null; }
}

function num(value, fallback) {
  const n = Number(value);
  return Number.isFinite(n) ? n : fallback;
}

function currentDoc(app) {
  const doc = app && app.ActiveDocument;
  if (!doc) throw new ShuttleError("请先打开一个Word/WPS文档。");
  return doc;
}

function isLegacyDocument(doc) {
  try {
    if (doc.SaveFormat !== undefined && doc.SaveFormat !== null) {
      if (Number(doc.SaveFormat) === 0) return true;
    }
  } catch (e) { /* WPS API may not expose SaveFormat */ }
  try {
    return /\.doc$/i.test(String(doc.Name || ""));
  } catch (e) { return false; }
}

function fieldCodeText(field) {
  try {
    const code = field.Code;
    if (typeof code === "string") return code;
    if (code && typeof code.Text === "string") return code.Text;
  } catch (e) { /* ignore */ }
  return "";
}

function fieldRange(field) {
  try {
    if (field.Result) return field.Result;
  } catch (e) { /* ignore */ }
  try { return field.Range; } catch (e) { return null; }
}

function idFromField(field) {
  const code = fieldCodeText(field);
  const m = /DOCVARIABLE\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(code);
  const name = m ? (m[1] || m[2]) : "";
  if (!name || !name.toUpperCase().startsWith(VALUE_PREFIX)) return null;
  return name.slice(VALUE_PREFIX.length) || null;
}

function chooseEnum(app, group, name, fallback) {
  try {
    const e = app && app.Enum;
    if (e && e[name] !== undefined) return e[name];
    if (e && e[group] && e[group][name] !== undefined) return e[group][name];
  } catch (err) { /* ignore */ }
  return fallback;
}

function readNum(obj, prop, fallback) {
  try {
    const v = obj[prop];
    const n = Number(v);
    return Number.isFinite(n) ? n : fallback;
  } catch (e) { return fallback; }
}

function captureFont(range) {
  const snap = { Valid: false, Bold: WD_UNDEFINED, Italic: WD_UNDEFINED, Name: "", Size: 0,
    Underline: WD_UNDEFINED, Color: WD_UNDEFINED, Highlight: WD_UNDEFINED };
  if (!range) return snap;
  try {
    const font = range.Font;
    snap.Bold = readNum(font, "Bold", WD_UNDEFINED);
    snap.Italic = readNum(font, "Italic", WD_UNDEFINED);
    try { snap.Name = String(font.Name || ""); } catch (e) { snap.Name = ""; }
    snap.Size = readNum(font, "Size", 0);
    snap.Underline = readNum(font, "Underline", WD_UNDEFINED);
    snap.Color = readNum(font, "Color", WD_UNDEFINED);
    snap.Highlight = readNum(range, "HighlightColorIndex", WD_UNDEFINED);
    snap.Valid = true;
  } catch (e) { snap.Valid = false; }
  return snap;
}

function restoreFont(range, snap) {
  if (!snap || !snap.Valid || !range) return;
  try {
    const font = range.Font;
    if (snap.Bold !== WD_UNDEFINED) font.Bold = snap.Bold;
    if (snap.Italic !== WD_UNDEFINED) font.Italic = snap.Italic;
    if (snap.Name) font.Name = snap.Name;
    if (snap.Size > 0 && snap.Size !== WD_UNDEFINED) font.Size = snap.Size;
    if (snap.Underline !== WD_UNDEFINED) font.Underline = snap.Underline;
    if (snap.Color !== WD_UNDEFINED) font.Color = snap.Color;
    if (snap.Highlight !== WD_UNDEFINED) range.HighlightColorIndex = snap.Highlight;
  } catch (e) { /* preserve best effort formatting */ }
}

function applyColor(range, colorArgb) {
  if (!range) return;
  const rgb = argbToRgb(colorArgb);
  try {
    range.Font.Color = rgbToOle(rgb);
  } catch (e) {
    throw new ShuttleError("无法修改引用的字体颜色。请确认文档没有处于保护状态。", e);
  }
}

function readRangeColor(range) {
  if (!range) return BLACK_ARGB;
  try {
    const ole = Number(range.Font.Color);
    if (!Number.isFinite(ole) || ole < 0) return BLACK_ARGB;
    return oleToArgb(ole);
  } catch (e) { return BLACK_ARGB; }
}

export class DataShuttleEngine {
  constructor(app, workbookService) {
    this.app = app;
    this.workbooks = workbookService;
  }

  requireDocument() {
    return currentDoc(this.app);
  }

  loadState(doc) {
    const variables = doc.Variables;
    const chunks = new Map();
    let count = 0;
    try { count = countOf(variables); } catch (e) { count = 0; }
    for (let i = 1; i <= count; i++) {
      const variable = itemOf(variables, i);
      if (!variable) continue;
      let name = "";
      try { name = String(variable.Name || ""); } catch (e) { continue; }
      if (!name.startsWith(STATE_PREFIX)) continue;
      const index = parseInt(name.slice(STATE_PREFIX.length), 10);
      if (!Number.isFinite(index)) continue;
      let value = "";
      try { value = String(variable.Value ?? ""); } catch (e) { value = ""; }
      chunks.set(index, value);
    }
    if (chunks.size === 0) return newDocumentState();
    const indices = Array.from(chunks.keys()).sort((a, b) => a - b);
    let encoded = "";
    for (let i = 0; i < indices.length; i++) {
      if (indices[i] !== i) throw new ShuttleError("文档中的“数据穿梭”数据不完整，无法读取。可以恢复文档的上一个版本。");
      encoded += chunks.get(i);
    }
    return decodeState(encoded);
  }

  saveState(doc, state) {
    const variables = doc.Variables;
    const oldNames = [];
    let count = 0;
    try { count = countOf(variables); } catch (e) { count = 0; }
    for (let i = 1; i <= count; i++) {
      const variable = itemOf(variables, i);
      if (!variable) continue;
      try {
        const name = String(variable.Name || "");
        if (name.startsWith(STATE_PREFIX)) oldNames.push(name);
      } catch (e) { /* skip */ }
    }
    for (const name of oldNames) {
      try {
        const variable = variables.Item(name);
        if (variable && typeof variable.Delete === "function") variable.Delete();
      } catch (e) { /* protected document may block deletion */ }
    }
    const chunks = splitStateChunks(encodeState(state));
    for (let i = 0; i < chunks.length; i++) {
      try { variables.Add(stateVariableName(i), chunks[i]); }
      catch (e) { throw new ShuttleError("无法保存文档中的“数据穿梭”状态。请确认文档未受保护并已保存到本地。", e); }
    }
  }

  ensureValueVariable(doc, item) {
    const name = VALUE_PREFIX + item.Id;
    const value = String(item.Value ?? "") || " ";
    try {
      const existing = doc.Variables.Item(name);
      if (existing) { existing.Value = value; return; }
    } catch (e) { /* add below */ }
    try { doc.Variables.Add(name, value); }
    catch (e) { throw new ShuttleError("无法在文档中写入引用字段的数据。请确认文档未受保护，然后重试。", e); }
  }

  collectContentControlReferences(doc) {
    const result = [];
    let controls;
    try { controls = doc.ContentControls; } catch (e) { return result; }
    const count = countOf(controls);
    for (let i = 1; i <= count; i++) {
      let control = null;
      try {
        control = itemOf(controls, i);
        if (!control) continue;
        const tag = String(control.Tag ?? "");
        if (!tag.startsWith(TAG_PREFIX)) continue;
        const id = tag.slice(TAG_PREFIX.length);
        if (!id) continue;
        const range = control.Range;
        result.push({
          kind: "control", dataId: id, tag, control,
          start: num(range.Start, 0), end: num(range.End, 0)
        });
      } catch (e) { /* a control can be removed by another operation */ }
    }
    return result;
  }

  collectFieldReferences(doc) {
    const result = [];
    let fields;
    try { fields = doc.Fields; } catch (e) { return result; }
    const count = countOf(fields);
    for (let i = 1; i <= count; i++) {
      try {
        const field = itemOf(fields, i);
        if (!field) continue;
        const id = idFromField(field);
        if (!id) continue;
        const range = fieldRange(field);
        let start = 0, end = 0;
        try {
          const code = field.Code;
          const sr = code && typeof code !== "string" && code.Start !== undefined ? num(code.Start, 0) : 0;
          const er = range ? num(range.End, 0) : 0;
          start = Math.min(sr, range ? num(range.Start, 0) : sr);
          end = Math.max(er, code && typeof code !== "string" ? num(code.End, 0) : er);
        } catch (e) { /* positions are a convenience for overlap checks */ }
        result.push({ kind: "field", dataId: id, field, start, end });
      } catch (e) { /* skip malformed field */ }
    }
    return result;
  }

  collectReferences(doc) {
    const result = [];
    if (!isLegacyDocument(doc)) result.push(...this.collectContentControlReferences(doc));
    // DOCVARIABLE fields are also accepted in .docx for .doc -> .docx compatibility.
    result.push(...this.collectFieldReferences(doc));
    result.sort((a, b) => a.start - b.start);
    return result;
  }

  referenceRange(ref) {
    if (!ref) return null;
    if (ref.kind === "field") return fieldRange(ref.field);
    try { return ref.control.Range; } catch (e) { return null; }
  }

  readReferenceColor(ref) {
    return readRangeColor(this.referenceRange(ref));
  }

  getUsageCounts(doc, state) {
    return this.applyValuesToDocument(doc, state, false);
  }

  applyValuesToDocument(doc, state, updateValues) {
    const usageCounts = {};
    const referenceColors = {};
    for (const item of state.Items || []) usageCounts[item.Id] = 0;
    let updated = 0, unresolved = 0;
    for (const ref of this.collectReferences(doc)) {
      usageCounts[ref.dataId] = (usageCounts[ref.dataId] || 0) + 1;
      const firstColor = !(ref.dataId in referenceColors);
      const item = findItem(state, ref.dataId);
      if (!item) unresolved++;
      else if (updateValues && !item.Missing) {
        let changed = false;
        if (ref.kind === "control") changed = this.setControlText(doc, ref.control, item);
        else changed = this.setFieldText(doc, ref.field, item);
        if (changed) updated++;
      }
      if (firstColor) referenceColors[ref.dataId] = this.readReferenceColor(ref);
    }
    return { updated, unresolved, usageCounts, referenceColors };
  }

  setControlText(doc, control, item) {
    let range = control.Range;
    const current = String(range.Text ?? "");
    const desired = String(item.Value ?? "");
    const fixed = item.FixedColorArgb == null ? null : (Number(item.FixedColorArgb) | 0);
    if (current === desired) {
      if (fixed != null) applyColor(range, fixed);
      return false;
    }
    const snapshot = captureFont(range);
    try { range.Text = desired; }
    catch (e) { throw new ShuttleError("更新文档中的一项引用时失败。请确认文档没有处于保护状态，然后重试。", e); }
    restoreFont(control.Range, snapshot);
    if (fixed != null) applyColor(control.Range, fixed);
    return true;
  }

  setFieldText(doc, field, item) {
    const range = fieldRange(field);
    const current = range ? String(range.Text ?? "") : "";
    const desired = String(item.Value ?? "");
    const fixed = item.FixedColorArgb == null ? null : (Number(item.FixedColorArgb) | 0);
    const changed = current !== desired;
    this.ensureValueVariable(doc, item);
    if (!changed) {
      if (fixed != null) applyColor(fieldRange(field), fixed);
      return false;
    }
    const snapshot = captureFont(range);
    try {
      if (typeof field.Update === "function") field.Update();
      else if (field.Result) field.Result.Text = desired;
    } catch (e) {
      throw new ShuttleError("更新文档中的引用字段时失败。请确认文档未受保护，然后重试。", e);
    }
    restoreFont(fieldRange(field), snapshot);
    if (fixed != null) applyColor(fieldRange(field), fixed);
    return true;
  }

  insertContentControl(doc, insertion, item) {
    const type = chooseEnum(this.app, "WdContentControlType", "wdContentControlRichText", RICH_TEXT_CONTROL_TYPE);
    let control;
    try { control = doc.ContentControls.Add(type, insertion); }
    catch (e) { return null; }
    if (!control) return null;
    control.Tag = TAG_PREFIX + item.Id;
    control.Title = "数据穿梭：" + item.Name;
    control.Range.Text = String(item.Value ?? "");
    if (item.FixedColorArgb != null) {
      applyColor(control.Range, Number(item.FixedColorArgb) | 0);
    }
    try {
      const after = num(control.Range.End, 0) + 1;
      doc.Range(after, after).Select();
    } catch (e) { /* caret placement is a convenience */ }
    return control;
  }

  insertFieldReference(doc, insertion, item) {
    this.ensureValueVariable(doc, item);
    let field;
    try {
      field = doc.Fields.Add(insertion, LEGACY_FIELD_TYPE, VALUE_PREFIX + item.Id);
      if (field && typeof field.Update === "function") field.Update();
    } catch (e) {
      throw new ShuttleError("无法在文档中插入引用字段。请确认文档未受保护，然后重试。", e);
    }
    const range = fieldRange(field);
    if (item.FixedColorArgb != null) applyColor(range, Number(item.FixedColorArgb) | 0);
    try {
      const after = num(range && range.End, 0) + 1;
      doc.Range(after, after).Select();
    } catch (e) { /* caret placement is a convenience */ }
    return field;
  }

  insertAtSelection(doc, state, dataId) {
    const item = findItem(state, dataId);
    if (!item) throw new ShuttleError("这项数据已不在当前文档的数据列表中，请先更新数据。");
    const selection = this.app.Selection;
    if (!selection) throw new ShuttleError("请先激活一个文档窗口。");
    let selectionRange;
    try { selectionRange = selection.Range; } catch (e) { throw new ShuttleError("请先把光标移到正文或表格中。"); }
    const rawStart = num(selectionRange.Start, 0);
    const rawEnd = num(selectionRange.End, rawStart);
    const collapsed = rawStart === rawEnd;
    for (const ref of this.collectReferences(doc)) {
      const overlaps = collapsed
        ? (rawStart > ref.start && rawStart < ref.end)
        : (rawStart < ref.end && rawEnd > ref.start);
      if (overlaps) throw new ShuttleError("光标或选区位于已有引用中。请先把光标移到普通文本位置，或选中普通文本后再插入。");
    }
    try {
      if (!collapsed) {
        const deleteRange = doc.Range(rawStart, rawEnd);
        deleteRange.Text = "";
      }
    } catch (e) { throw new ShuttleError("无法替换选中的内容，请确认文档没有处于保护状态。", e); }
    const insertion = doc.Range(rawStart, rawStart);
    if (!isLegacyDocument(doc)) {
      const control = this.insertContentControl(doc, insertion, item);
      if (control) return item.Id;
      // WPS/Word versions that reject content controls in compatibility mode
      // fall through to the native DOCVARIABLE field carrier.
    }
    this.insertFieldReference(doc, insertion, item);
    return item.Id;
  }

  locateNext(doc, state, dataId, previousOrdinal) {
    const matches = this.collectReferences(doc).filter(r => r.dataId === dataId).sort((a, b) => a.start - b.start);
    if (matches.length === 0) {
      return { Found: false, Ordinal: 0, Total: 0, Message: "这项数据还没有在文档中使用。可以把光标放到需要的位置，再双击数据卡片中的数值插入。" };
    }
    let next = Number(previousOrdinal || 0) + 1;
    if (!Number.isFinite(next) || next < 1 || next > matches.length) next = 1;
    const range = this.referenceRange(matches[next - 1]);
    try { if (range) range.Select(); } catch (e) { /* selection may fail in protected doc */ }
    try { if (this.app.ActiveWindow && range) this.app.ActiveWindow.ScrollIntoView(range); } catch (e) { /* best effort */ }
    return { Found: true, Ordinal: next, Total: matches.length, Message: "" };
  }

  highlight(doc, state) {
    const s = state || this.loadState(doc);
    let count = 0;
    for (const ref of this.collectReferences(doc)) {
      const item = findItem(s, ref.dataId);
      if (!item || item.FixedColorArgb != null) continue;
      applyColor(this.referenceRange(ref), HIGHLIGHT_ARGB);
      count++;
    }
    return count;
  }

  makeBlack(doc, state) {
    const s = state || this.loadState(doc);
    let count = 0;
    for (const ref of this.collectReferences(doc)) {
      const item = findItem(s, ref.dataId);
      if (!item || item.FixedColorArgb != null) continue;
      applyColor(this.referenceRange(ref), BLACK_ARGB);
      count++;
    }
    return count;
  }

  setFixedColor(doc, state, dataId, colorArgb) {
    const item = findItem(state, dataId);
    if (!item) throw new ShuttleError("找不到这项数据，请先更新数据。");
    item.FixedColorArgb = colorArgb == null ? null : (Number(colorArgb) | 0);
    this.saveState(doc, state);
    const actual = item.FixedColorArgb == null ? BLACK_ARGB : item.FixedColorArgb;
    let count = 0;
    for (const ref of this.collectReferences(doc)) {
      if (ref.dataId !== dataId) continue;
      applyColor(this.referenceRange(ref), actual);
      count++;
    }
    return count;
  }

  async updateData(doc, workbookPath, sheetName, state = null) {
    if (!workbookPath) throw new ShuttleError("请先选择Excel工作簿。");
    if (!sheetName) throw new ShuttleError("请先选择Excel工作表。");
    if (!this.workbooks) throw new ShuttleError("当前环境无法读取本地工作簿。");
    let s = state || this.loadState(doc);
    const snapshot = await this.workbooks.readSheet(workbookPath, sheetName);
    const stamp = snapshot.Stamp || "";
    const cacheHit = s.Items.length > 0 && s.LastUpdatedAt && s.SourceStamp &&
      s.SourceStamp === stamp &&
      String(s.WorkbookPath || "").toLowerCase() === String(workbookPath).toLowerCase() &&
      String(s.SheetName || "").toLowerCase() === String(sheetName).toLowerCase();
    if (cacheHit) return this.restoreFromCache(doc, s, workbookPath, sheetName);

    const firstImport = s.History.length === 0 && s.Items.length === 0;
    s.WorkbookPath = workbookPath;
    s.SheetName = sheetName;
    s.SourceStamp = stamp;
    const record = newUpdateRecord(firstImport, workbookPath, sheetName);
    const byName = new Map();
    for (const existing of s.Items) if (!byName.has(existing.Name)) byName.set(existing.Name, existing);
    const presentIds = new Set();
    for (const row of snapshot.Rows || []) {
      let item = byName.get(row.Name);
      if (!item) {
        item = newDataItem(row.Name, row.Value);
        s.Items.push(item);
        byName.set(row.Name, item);
        presentIds.add(item.Id);
        record.Changes.push({ DataId: item.Id, Name: item.Name, Kind: "added", OldValue: "", NewValue: row.Value });
        continue;
      }
      presentIds.add(item.Id);
      const wasMissing = item.Missing;
      const oldValue = item.Value || "";
      const newValue = row.Value || "";
      item.Missing = false;
      item.Value = newValue;
      if (wasMissing) {
        record.Changes.push({ DataId: item.Id, Name: item.Name, Kind: "restored", OldValue: oldValue, NewValue: newValue });
      } else if (oldValue !== newValue) {
        record.Changes.push({ DataId: item.Id, Name: item.Name, Kind: "changed", OldValue: oldValue, NewValue: newValue });
      }
    }
    for (const item of s.Items) {
      if (presentIds.has(item.Id) || item.Missing) continue;
      item.Missing = true;
      record.Changes.push({ DataId: item.Id, Name: item.Name, Kind: "deleted", OldValue: item.Value || "", NewValue: "" });
    }
    const applied = this.applyValuesToDocument(doc, s, true);
    record.ReferencesUpdated = applied.updated;
    record.ValuesUpdated = record.Changes.length;
    s.LastUpdatedAt = new Date();
    s.History.unshift(record);
    if (s.History.length > MAX_HISTORY) s.History.length = MAX_HISTORY;
    this.saveState(doc, s);
    return {
      Record: record, State: s, RowCount: (snapshot.Rows || []).length,
      UsedCache: false, Warnings: snapshot.Warnings || [],
      UsageCounts: applied.usageCounts, ReferenceColors: applied.referenceColors
    };
  }

  restoreFromCache(doc, state, workbookPath, sheetName) {
    const record = newUpdateRecord(false, workbookPath, sheetName);
    const applied = this.applyValuesToDocument(doc, state, true);
    record.ReferencesUpdated = applied.updated;
    record.ValuesUpdated = 0;
    state.LastUpdatedAt = new Date();
    state.History.unshift(record);
    if (state.History.length > MAX_HISTORY) state.History.length = MAX_HISTORY;
    this.saveState(doc, state);
    return {
      Record: record, State: state, RowCount: state.Items.length,
      UsedCache: true, Warnings: [],
      UsageCounts: applied.usageCounts, ReferenceColors: applied.referenceColors
    };
  }
}

export function displayBucket(colors, id) {
  return colors && colors[id] != null ? colors[id] : BLACK_ARGB;
}

export function displayColorFor(item, referenceColors) {
  if (item && item.FixedColorArgb != null) return Number(item.FixedColorArgb) | 0;
  if (item && referenceColors && referenceColors[item.Id] != null) return Number(referenceColors[item.Id]) | 0;
  return BLACK_ARGB;
}
