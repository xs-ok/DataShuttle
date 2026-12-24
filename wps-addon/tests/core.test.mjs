import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import * as XLSX from "xlsx";
import {
  decodeState, encodeState, serializeState, deserializeState, splitStateChunks
} from "../src/core/codec.js";
import { readRowsFromBytes, readSheetNamesFromBytes, bytesFingerprint } from "../src/core/workbook.js";
import { DataShuttleEngine, HIGHLIGHT_ARGB } from "../src/core/engine.js";
import { argb, argbToRgb, rgbToOle } from "../src/core/model.js";
import {
  emptyTableStyleConfig, hasAnyTableStyleConfig, normalizeTableStyleConfig, tableStyleConfigPath
} from "../src/core/tableStyleConfig.js";

test("state codec preserves the Word add-in JSON wire format", () => {
  const state = {
    SchemaVersion: 1, WorkbookPath: "D:\\demo\\book.xlsx", SheetName: "引用数据",
    SourceStamp: "123:456", LastUpdatedAt: new Date(1798083000000),
    Items: [{ Id: "abc123", Name: "数量", Value: "10", Missing: false, FixedColorArgb: -4189644 }],
    History: [{
      Id: "rec1", Time: new Date(1798083000000), WorkbookPath: "D:\\demo\\book.xlsx",
      WorkbookName: "book.xlsx", SheetName: "引用数据", IsImport: true,
      ValuesUpdated: 0, ReferencesUpdated: 3,
      Changes: [{ DataId: "abc123", Name: "数量", Kind: "added", OldValue: "", NewValue: "10" }]
    }]
  };
  const json = serializeState(state);
  assert.match(json, /"LastUpdatedAt":"\/Date\(1798083000000\)\/"/);
  assert.match(json, /"FixedColorArgb":-4189644/);
  const decoded = decodeState(encodeState(state));
  assert.equal(serializeState(decoded), json);
  assert.ok(decoded.LastUpdatedAt instanceof Date);
  assert.equal(decoded.Items[0].Value, "10");
  const chunks = splitStateChunks(encodeState(state));
  assert.ok(chunks.every(c => c.length <= 30000));
});

test("SheetJS reader gets cached formula results and formatted text", () => {
  const ws = {
    A1: { t: "s", v: "数量" }, B1: { t: "n", v: 10, z: "General" },
    A2: { t: "s", v: "单价" }, B2: { t: "n", v: 1234.5, z: "¥#,##0.00" },
    A3: { t: "s", v: "折扣率" }, B3: { t: "n", v: 0.1, z: "0%" },
    A4: { t: "s", v: "合计" }, B4: { t: "n", v: 1234.5, z: "¥#,##0.00", f: "B2*B1" },
    A5: { t: "s", v: "日期" }, B5: { t: "n", v: 46310, z: "yyyy年m月d日" },
    "!ref": "A1:B5"
  };
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "引用数据");
  const bytes = new Uint8Array(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  assert.deepEqual(readSheetNamesFromBytes(bytes), ["引用数据"]);
  const snap = readRowsFromBytes(bytes, "引用数据");
  assert.deepEqual(snap.Rows.map(r => r.Value), ["10", "¥1,234.50", "10%", "¥1,234.50", "2026年10月15日"]);
  assert.equal(bytesFingerprint(bytes), bytesFingerprint(bytes));
});

test("workbook validation skips whitespace names and duplicates like the Word reader", () => {
  const ws = {
    A1: { t: "s", v: "数量" }, B1: { t: "n", v: 10 },
    A2: { t: "s", v: "带 空格" }, B2: { t: "n", v: 2 },
    A3: { t: "s", v: "数量" }, B3: { t: "n", v: 3 },
    A4: { t: "s", v: "单价" }, B4: { t: "n", v: 11 },
    "!ref": "A1:B4"
  };
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "数据");
  const bytes = new Uint8Array(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  const snap = readRowsFromBytes(bytes, "数据");
  assert.deepEqual(snap.Rows, [{ RowNumber: 1, Name: "数量", Value: "10" }, { RowNumber: 4, Name: "单价", Value: "11" }]);
  assert.equal(snap.Warnings.length, 2);
});

test("table style configuration normalizes partial values and shares the Word config path", () => {
  const config = normalizeTableStyleConfig({
    rowHeightCm: 0.6, cellAlignment: "CENTER-CENTER",
    headerFont: { chinese: " 微软雅黑 ", western: "Arial", sizePt: 12, bold: true },
    bodyFont: { chinese: "", western: "", sizePt: -1, bold: null },
    repeatHeader: false, threeLineTable: true
  });
  assert.equal(config.rowHeightCm, 0.6);
  assert.equal(config.cellAlignment, "center-center");
  assert.equal(config.headerFont.chinese, "微软雅黑");
  assert.equal(config.headerFont.western, "Arial");
  assert.equal(config.headerFont.sizePt, 12);
  assert.equal(config.headerFont.bold, true);
  assert.equal(config.bodyFont.chinese, null);
  assert.equal(config.bodyFont.western, null);
  assert.equal(config.bodyFont.sizePt, null);
  assert.equal(config.repeatHeader, false);
  assert.equal(config.threeLineTable, true);
  assert.equal(hasAnyTableStyleConfig(config), true);
  assert.equal(hasAnyTableStyleConfig(emptyTableStyleConfig()), false);
  const path = tableStyleConfigPath({ Env: { GetAppDataPath: () => "C:\\Users\\test\\AppData\\Roaming" } });
  assert.equal(path, "C:\\Users\\test\\AppData\\Roaming\\DataShuttle\\table-style-config.json");
});

class FakeFont {
  constructor() { this.Bold = 0; this.Italic = 0; this.Name = "Microsoft YaHei UI"; this.Size = 10; this.Underline = 0; this.Color = 0; }
}
class FakeRange {
  constructor(doc, start, end, text) {
    this.doc = doc; this.Start = start; this.End = end; this._text = text || ""; this.Font = new FakeFont(); this.HighlightColorIndex = 0;
  }
  get Text() { return this._text; }
  set Text(value) { this._text = String(value ?? ""); this.End = this.Start + this._text.length; }
  Select() { this.doc.selectionRange = this; }
}
class FakeVariables {
  constructor() { this.list = []; }
  get Count() { return this.list.length; }
  Item(index) {
    if (typeof index === "number") return this.list[index - 1] || null;
    return this.list.find(v => v.Name.toLowerCase() === String(index).toLowerCase()) || null;
  }
  Add(name, value) {
    if (this.Item(name)) throw new Error("duplicate variable");
    this.list.push({ Name: name, Value: String(value), Delete() { const i = this._vars.list.indexOf(this); if (i >= 0) this._vars.list.splice(i, 1); } });
    this.list[this.list.length - 1]._vars = this;
  }
}
class FakeControls {
  constructor(doc) { this.doc = doc; this.list = []; }
  get Count() { return this.list.length; }
  Item(i) { return this.list[i - 1] || null; }
  Add(type, range) {
    const start = range ? Number(range.Start) : 0;
    const control = { Tag: "", Title: "", Range: new FakeRange(this.doc, start, start, "") };
    this.list.push(control);
    return control;
  }
}
class FakeDoc {
  constructor() {
    this.Variables = new FakeVariables();
    this.ContentControls = new FakeControls(this);
    this.Fields = { Count: 0, Item() { return null; } };
    this.SaveFormat = 12; this.Name = "test.docx"; this.FullName = "D:\\test.docx";
    this.selectionRange = new FakeRange(this, 0, 0, "");
  }
  Range(start, end) { return new FakeRange(this, start, end, ""); }
}

test("engine updates content controls, history, usage and fixed colours", async () => {
  const doc = new FakeDoc();
  const app = { ActiveDocument: doc, get Selection() { return { Range: doc.selectionRange }; }, Enum: { WdContentControlType: { wdContentControlRichText: 0 } } };
  const snapshots = {
    "1": { SheetName: "引用数据", Rows: [{ Name: "数量", Value: "10" }, { Name: "单价", Value: "100" }, { Name: "金额", Value: "1000" }], Warnings: [], Stamp: "stamp1" },
    "2": { SheetName: "引用数据", Rows: [{ Name: "数量", Value: "12" }, { Name: "单价", Value: "100" }, { Name: "金额", Value: "1200" }], Warnings: [], Stamp: "stamp2" }
  };
  const workbooks = { async readSheet(path, sheet) { return snapshots[path]; } };
  const engine = new DataShuttleEngine(app, workbooks);
  const first = await engine.updateData(doc, "1", "引用数据", null);
  assert.equal(first.Record.IsImport, true);
  assert.equal(first.State.Items.length, 3);
  assert.equal(doc.Variables.Item("DSM_STATE_0000").Value.length > 0, true);
  const qty = first.State.Items.find(i => i.Name === "数量");
  const price = first.State.Items.find(i => i.Name === "单价");
  doc.selectionRange = doc.Range(0, 0);
  engine.insertAtSelection(doc, first.State, qty.Id);
  doc.selectionRange = doc.Range(20, 20);
  engine.insertAtSelection(doc, first.State, price.Id);
  assert.equal(doc.ContentControls.Count, 2);
  assert.equal(engine.applyValuesToDocument(doc, first.State, false).usageCounts[qty.Id], 1);
  const red = argb(192, 18, 52);
  engine.setFixedColor(doc, first.State, qty.Id, red);
  const qtyRef = engine.collectReferences(doc).find(r => r.dataId === qty.Id);
  assert.equal(qtyRef.control.Range.Font.Color, rgbToOle(argbToRgb(red)));
  const second = await engine.updateData(doc, "2", "引用数据", first.State);
  assert.equal(second.UsedCache, false);
  assert.equal(second.State.Items.find(i => i.Name === "数量").Value, "12");
  assert.equal(engine.collectReferences(doc).find(r => r.dataId === qty.Id).control.Range.Text, "12");
  assert.equal(engine.collectReferences(doc).find(r => r.dataId === price.Id).control.Range.Text, "100");
  assert.equal(second.State.History.length, 2);
  engine.highlight(doc, second.State);
  assert.equal(engine.collectReferences(doc).find(r => r.dataId === qty.Id).control.Range.Font.Color, rgbToOle(argbToRgb(red)));
  assert.equal(engine.collectReferences(doc).find(r => r.dataId === price.Id).control.Range.Font.Color,
    rgbToOle(argbToRgb(HIGHLIGHT_ARGB)));
});
