export const STATE_PREFIX = "DSM_STATE_";
export const VALUE_PREFIX = "DSV_";
export const TAG_PREFIX = "DS:";
export const CHUNK_SIZE = 30000;
export const MAX_HISTORY = 60;
export const LEGACY_FIELD_TYPE = 64;
export const RICH_TEXT_CONTROL_TYPE = 0;

export function argb(r, g, b) {
  return ((255 << 24) | ((r & 255) << 16) | ((g & 255) << 8) | (b & 255)) | 0;
}

export function rgbToArgb(color) {
  return argb(color.r, color.g, color.b);
}

export function argbToRgb(value) {
  const n = Number(value) | 0;
  return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255 };
}

export function argbToHex(value) {
  const c = argbToRgb(value);
  return "#" + [c.r, c.g, c.b].map(x => x.toString(16).padStart(2, "0")).join("");
}

export function hexToArgb(hex) {
  const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || ""));
  if (!m) return argb(0, 0, 0);
  return argb(parseInt(m[1].slice(0, 2), 16), parseInt(m[1].slice(2, 4), 16), parseInt(m[1].slice(4, 6), 16));
}

export function rgbToOle(color) {
  return (color.r | (color.g << 8) | (color.b << 16)) >>> 0;
}

export function oleToArgb(value) {
  const n = Number(value);
  if (!Number.isFinite(n) || n < 0) return argb(0, 0, 0);
  const u = n >>> 0;
  return argb(u & 255, (u >>> 8) & 255, (u >>> 16) & 255);
}

export function newDocumentState() {
  return {
    SchemaVersion: 1,
    WorkbookPath: "",
    SheetName: "",
    SourceStamp: "",
    LastUpdatedAt: null,
    Items: [],
    History: []
  };
}

export function makeId() {
  if (globalThis.crypto && typeof globalThis.crypto.randomUUID === "function") {
    return globalThis.crypto.randomUUID().replace(/-/g, "");
  }
  let id = "";
  for (let i = 0; i < 32; i++) id += Math.floor(Math.random() * 16).toString(16);
  return id;
}

export function newDataItem(name, value) {
  return { Id: makeId(), Name: name || "", Value: value || "", Missing: false, FixedColorArgb: null };
}

export function newUpdateRecord(isImport, workbookPath, sheetName) {
  const now = new Date();
  return {
    Id: makeId(),
    Time: now,
    WorkbookPath: workbookPath || "",
    WorkbookName: basename(workbookPath),
    SheetName: sheetName || "",
    IsImport: !!isImport,
    ValuesUpdated: 0,
    ReferencesUpdated: 0,
    Changes: []
  };
}

export function basename(path) {
  const s = String(path || "");
  const i = Math.max(s.lastIndexOf("\\"), s.lastIndexOf("/"));
  return i >= 0 ? s.slice(i + 1) : s;
}

export function formatTime(date) {
  const d = date instanceof Date ? date : new Date(date || 0);
  const p = n => String(n).padStart(2, "0");
  return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) + " " +
    p(d.getHours()) + ":" + p(d.getMinutes()) + ":" + p(d.getSeconds());
}

export function findItem(state, id) {
  return (state && state.Items || []).find(x => x.Id === id) || null;
}

export function findItemByName(state, name) {
  return (state && state.Items || []).find(x => x.Name === name) || null;
}
