import pako from "pako";
import { CHUNK_SIZE, STATE_PREFIX, newDocumentState } from "./model.js";

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder("utf-8");
const DATE_RE = /^\/Date\((-?\d+)(?:[+-]\d{4})?\)\/$/;

export function toWireDate(value) {
  if (value == null || value === "") return null;
  const d = value instanceof Date ? value : new Date(typeof value === "string" && DATE_RE.test(value)
    ? Number(DATE_RE.exec(value)[1]) : value);
  if (Number.isNaN(d.getTime())) return null;
  return "/Date(" + d.getTime() + ")/";
}

export function fromWireDate(value) {
  if (value == null || value === "") return null;
  if (value instanceof Date) return new Date(value.getTime());
  if (typeof value === "string") {
    const m = DATE_RE.exec(value);
    if (m) return new Date(Number(m[1]));
    const d = new Date(value);
    return Number.isNaN(d.getTime()) ? null : d;
  }
  return null;
}

export function serializeState(state) {
  const src = state || newDocumentState();
  return JSON.stringify({
    SchemaVersion: src.SchemaVersion || 1,
    WorkbookPath: src.WorkbookPath || "",
    SheetName: src.SheetName || "",
    SourceStamp: src.SourceStamp || "",
    LastUpdatedAt: toWireDate(src.LastUpdatedAt),
    Items: (src.Items || []).map(item => ({
      Id: item.Id || "",
      Name: item.Name || "",
      Value: item.Value || "",
      Missing: !!item.Missing,
      FixedColorArgb: item.FixedColorArgb == null ? null : (Number(item.FixedColorArgb) | 0)
    })),
    History: (src.History || []).map(record => ({
      Id: record.Id || "",
      Time: toWireDate(record.Time),
      WorkbookPath: record.WorkbookPath || "",
      WorkbookName: record.WorkbookName || "",
      SheetName: record.SheetName || "",
      IsImport: !!record.IsImport,
      ValuesUpdated: Number(record.ValuesUpdated) || 0,
      ReferencesUpdated: Number(record.ReferencesUpdated) || 0,
      Changes: (record.Changes || []).map(change => ({
        DataId: change.DataId || "",
        Name: change.Name || "",
        Kind: change.Kind || "",
        OldValue: change.OldValue || "",
        NewValue: change.NewValue || ""
      }))
    }))
  });
}

export function deserializeState(json) {
  let raw;
  try { raw = JSON.parse(json || "{}"); } catch (e) { throw new Error("文档中的“数据穿梭”数据无法解析，可能已损坏。"); }
  const state = newDocumentState();
  state.SchemaVersion = Number(raw.SchemaVersion) || 1;
  state.WorkbookPath = raw.WorkbookPath || "";
  state.SheetName = raw.SheetName || "";
  state.SourceStamp = raw.SourceStamp || "";
  state.LastUpdatedAt = fromWireDate(raw.LastUpdatedAt);
  state.Items = Array.isArray(raw.Items) ? raw.Items.map(item => ({
    Id: item.Id || "",
    Name: item.Name || "",
    Value: item.Value || "",
    Missing: !!item.Missing,
    FixedColorArgb: item.FixedColorArgb == null ? null : (Number(item.FixedColorArgb) | 0)
  })) : [];
  state.History = Array.isArray(raw.History) ? raw.History.map(record => ({
    Id: record.Id || "",
    Time: fromWireDate(record.Time),
    WorkbookPath: record.WorkbookPath || "",
    WorkbookName: record.WorkbookName || "",
    SheetName: record.SheetName || "",
    IsImport: !!record.IsImport,
    ValuesUpdated: Number(record.ValuesUpdated) || 0,
    ReferencesUpdated: Number(record.ReferencesUpdated) || 0,
    Changes: Array.isArray(record.Changes) ? record.Changes.map(change => ({
      DataId: change.DataId || "",
      Name: change.Name || "",
      Kind: change.Kind || "",
      OldValue: change.OldValue || "",
      NewValue: change.NewValue || ""
    })) : []
  })) : [];
  return state;
}

function bytesToBinary(bytes) {
  let out = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    out += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(bytes.length, i + step)));
  }
  return out;
}

export function bytesToBase64(bytes) {
  return btoa(bytesToBinary(bytes));
}

export function base64ToBytes(text) {
  const binary = atob(text || "");
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i);
  return out;
}

export function encodeState(state) {
  const json = serializeState(state);
  const compressed = pako.deflateRaw(textEncoder.encode(json));
  return bytesToBase64(compressed);
}

export function decodeState(encoded) {
  try {
    const json = textDecoder.decode(pako.inflateRaw(base64ToBytes(encoded || "")));
    return deserializeState(json);
  } catch (e) {
    throw new Error("文档中的“数据穿梭”数据无法解析，可能已损坏。");
  }
}

export function splitStateChunks(encoded) {
  const chunks = [];
  for (let i = 0; i < encoded.length; i += CHUNK_SIZE) chunks.push(encoded.slice(i, i + CHUNK_SIZE));
  if (chunks.length === 0) chunks.push("");
  return chunks;
}

export function stateVariableName(index) {
  return STATE_PREFIX + String(index).padStart(4, "0");
}
