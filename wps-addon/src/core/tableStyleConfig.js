// Shared by the ribbon page, the settings dialog, and (via the same
// %APPDATA%\DataShuttle\table-style-config.json file) the Word add-in.

function normalizeFont(raw) {
  const source = raw && typeof raw === "object" ? raw : {};
  const chineseRaw = source.chinese != null ? source.chinese : source.name;
  const westernRaw = source.western != null ? source.western : (source.ascii != null ? source.ascii : null);
  const chinese = typeof chineseRaw === "string" && chineseRaw.trim() ? chineseRaw.trim() : null;
  const western = typeof westernRaw === "string" && westernRaw.trim() ? westernRaw.trim() : null;
  const size = Number(source.sizePt);
  const sizePt = isFinite(size) && size > 0 ? size : null;
  const bold = typeof source.bold === "boolean" ? source.bold : null;
  return { chinese, western, sizePt, bold };
}

const CELL_ALIGNMENTS = new Set([
  "left-top", "center-top", "right-top",
  "left-center", "center-center", "right-center",
  "left-bottom", "center-bottom", "right-bottom"
]);

export function normalizeTableStyleConfig(raw) {
  const source = raw && typeof raw === "object" ? raw : {};
  const height = Number(source.rowHeightCm);
  const rowHeightCm = isFinite(height) && height > 0 ? height : null;
  const alignment = String(source.cellAlignment || "").toLowerCase();
  const cellAlignment = CELL_ALIGNMENTS.has(alignment) ? alignment : null;
  const repeatHeader = typeof source.repeatHeader === "boolean" ? source.repeatHeader : null;
  const threeLineTable = typeof source.threeLineTable === "boolean" ? source.threeLineTable : null;
  return {
    rowHeightCm,
    cellAlignment,
    headerFont: normalizeFont(source.headerFont),
    bodyFont: normalizeFont(source.bodyFont),
    repeatHeader,
    threeLineTable
  };
}

export function emptyTableStyleConfig() {
  return normalizeTableStyleConfig({});
}

export function hasAnyTableStyleConfig(config) {
  if (!config) return false;
  const fontSet = font => !!font && (!!font.chinese || !!font.western ||
    (font.sizePt != null && font.sizePt > 0) || typeof font.bold === "boolean");
  return config.rowHeightCm != null || !!config.cellAlignment ||
    typeof config.repeatHeader === "boolean" || typeof config.threeLineTable === "boolean" ||
    fontSet(config.headerFont) || fontSet(config.bodyFont);
}

export function tableStyleConfigPath(app) {
  try {
    const base = String(app.Env.GetAppDataPath());
    return base.replace(/[\\/]+$/, "") + "\\DataShuttle\\table-style-config.json";
  } catch (e) {
    return "";
  }
}

function ensureDirectory(app, directory) {
  try {
    const fs = app.FileSystem;
    if (typeof fs.Exists === "function" && fs.Exists(directory)) return true;
    if (typeof fs.Mkdir === "function") fs.Mkdir(directory);
    else if (typeof fs.mkdirSync === "function") fs.mkdirSync(directory);
    return true;
  } catch (e) {
    return false;
  }
}

export function loadTableStyleConfig(app) {
  try {
    const fs = app.FileSystem;
    const path = tableStyleConfigPath(app);
    if (!path || !fs) return emptyTableStyleConfig();
    if (typeof fs.Exists === "function" && !fs.Exists(path)) return emptyTableStyleConfig();
    let raw;
    if (typeof fs.ReadFile === "function") raw = fs.ReadFile(path);
    else if (typeof fs.readFileString === "function") raw = fs.readFileString(path);
    else return emptyTableStyleConfig();
    let text = raw;
    if (raw && typeof raw !== "string") {
      if (raw instanceof ArrayBuffer) text = new TextDecoder("utf-8").decode(new Uint8Array(raw));
      else text = String(raw);
    }
    if (!text || !String(text).trim()) return emptyTableStyleConfig();
    return normalizeTableStyleConfig(JSON.parse(String(text)));
  } catch (e) {
    return emptyTableStyleConfig();
  }
}

export function saveTableStyleConfig(app, config) {
  try {
    const fs = app.FileSystem;
    const path = tableStyleConfigPath(app);
    if (!path || !fs) return false;
    const directory = path.slice(0, path.lastIndexOf("\\"));
    ensureDirectory(app, directory);
    const text = JSON.stringify(normalizeTableStyleConfig(config), null, 2);
    let result;
    if (typeof fs.WriteFile === "function") result = fs.WriteFile(path, text);
    else if (typeof fs.writeFileString === "function") result = fs.writeFileString(path, text);
    else return false;
    return result !== false;
  } catch (e) {
    return false;
  }
}
