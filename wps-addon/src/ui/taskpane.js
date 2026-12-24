import { DataShuttleEngine, ShuttleError, HIGHLIGHT_ARGB, BLACK_ARGB } from "../core/engine.js";
import { WpsWorkbookService } from "../wps/workbookService.js";
import {
  argb, argbToHex, argbToRgb, basename, findItem, formatTime, hexToArgb, newDocumentState
} from "../core/model.js";

const app = window.Application || window.wps;
const workbooks = new WpsWorkbookService(app);
const engine = new DataShuttleEngine(app, workbooks);

const themeColors = ["#ffffff", "#000000", "#e7e6e6", "#44546a", "#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
const standardColors = ["#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050", "#00b0f0", "#0070c0", "#002060", "#7030a0"];
const tintMixes = [0, 0.18, 0.36, 0.54, 0.72, 0.88];

let state = newDocumentState();
let sheetNames = [];
let counts = {};
let referenceColors = {};
let activeTab = "data";
let selectedId = null;
let searchText = "";
let busy = false;
let activeDocKey = "";
let lastCommandId = "";
let lastOrdinals = {};
let colorClickTimer = null;
let pendingColorId = null;
let colorClickSuppressedUntil = 0;
let paletteElement = null;
let paletteItemId = null;
let paletteOtherInput = null;

const $ = id => document.getElementById(id);
const esc = value => String(value == null ? "" : value)
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
  .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
const el = {};

function cacheElements() {
  for (const id of ["lastUpdated", "workbookName", "btnChoose", "sheetSelect", "btnUpdate",
    "tabData", "tabHistory", "dataCount", "historyCount", "dataPage", "historyPage",
    "searchInput", "summaryLabel", "btnHighlight", "btnBlack", "dataList", "dataEmpty",
    "dataEmptyTitle", "dataEmptyBody", "historyList", "historyEmpty", "statusBanner"]) {
    el[id] = $(id);
  }
}

function docKey(doc) {
  if (!doc) return "";
  try { return String(doc.FullName || doc.Name || "document"); } catch (e) { return "document"; }
}

function setStatus(text, error) {
  const message = text == null ? "" : String(text);
  if (!message) {
    el.statusBanner.classList.add("hidden");
    el.statusBanner.textContent = "";
    el.statusBanner.classList.remove("error");
    return;
  }
  el.statusBanner.textContent = message;
  el.statusBanner.classList.toggle("error", !!error);
  el.statusBanner.classList.remove("hidden");
}

function showError(error) {
  const message = error && error.message ? error.message : String(error || "操作未能完成。");
  setStatus(message, true);
}

function currentDisplayColor(item) {
  if (!item) return BLACK_ARGB;
  if (item.FixedColorArgb != null) return Number(item.FixedColorArgb) | 0;
  return referenceColors[item.Id] != null ? Number(referenceColors[item.Id]) | 0 : BLACK_ARGB;
}

function samePath(a, b) {
  return String(a || "").toLowerCase() === String(b || "").toLowerCase();
}

async function reloadAll(options) {
  const opts = options || {};
  if (!app) {
    state = newDocumentState();
    sheetNames = [];
    counts = {};
    referenceColors = {};
    renderAll();
    setStatus("当前环境未提供WPS对象，请在WPS文字加载项中打开本页面。", true);
    return;
  }
  const doc = app.ActiveDocument;
  if (!doc) {
    activeDocKey = "";
    state = newDocumentState();
    sheetNames = [];
    counts = {};
    referenceColors = {};
    selectedId = null;
    lastOrdinals = {};
    renderAll();
    return;
  }
  activeDocKey = docKey(doc);
  try {
    state = engine.loadState(doc);
    const scan = engine.applyValuesToDocument(doc, state, false);
    counts = scan.usageCounts || {};
    referenceColors = scan.referenceColors || {};
  } catch (e) {
    showError(e);
  }
  sheetNames = [];
  if (state.WorkbookPath) {
    try { sheetNames = await workbooks.getSheetNames(state.WorkbookPath); }
    catch (e) { sheetNames = []; }
  }
  if (selectedId && !findItem(state, selectedId)) selectedId = null;
  if (!opts.keepStatus) setStatus("", false);
  renderAll();
  if (opts.scrollSelected) scrollSelectedIntoView();
}

function sheetOptionsHtml() {
  const names = sheetNames.slice();
  if (state.SheetName && !names.some(n => n.toLowerCase() === String(state.SheetName).toLowerCase())) {
    names.unshift(state.SheetName);
  }
  if (names.length === 0) {
    const label = state.WorkbookPath ? "请选择工作表" : "请先选择工作簿";
    return `<option value="">${esc(label)}</option>`;
  }
  return names.map(name => {
    const selected = state.SheetName && name.toLowerCase() === String(state.SheetName).toLowerCase();
    const suffix = name === state.SheetName && !sheetNames.some(n => n.toLowerCase() === name.toLowerCase()) ? "（当前）" : "";
    return `<option value="${esc(name)}"${selected ? " selected" : ""}>${esc(name + suffix)}</option>`;
  }).join("");
}

function renderAll() {
  const doc = app && app.ActiveDocument;
  el.lastUpdated.textContent = state.LastUpdatedAt ? "上次更新 " + formatTime(state.LastUpdatedAt).slice(5, 16) : "尚未更新";
  el.workbookName.textContent = state.WorkbookPath ? basename(state.WorkbookPath) : "尚未选择工作簿";
  el.workbookName.title = state.WorkbookPath || "";
  el.sheetSelect.innerHTML = sheetOptionsHtml();
  if (state.SheetName) el.sheetSelect.value = state.SheetName;
  el.sheetSelect.disabled = !doc || !state.WorkbookPath;
  el.btnChoose.disabled = !doc || busy;
  el.btnUpdate.disabled = !doc || busy;
  el.btnUpdate.textContent = busy ? "正在处理…" : "更新数据";
  el.dataCount.textContent = String((state.Items || []).length);
  el.historyCount.textContent = String((state.History || []).length);
  el.tabData.classList.toggle("active", activeTab === "data");
  el.tabHistory.classList.toggle("active", activeTab === "history");
  el.dataPage.classList.toggle("hidden", activeTab !== "data");
  el.historyPage.classList.toggle("hidden", activeTab !== "history");
  el.btnHighlight.disabled = !doc || busy || (state.Items || []).length === 0;
  el.btnBlack.disabled = !doc || busy || (state.Items || []).length === 0;
  renderData();
  renderHistory();
}

function filteredItems() {
  const needle = searchText.trim().toLowerCase();
  return (state.Items || []).filter(item => {
    if (!needle) return true;
    return String(item.Name || "").toLowerCase().includes(needle) ||
      String(item.Value || "").toLowerCase().includes(needle);
  });
}

function cardHtml(item) {
  const count = Number(counts[item.Id] || 0);
  const color = currentDisplayColor(item);
  const selected = item.Id === selectedId;
  const missing = !!item.Missing;
  const empty = !item.Value;
  const subClass = missing ? "card-sub warning-sub" : (count > 0 ? "card-sub" : "card-sub muted-sub");
  const sub = missing ? "已删除 · 保留旧值" : (count > 0 ? "使用 " + count + " 次" : "尚未使用");
  return `<div class="data-card${selected ? " selected" : ""}" data-id="${esc(item.Id)}" role="listitem" tabindex="0">
    <div class="card-zone zone-name">
      <div class="card-name" title="${esc(item.Name)}">${esc(item.Name)}</div>
      <div class="${subClass}" title="${esc(sub)}">${esc(sub)}</div>
    </div>
    <span class="zone-divider"></span>
    <div class="card-zone zone-value">
      <div class="card-value${empty ? " empty-value" : ""}${selected ? " selected-value" : ""}" title="${esc(item.Value)}">${esc(empty ? "（空）" : item.Value)}</div>
      <div class="card-sub value-hint muted-sub">双击插入</div>
    </div>
    <span class="zone-divider"></span>
    <div class="card-zone zone-color">
      <button type="button" class="color-button" data-id="${esc(item.Id)}" title="单击应用当前字体颜色并固定；双击打开色盘" aria-label="字体颜色">
        <span class="color-letter">A</span>
        <span class="color-bar" style="background:${argbToHex(color)}"></span>
      </button>
    </div>
  </div>`;
}

function countReferences() {
  return Object.values(counts).reduce((sum, n) => sum + Number(n || 0), 0);
}

function renderData() {
  const items = filteredItems();
  el.summaryLabel.textContent = "共 " + (state.Items || []).length + " 项 · " + countReferences() + " 处引用";
  el.dataList.innerHTML = items.map(cardHtml).join("");
  if (!app || !app.ActiveDocument) {
    el.dataList.classList.add("hidden");
    el.dataEmpty.classList.remove("hidden");
    el.dataEmptyTitle.textContent = "请先打开文档";
    el.dataEmptyBody.textContent = "在WPS文字中打开文档后，再选择Excel工作簿并更新数据。";
  } else if ((state.Items || []).length === 0) {
    el.dataList.classList.add("hidden");
    el.dataEmpty.classList.remove("hidden");
    el.dataEmptyTitle.textContent = "还没有数据";
    el.dataEmptyBody.textContent = "选择Excel工作簿并点击“更新数据”，读取的数据名称和数值会显示在这里。";
  } else if (items.length === 0) {
    el.dataList.classList.add("hidden");
    el.dataEmpty.classList.remove("hidden");
    el.dataEmptyTitle.textContent = "没有匹配的数据";
    el.dataEmptyBody.textContent = "换个关键词再试，或者清空搜索框查看全部数据卡片。";
  } else {
    el.dataList.classList.remove("hidden");
    el.dataEmpty.classList.add("hidden");
  }
}

function changeLabel(kind) {
  if (kind === "added") return "新增";
  if (kind === "deleted") return "删除";
  if (kind === "restored") return "恢复";
  if (kind === "changed") return "变更";
  return "信息";
}

function historyHtml() {
  const records = state.History || [];
  if (records.length === 0) {
    return `<div class="empty-state" id="historyEmpty">
      <span class="empty-glyph">◷</span><strong>还没有更新记录</strong>
      <p>完成一次导入或更新后，可以在这里核对每项数据发生了什么变化。</p></div>`;
  }
  return records.map(record => {
    const changes = record.Changes || [];
    const tag = record.IsImport ? "首次导入" : "更新";
    let summary;
    if (record.IsImport) summary = "导入 " + changes.length + " 项数据 · 更新 " + (record.ReferencesUpdated || 0) + " 处引用";
    else if (changes.length === 0) summary = "本次没有数据变化 · 更新 " + (record.ReferencesUpdated || 0) + " 处引用";
    else summary = "共 " + changes.length + " 项变化 · 更新 " + (record.ReferencesUpdated || 0) + " 处引用";
    const source = "来源：" + (record.WorkbookName || "") + " · " + (record.SheetName || "");
    const changeHtml = changes.map(change => {
      const oldText = change.OldValue || "（空）";
      let newText;
      if (change.Kind === "deleted") newText = "已从Excel删除";
      else newText = change.NewValue || "（空）";
      return `<div class="history-change ${esc(change.Kind || "")}" data-id="${esc(change.DataId)}">
        <div class="change-top"><span class="change-kind">${esc(changeLabel(change.Kind))}</span><span class="change-name">${esc(change.Name)}</span></div>
        <div class="change-values">${esc(oldText + "　→　" + newText)}</div>
      </div>`;
    }).join("");
    return `<div class="history-group">
      <div class="history-group-head"><span class="history-time">${esc(formatTime(record.Time))}</span>
        <span class="history-tag ${record.IsImport ? "import" : "update"}">${tag}</span></div>
      <div class="history-summary">${esc(summary)}</div>
      <div class="history-source">${esc(source)}</div>
      <div class="history-group-rule"></div>
      ${changeHtml}
    </div>`;
  }).join("");
}

function renderHistory() {
  el.historyList.innerHTML = historyHtml();
}

function scrollSelectedIntoView() {
  if (!selectedId) return;
  try {
    const node = el.dataList.querySelector(`.data-card[data-id="${cssEscape(selectedId)}"]`);
    if (node && node.scrollIntoView) node.scrollIntoView({ block: "nearest" });
  } catch (e) { /* best effort */ }
}

function cssEscape(value) {
  if (window.CSS && typeof window.CSS.escape === "function") return window.CSS.escape(value);
  return String(value).replace(/["\\]/g, "\\$&");
}

function switchTab(tab) {
  activeTab = tab === "history" ? "history" : "data";
  renderAll();
}

function runWithDocumentRepaint(action) {
  try { app.ScreenUpdating = false; } catch (e) { /* ignore */ }
  try { return action(); }
  finally {
    try { app.ScreenRefresh(); } catch (e) { /* ignore */ }
    try { app.ScreenUpdating = true; } catch (e) { /* ignore */ }
    try {
      if (app.ActiveWindow && typeof app.ActiveWindow.Activate === "function") app.ActiveWindow.Activate();
    } catch (e) { /* ignore */ }
    try {
      if (app.ActiveWindow && typeof app.ActiveWindow.SetFocus === "function") app.ActiveWindow.SetFocus();
    } catch (e) { /* ignore */ }
    try {
      if (app.ActiveDocument && typeof app.ActiveDocument.Activate === "function") app.ActiveDocument.Activate();
    } catch (e) { /* ignore */ }
    try {
      const view = app.ActiveWindow && app.ActiveWindow.View;
      if (view && typeof view.Refresh === "function") view.Refresh();
    } catch (e) { /* ignore */ }
    try {
      if (app.ActiveWindow && typeof app.ActiveWindow.ScreenRefresh === "function") app.ActiveWindow.ScreenRefresh();
    } catch (e) { /* ignore */ }
    try {
      if (app.ActiveDocument && typeof app.ActiveDocument.Repaginate === "function") app.ActiveDocument.Repaginate();
    } catch (e) { /* ignore */ }
  }
}

async function settle(action, option) {
  if (busy) return;
  if (!app || !app.ActiveDocument) {
    showError(new ShuttleError("请先打开一个WPS文字文档。"));
    return;
  }
  busy = true;
  renderAll();
  try {
    await action();
  } catch (e) {
    showError(e);
  } finally {
    busy = false;
    renderAll();
  }
}

async function chooseWorkbook() {
  await settle(async () => {
    const doc = app.ActiveDocument;
    const path = await workbooks.chooseWorkbook();
    if (!path) return;
    const names = await workbooks.getSheetNames(path);
    state = engine.loadState(doc);
    state.WorkbookPath = path;
    if (!names.includes(state.SheetName)) state.SheetName = names[0] || "";
    engine.saveState(doc, state);
    await reloadAll({ keepStatus: true });
    if (state.SheetName) {
      setStatus("已选择“" + basename(path) + "”，默认使用第一张工作表“" + state.SheetName + "”。可切换工作表，然后点击“更新数据”。", false);
    } else {
      setStatus("已选择“" + basename(path) + "”，但这个工作簿中没有可用的工作表。", true);
    }
  });
}

async function changeSheet(sheetName) {
  await settle(async () => {
    if (!sheetName) return;
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    if (state.SheetName === sheetName) return;
    state.SheetName = sheetName;
    engine.saveState(doc, state);
    await reloadAll({ keepStatus: true });
    setStatus("已选择工作表“" + sheetName + "”。点击“更新数据”导入或刷新文档。", false);
  });
}

async function cycleSheet() {
  await settle(async () => {
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    if (!state.WorkbookPath) throw new ShuttleError("请先选择Excel工作簿。");
    const names = await workbooks.getSheetNames(state.WorkbookPath);
    if (!names.length) throw new ShuttleError("这个工作簿中没有可用的工作表。");
    let index = names.findIndex(n => n.toLowerCase() === String(state.SheetName || "").toLowerCase());
    index = (index + 1) % names.length;
    const next = names[index];
    const changed = next !== state.SheetName;
    if (changed) {
      state.SheetName = next;
      engine.saveState(doc, state);
    }
    await reloadAll({ keepStatus: true });
    setStatus(changed ? "已切换到工作表“" + next + "”。点击“更新数据”导入或刷新文档。"
      : "当前工作簿只有一张工作表：“" + next + "”。", false);
  });
}

function updateMessage(result) {
  const record = result.Record;
  let message;
  if (record.IsImport) message = "首次导入完成：共 " + result.RowCount + " 项数据。";
  else if (!record.Changes.length) {
    if (record.ReferencesUpdated > 0) message = "更新完成：数据没有变化，恢复了 " + record.ReferencesUpdated + " 处引用。";
    else if (result.UsedCache) message = "更新完成：工作簿文件未变化，文档引用均为最新。";
    else message = "更新完成：数据没有变化。";
  } else {
    message = "更新完成：" + record.Changes.length + " 项变化，" + record.ReferencesUpdated + " 处引用已刷新。";
  }
  if (result.Warnings && result.Warnings.length) message += " " + result.Warnings.join(" ");
  return message;
}

async function runUpdate() {
  await settle(async () => {
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    if (!state.WorkbookPath) throw new ShuttleError("请先点击“选择Excel”，选择数据所在的工作簿。");
    if (!state.SheetName) throw new ShuttleError("请先在数据窗格的“工作表”选择器中选定工作表，或点击“切换Sheet”。");
    setStatus("正在读取Excel并更新文档，请稍候…", false);
    const result = await engine.updateData(doc, state.WorkbookPath, state.SheetName, state);
    await reloadAll({ keepStatus: true });
    activeTab = "history";
    renderAll();
    setStatus(updateMessage(result), false);
  });
}

async function runHighlight() {
  await settle(async () => {
    if (await tryExecuteColorInRibbon("highlight")) return;
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    let count = 0;
    runWithDocumentRepaint(() => { count = engine.highlight(doc, state); });
    await reloadAll({ keepStatus: true });
    setStatus(count === 0
      ? "文档中还没有可突出显示的引用。请先从数据窗格插入引用。"
      : "已突出显示 " + count + " 处引用。手动填写的内容不受影响；设置了固定颜色的数据保持自己的颜色。", false);
  });
}

async function runBlack() {
  await settle(async () => {
    if (await tryExecuteColorInRibbon("black")) return;
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    let count = 0;
    runWithDocumentRepaint(() => { count = engine.makeBlack(doc, state); });
    await reloadAll({ keepStatus: true });
    setStatus(count === 0
      ? "文档中还没有可恢复为黑色的引用。"
      : "已将 " + count + " 处引用恢复为黑色，与Excel的关联仍然保留。固定颜色的数据不受影响。", false);
  });
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function collectRibbonBrowsers() {
  const result = [];
  const seen = new Set();
  let self = null;
  let selfUrl = "";
  try { self = app.ThisBrowser; selfUrl = String(self.Url || ""); } catch (e) { /* ignore */ }
  const add = browser => {
    if (!browser) return;
    let name = "", url = "";
    try { name = String(browser.Name || ""); url = String(browser.Url || ""); } catch (e) { /* ignore */ }
    if (url && selfUrl && url === selfUrl) return;
    const key = name + "|" + url;
    if (seen.has(key)) return;
    seen.add(key);
    result.push(browser);
  };
  const addChildren = (browser, depth) => {
    if (!browser || depth > 3) return;
    let count = 0;
    try { count = Number(browser.Count) || 0; } catch (e) { count = 0; }
    for (let i = 1; i <= count; i++) {
      let child = null;
      try { child = browser.Item(i); } catch (e) { child = null; }
      if (!child) continue;
      add(child);
      addChildren(child, depth + 1);
    }
  };
  const addGroup = group => {
    if (!group) return;
    addChildren(group, 0);
  };
  try { addGroup(app.BrowserGroup); } catch (e) { /* ignore */ }
  // The ribbon page and task pane may live in sibling browsers rather than
  // directly under Application.BrowserGroup; walk the parent chain too.
  let cursor = self;
  for (let depth = 0; cursor && depth < 5; depth++) {
    try { addGroup(cursor.Group); } catch (e) { /* ignore */ }
    addChildren(cursor, 0);
    let parent = null;
    try { parent = cursor.Parent; } catch (e) { parent = null; }
    if (!parent) break;
    cursor = parent;
  }
  return result;
}

// WPS defers repainting while the task pane holds keyboard focus. If we run
// the colour change inside the ribbon page instead, WPS treats it like the
// ribbon button and the document updates immediately. PluginStorage carries
// the result back; the existing local path remains as a fallback.
async function tryExecuteColorInRibbon(kind) {
  if (!app || !app.PluginStorage) return false;
  const code = "window.__dsRunColorFromPane && window.__dsRunColorFromPane(" + JSON.stringify(kind) + ");";
  let browsers = [];
  try { browsers = collectRibbonBrowsers(); } catch (e) { browsers = []; }
  const started = Date.now();
  try { app.PluginStorage.removeItem("dsColorResult"); } catch (e) { /* ignore */ }
  let sent = 0;
  for (const browser of browsers) {
    try {
      if (typeof browser.ExecFunc === "function") {
        browser.ExecFunc(code);
        sent++;
      }
    } catch (e) { /* try other browsers */ }
  }
  if (!sent) return false;
  for (let i = 0; i < 10; i++) {
    await sleep(35);
    let raw = null;
    try { raw = app.PluginStorage.getItem("dsColorResult"); } catch (e) { break; }
    if (!raw) continue;
    let result = null;
    try { result = JSON.parse(raw); } catch (e) { continue; }
    if (!result || Number(result.time || 0) < started) continue;
    if (result.error) {
      setStatus(result.message || "操作未能完成。", true);
    } else {
      await reloadAll({ keepStatus: true });
      setStatus(result.message, false);
    }
    return true;
  }
  return false;
}

async function locateItem(id) {
  const doc = app.ActiveDocument;
  if (!doc) return;
  state = engine.loadState(doc);
  const item = findItem(state, id);
  if (!item) return;
  const result = engine.locateNext(doc, state, id, lastOrdinals[id] || 0);
  if (result.Found) {
    lastOrdinals[id] = result.Ordinal;
    selectedId = id;
    renderData();
    scrollSelectedIntoView();
    setStatus("已定位到“" + item.Name + "”的第 " + result.Ordinal + " / " + result.Total +
      " 处使用位置。继续双击名称可查看下一处。", false);
  } else {
    setStatus(result.Message || "这项数据在文档中没有使用位置。", false);
  }
}

async function insertItem(id) {
  await settle(async () => {
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    const item = findItem(state, id);
    if (!item) throw new ShuttleError("这项数据已不在当前文档的数据列表中，请先更新数据。");
    engine.insertAtSelection(doc, state, id);
    selectedId = id;
    await reloadAll({ keepStatus: true });
    setStatus("已插入“" + item.Name + "”。需要再次插入时，把光标移到下一处，再双击数据卡片中的数值。", false);
  });
}

async function applyFixedColor(id, colorArgb) {
  await settle(async () => {
    if (await trySetFixedColorInRibbon(id, colorArgb)) return;
    const doc = app.ActiveDocument;
    state = engine.loadState(doc);
    const item = findItem(state, id);
    if (!item) throw new ShuttleError("这项数据已不在当前文档的数据列表中，请先更新数据。");
    engine.setFixedColor(doc, state, id, colorArgb);
    await reloadAll({ keepStatus: true });
    if (colorArgb == null) setStatus("已为“" + item.Name + "”恢复自动字体颜色。", false);
    else setStatus("已为“" + item.Name + "”设置固定颜色。突出显示和一键黑色不会改变它。", false);
  });
}

async function trySetFixedColorInRibbon(id, colorArgb) {
  if (!app || !app.PluginStorage) return false;
  const normalized = colorArgb == null ? null : (Number(colorArgb) | 0);
  const code = "window.__dsSetFixedColorFromPane && window.__dsSetFixedColorFromPane(" +
    JSON.stringify(String(id)) + "," + (normalized == null ? "null" : JSON.stringify(normalized)) + ");";
  let browsers = [];
  try { browsers = collectRibbonBrowsers(); } catch (e) { browsers = []; }
  const started = Date.now();
  try { app.PluginStorage.removeItem("dsColorResult"); } catch (e) { /* ignore */ }
  let sent = 0;
  for (const browser of browsers) {
    try {
      if (typeof browser.ExecFunc === "function") {
        browser.ExecFunc(code);
        sent++;
      }
    } catch (e) { /* try other browsers */ }
  }
  if (!sent) return false;
  for (let i = 0; i < 10; i++) {
    await sleep(35);
    let raw = null;
    try { raw = app.PluginStorage.getItem("dsColorResult"); } catch (e) { break; }
    if (!raw) continue;
    let result = null;
    try { result = JSON.parse(raw); } catch (e) { continue; }
    if (!result || result.kind !== "fixed" || String(result.dataId) !== String(id) ||
        Number(result.time || 0) < started) continue;
    if (result.error) {
      setStatus(result.message || "操作未能完成。", true);
    } else {
      await reloadAll({ keepStatus: true });
      setStatus(result.message, false);
    }
    return true;
  }
  return false;
}

function clearPendingColorClick() {
  if (colorClickTimer) clearTimeout(colorClickTimer);
  colorClickTimer = null;
  pendingColorId = null;
}

function scheduleColorClick(id) {
  if (Date.now() < colorClickSuppressedUntil) return;
  clearTimeout(colorClickTimer);
  pendingColorId = id;
  colorClickTimer = setTimeout(() => {
    const target = pendingColorId;
    colorClickTimer = null;
    pendingColorId = null;
    if (target) applyFixedColor(target, currentDisplayColor(findItem(state, target)));
  }, 300);
}

function tintColor(baseHex, mix) {
  const c = argbToRgb(hexToArgb(baseHex));
  const t = x => Math.round(x + (255 - x) * mix);
  return "rgb(" + t(c.r) + "," + t(c.g) + "," + t(c.b) + ")";
}

function closePalette() {
  if (paletteElement && paletteElement.parentNode) paletteElement.parentNode.removeChild(paletteElement);
  paletteElement = null;
  paletteItemId = null;
  paletteOtherInput = null;
}

function openPalette(id, button) {
  closePalette();
  const item = findItem(state, id);
  if (!item) return;
  const current = currentDisplayColor(item);
  const root = document.createElement("div");
  root.className = "color-palette";
  root.setAttribute("role", "dialog");
  root.setAttribute("aria-label", "字体颜色");
  root.innerHTML = `<div class="palette-row palette-auto"><span class="palette-auto-swatch"></span><span>自动(A)</span></div>
    <div class="palette-title">主题颜色</div>
    <div class="palette-grid palette-theme"></div>
    <div class="palette-title">标准色</div>
    <div class="palette-grid palette-standard"></div>
    <div class="palette-row palette-other"><span class="palette-other-icon">◉</span><span>其他颜色(M)...</span></div>
    <input class="palette-color-input" type="color" value="${argbToHex(current)}" aria-hidden="true" tabindex="-1">`;
  const theme = root.querySelector(".palette-theme");
  themeColors.forEach(base => {
    tintMixes.forEach(mix => {
      const sw = document.createElement("button");
      sw.type = "button";
      sw.className = "palette-swatch";
      sw.style.background = tintColor(base, mix);
      sw.dataset.argb = String(hexToArgb(baseHexForTint(base, mix)));
      theme.appendChild(sw);
    });
  });
  // The swatches are laid out row-first: row 0 is the base row, then tint rows.
  // Reorder DOM columns into each theme color's tint column, matching Office.
  const swatches = Array.from(theme.children);
  theme.innerHTML = "";
  for (let row = 0; row < 6; row++) {
    for (let col = 0; col < 10; col++) theme.appendChild(swatches[col * 6 + row]);
  }
  const standard = root.querySelector(".palette-standard");
  for (const hex of standardColors) {
    const sw = document.createElement("button");
    sw.type = "button";
    sw.className = "palette-swatch";
    sw.style.background = hex;
    sw.dataset.argb = String(hexToArgb(hex));
    standard.appendChild(sw);
  }
  const colorInput = root.querySelector(".palette-color-input");
  root.addEventListener("click", event => {
    event.stopPropagation();
    const sw = event.target.closest(".palette-swatch");
    if (sw) {
      const chosen = Number(sw.dataset.argb) | 0;
      closePalette();
      applyFixedColor(id, chosen);
      return;
    }
    if (event.target.closest(".palette-auto")) {
      closePalette();
      applyFixedColor(id, null);
      return;
    }
    if (event.target.closest(".palette-other")) colorInput.click();
  });
  colorInput.addEventListener("change", () => {
    const chosen = hexToArgb(colorInput.value);
    closePalette();
    applyFixedColor(id, chosen);
  });
  document.body.appendChild(root);
  paletteElement = root;
  paletteItemId = id;
  paletteOtherInput = colorInput;
  const rect = button.getBoundingClientRect();
  const width = root.offsetWidth || 280;
  const height = root.offsetHeight || 330;
  let left = Math.min(rect.right - width, window.innerWidth - width - 8);
  left = Math.max(8, left);
  let top = rect.bottom + 4;
  if (top + height > window.innerHeight - 6) top = rect.top - height - 4;
  top = Math.max(6, Math.min(top, window.innerHeight - height - 6));
  root.style.left = left + "px";
  root.style.top = top + "px";
  colorClickSuppressedUntil = Date.now() + 500;
}

function baseHexForTint(base, mix) {
  const c = argbToRgb(hexToArgb(base));
  const t = x => Math.round(x + (255 - x) * mix);
  return "#" + [t(c.r), t(c.g), t(c.b)].map(x => x.toString(16).padStart(2, "0")).join("");
}

function selectHistoryTarget(id) {
  const item = findItem(state, id);
  if (!item) return;
  activeTab = "data";
  selectedId = id;
  searchText = "";
  el.searchInput.value = "";
  renderAll();
  scrollSelectedIntoView();
  setStatus("已定位到数据卡片“" + item.Name + "”。双击名称可查看它在文档中的使用位置。", false);
}

async function handleCommand(command) {
  const action = command && command.action;
  const payload = command && command.payload || {};
  if (action === "refresh") {
    await reloadAll({ keepStatus: true });
    if (payload.message) setStatus(payload.message, !!payload.error);
    return;
  }
  if (action === "showData") {
    activeTab = "data";
    await reloadAll({ keepStatus: true });
    return;
  }
  if (action === "showHistory") {
    activeTab = "history";
    await reloadAll({ keepStatus: true });
    return;
  }
  if (action === "chooseExcel") return chooseWorkbook();
  if (action === "update") return runUpdate();
  if (action === "cycleSheet") return cycleSheet();
  if (action === "highlight") return runHighlight();
  if (action === "black") return runBlack();
  if (action === "help") setStatus("提示：选择Excel工作簿后点击“更新数据”，双击数据名称定位引用，双击数值插入引用。", false);
}

async function pollRibbonCommand() {
  if (!app || busy) return;
  let raw = null;
  try { raw = app.PluginStorage.getItem("dsCommand"); } catch (e) { return; }
  if (!raw) return;
  let command;
  try { command = typeof raw === "string" ? JSON.parse(raw) : raw; } catch (e) { return; }
  if (!command || !command.id || command.id === lastCommandId) return;
  lastCommandId = command.id;
  if (command.time && Date.now() - Number(command.time) > 15000) return;
  try { await handleCommand(command); }
  catch (e) { showError(e); }
}

async function pollActiveDocument() {
  if (!app || busy) return;
  const doc = app.ActiveDocument;
  const key = docKey(doc);
  if (key !== activeDocKey) {
    activeDocKey = key;
    selectedId = null;
    lastOrdinals = {};
    await reloadAll({ keepStatus: false });
  }
}

function bindEvents() {
  el.btnChoose.addEventListener("click", () => { chooseWorkbook(); });
  el.btnUpdate.addEventListener("click", () => { runUpdate(); });
  el.sheetSelect.addEventListener("change", () => { changeSheet(el.sheetSelect.value); });
  el.tabData.addEventListener("click", () => { switchTab("data"); });
  el.tabHistory.addEventListener("click", () => { switchTab("history"); });
  el.btnHighlight.addEventListener("click", () => { runHighlight(); });
  el.btnBlack.addEventListener("click", () => { runBlack(); });
  el.searchInput.addEventListener("input", () => { searchText = el.searchInput.value || ""; renderData(); });
  el.dataList.addEventListener("click", event => {
    const colorButton = event.target.closest(".color-button");
    const card = event.target.closest(".data-card");
    if (!card) return;
    const id = card.dataset.id;
    if (colorButton) {
      event.preventDefault();
      scheduleColorClick(id);
      return;
    }
    if (selectedId !== id) {
      selectedId = id;
      renderData();
    }
  });
  el.dataList.addEventListener("dblclick", event => {
    const colorButton = event.target.closest(".color-button");
    if (colorButton) {
      event.preventDefault();
      event.stopPropagation();
      clearPendingColorClick();
      const card = colorButton.closest(".data-card");
      if (card) openPalette(card.dataset.id, colorButton);
      return;
    }
    const card = event.target.closest(".data-card");
    if (!card) return;
    event.preventDefault();
    if (event.target.closest(".zone-name")) locateItem(card.dataset.id);
    else if (event.target.closest(".zone-value")) insertItem(card.dataset.id);
  });
  el.historyList.addEventListener("click", event => {
    const row = event.target.closest(".history-change");
    if (row && row.dataset.id) selectHistoryTarget(row.dataset.id);
  });
  document.addEventListener("mousedown", event => {
    if (!paletteElement) return;
    if (paletteElement.contains(event.target)) return;
    if (event.target.closest && event.target.closest(".color-button")) return;
    closePalette();
  }, true);
  document.addEventListener("keydown", event => {
    if (event.key === "Escape" && paletteElement) closePalette();
  });
  window.addEventListener("resize", closePalette);
}

async function init() {
  cacheElements();
  bindEvents();
  if (!app) {
    renderAll();
    setStatus("当前环境未提供WPS对象，请在WPS文字加载项中打开本页面。", true);
    return;
  }
  await reloadAll({ keepStatus: true });
  setInterval(pollRibbonCommand, 160);
  setInterval(pollActiveDocument, 1100);
  await pollRibbonCommand();
}

if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", () => { init(); });
else init();
