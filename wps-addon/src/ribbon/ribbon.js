import { DataShuttleEngine } from "../core/engine.js";
import {
  hasAnyTableStyleConfig, loadTableStyleConfig
} from "../core/tableStyleConfig.js";

const baseApp = () => window.Application || window.wps;
let widthAppliedFor = "";

function addinBaseUrl() {
  const href = String(document.location.href || "").split("#")[0].split("?")[0];
  return href.slice(0, href.lastIndexOf("/"));
}

function showPane(tab, action) {
  const app = baseApp();
  let pane = null;
  try {
    const id = app.PluginStorage.getItem("dsPaneId");
    if (id) pane = app.GetTaskPane(id);
  } catch (e) { pane = null; }
  if (!pane) {
    const url = addinBaseUrl() + "/ui/taskpane.html";
    pane = app.CreateTaskPane(url);
    if (!pane) throw new Error("无法创建数据穿梭任务窗格。");
    try { app.PluginStorage.setItem("dsPaneId", pane.ID); } catch (e) { /* ignore */ }
  }
  try { pane.Visible = true; } catch (e) { /* ignore */ }
  try { pane.DockPosition = 2; } catch (e) { /* msoCTPDockPositionRight */ }
  applyPaneWidth(app, pane);
  if (action) queueCommand(action);
  return pane;
}

function displayScale(app) {
  try {
    const dpi = Number(app.Env.GetDesktopDpi());
    if (isFinite(dpi) && dpi > 0) return dpi / 96;
  } catch (e) { /* try DOM fallbacks */ }
  try {
    const xdpi = Number(window.screen.deviceXDPI);
    if (isFinite(xdpi) && xdpi > 0) return xdpi / 96;
  } catch (e) { /* try devicePixelRatio */ }
  return window.devicePixelRatio || 1;
}

function applyPaneWidth(app, pane) {
  // WPS ignores Width before the pane is visible, and an already-created
  // task pane keeps its saved width. Apply it after Visible and retry once
  // after the pane has laid out, and lift a pre-set MaxWidth if it is in the way.
  const key = String(pane.ID);
  if (widthAppliedFor === key) return;
  widthAppliedFor = key;
  const desired = Math.round(320 * displayScale(app));
  const apply = () => {
    try {
      const max = Number(pane.MaxWidth);
      if (isFinite(max) && max > 0 && max < desired) pane.MaxWidth = desired;
    } catch (e) { /* MaxWidth may be read-only or absent */ }
    try { pane.Width = desired; } catch (e) { /* user can resize */ }
  };
  apply();
  setTimeout(apply, 160);
  setTimeout(apply, 500);
}

function queueCommand(action, payload) {
  try {
    const command = { id: Date.now() + "-" + Math.random().toString(16).slice(2), action, payload: payload || null, time: Date.now() };
    baseApp().PluginStorage.setItem("dsCommand", JSON.stringify(command));
  } catch (e) { /* command polling will simply not see it */ }
}

function repaintDocument(app) {
  try { app.ScreenUpdating = false; } catch (e) { /* ignore */ }
  try { app.ScreenUpdating = true; } catch (e) { /* ignore */ }
  try {
    const view = app.ActiveWindow && app.ActiveWindow.View;
    if (view && typeof view.Refresh === "function") view.Refresh();
  } catch (e) { /* ignore */ }
}

function runColorFromRibbon(kind, notify) {
  const app = baseApp();
  const storeResult = (count, message, error) => {
    const result = { kind, count, message, error: !!error, time: Date.now() };
    try { app.PluginStorage.setItem("dsColorResult", JSON.stringify(result)); } catch (e) { /* ignore */ }
    if (notify !== false) queueCommand("refresh", { message, error: !!error });
    return result;
  };
  try {
    const doc = app.ActiveDocument;
    if (!doc) throw new Error("请先打开一个WPS文字文档。");
    const engine = new DataShuttleEngine(app, null);
    const state = engine.loadState(doc);
    let count = 0;
    try { app.ScreenUpdating = false; } catch (e) { /* ignore */ }
    try {
      count = kind === "black" ? engine.makeBlack(doc, state) : engine.highlight(doc, state);
    } finally {
      try { app.ScreenRefresh(); } catch (e) { /* ignore */ }
      try { app.ScreenUpdating = true; } catch (e) { /* ignore */ }
      try {
        const view = app.ActiveWindow && app.ActiveWindow.View;
        if (view && typeof view.Refresh === "function") view.Refresh();
      } catch (e) { /* ignore */ }
      try {
        if (app.ActiveWindow && typeof app.ActiveWindow.SetFocus === "function") app.ActiveWindow.SetFocus();
      } catch (e) { /* ignore */ }
    }
    const message = kind === "black"
      ? (count === 0 ? "文档中还没有可恢复为黑色的引用。"
        : "已将 " + count + " 处引用恢复为黑色，与Excel的关联仍然保留。固定颜色的数据不受影响。")
      : (count === 0 ? "文档中还没有可突出显示的引用。请先从数据窗格插入引用。"
        : "已突出显示 " + count + " 处引用。手动填写的内容不受影响；设置了固定颜色的数据保持自己的颜色。");
    return storeResult(count, message, false);
  } catch (e) {
    return storeResult(0, e && e.message ? e.message : String(e), true);
  }
}

function runFixedColorFromRibbon(dataId, colorArgb) {
  const app = baseApp();
  const normalized = colorArgb == null ? null : (Number(colorArgb) | 0);
  const storeResult = (count, message, error) => {
    const result = { kind: "fixed", dataId, colorArgb: normalized, count, message, error: !!error, time: Date.now() };
    try { app.PluginStorage.setItem("dsColorResult", JSON.stringify(result)); } catch (e) { /* ignore */ }
    return result;
  };
  try {
    const doc = app.ActiveDocument;
    if (!doc) throw new Error("请先打开一个WPS文字文档。");
    const engine = new DataShuttleEngine(app, null);
    const state = engine.loadState(doc);
    const item = (state.Items || []).find(entry => entry.Id === dataId);
    if (!item) throw new Error("这项数据已不在当前文档的数据列表中，请先更新数据。");
    let count = 0;
    try { app.ScreenUpdating = false; } catch (e) { /* ignore */ }
    try {
      count = engine.setFixedColor(doc, state, dataId, normalized);
    } finally {
      try { app.ScreenRefresh(); } catch (e) { /* ignore */ }
      try { app.ScreenUpdating = true; } catch (e) { /* ignore */ }
      try {
        const view = app.ActiveWindow && app.ActiveWindow.View;
        if (view && typeof view.Refresh === "function") view.Refresh();
      } catch (e) { /* ignore */ }
      try {
        if (app.ActiveWindow && typeof app.ActiveWindow.SetFocus === "function") app.ActiveWindow.SetFocus();
      } catch (e) { /* ignore */ }
    }
    const message = normalized == null
      ? "已为“" + item.Name + "”恢复自动字体颜色。"
      : "已为“" + item.Name + "”设置固定颜色。突出显示和一键黑色不会改变它。";
    return storeResult(count, message, false);
  } catch (e) {
    return storeResult(0, e && e.message ? e.message : String(e), true);
  }
}

function collectSelectedTables(app) {
  const tables = [];
  const seen = new Set();
  const add = table => {
    if (!table) return;
    let key = "";
    try { key = String(table.Range.Start) + ":" + String(table.Range.End); } catch (e) { key = ""; }
    if (key) {
      if (seen.has(key)) return;
      seen.add(key);
    }
    tables.push(table);
  };
  const collect = collection => {
    if (!collection) return;
    let count = 0;
    try { count = Number(collection.Count) || 0; } catch (e) { count = 0; }
    for (let i = 1; i <= count; i++) {
      let table = null;
      try { table = collection.Item(i); } catch (e) { table = null; }
      if (table) add(table);
    }
  };
  try { collect(app.Selection.Tables); } catch (e) { /* ignore */ }
  if (!tables.length) {
    try { collect(app.Selection.Range.Tables); } catch (e) { /* ignore */ }
  }
  if (!tables.length) {
    try {
      const paragraphs = app.Selection.Paragraphs;
      if (paragraphs && Number(paragraphs.Count) > 0) collect(paragraphs.Item(1).Range.Tables);
    } catch (e) { /* ignore */ }
  }
  if (!tables.length) {
    try {
      const selected = app.Selection.Range;
      const start = Number(selected.Start);
      const end = Number(selected.End);
      const all = app.ActiveDocument.Tables;
      const count = Number(all.Count) || 0;
      for (let i = 1; i <= count; i++) {
        const table = all.Item(i);
        const tableRange = table.Range;
        if (Number(tableRange.Start) <= end && Number(tableRange.End) >= start) add(table);
      }
    } catch (e) { /* ignore */ }
  }
  return tables;
}

function resetTableParagraphFormat(format) {
  const set = (name, value) => {
    try { format[name] = value; } catch (e) { /* property absent in this host */ }
  };
  ["LeftIndent", "RightIndent",
    "CharacterUnitLeftIndent", "CharacterUnitRightIndent",
    "FirstLineIndent", "CharacterUnitFirstLineIndent",
    "SpaceBefore", "SpaceAfter", "SpaceBeforeAuto", "SpaceAfterAuto",
    "LineUnitBefore", "LineUnitAfter",
    "AutoAdjustRightIndent", "DisableLineHeightGrid"].forEach(name => set(name, 0));
  set("LineSpacingRule", 0); // wdLineSpaceSingle
}

function hasFontStyle(font) {
  return !!font && (!!font.chinese || !!font.western ||
    (font.sizePt != null && font.sizePt > 0) || typeof font.bold === "boolean");
}

function applyFontStyle(font, style) {
  if (!font || !style) return;
  if (style.chinese) {
    try { font.NameFarEast = style.chinese; } catch (e) { /* ignore */ }
  }
  if (style.western) {
    try { font.NameAscii = style.western; } catch (e) { /* ignore */ }
    try { font.NameOther = style.western; } catch (e) { /* ignore */ }
  }
  if (style.sizePt != null && style.sizePt > 0) {
    try { font.Size = style.sizePt; } catch (e) { /* ignore */ }
  }
  if (typeof style.bold === "boolean") {
    try { font.Bold = style.bold; } catch (e) { /* ignore */ }
  }
}

function applyCellAlignment(table, code) {
  const parts = String(code || "").split("-");
  if (parts.length !== 2) return;
  let horizontal = 0;
  if (parts[0] === "center") horizontal = 1;
  else if (parts[0] === "right") horizontal = 2;
  let vertical = 0;
  if (parts[1] === "center") vertical = 1;
  else if (parts[1] === "bottom") vertical = 3;
  let cells = null;
  try { cells = table.Range.Cells; } catch (e) { cells = null; }
  if (!cells) return;
  const count = Number(cells.Count) || 0;
  for (let i = 1; i <= count; i++) {
    let cell = null;
    try { cell = cells.Item(i); } catch (e) { cell = null; }
    if (!cell) continue;
    try { cell.Range.ParagraphFormat.Alignment = horizontal; } catch (e) { /* ignore */ }
    try { cell.VerticalAlignment = vertical; } catch (e) { /* ignore */ }
  }
}

function setCellBorder(cell, type, thick) {
  try {
    const border = cell.Borders.Item(type);
    try { border.LineStyle = 1; } catch (e) { /* ignore */ }
    try { border.LineWidth = thick ? 12 : 6; } catch (e) { /* ignore */ }
    try { border.Enable = -1; } catch (e) { /* ignore */ }
  } catch (e) { /* ignore */ }
}

function applyThreeLineTable(table, enabled) {
  try { table.Borders.Enable = enabled ? 0 : -1; } catch (e) { return; }
  if (!enabled) return;
  let rowCount = 0;
  try { rowCount = Number(table.Rows.Count) || 0; } catch (e) { return; }
  if (rowCount < 1) return;
  const firstCells = table.Rows.Item(1).Cells;
  const firstCount = Number(firstCells.Count) || 0;
  for (let i = 1; i <= firstCount; i++) {
    let cell = null;
    try { cell = firstCells.Item(i); } catch (e) { cell = null; }
    if (!cell) continue;
    setCellBorder(cell, -1, true);  // wdBorderTop
    setCellBorder(cell, -3, false); // wdBorderBottom
  }
  if (rowCount > 1) {
    const lastCells = table.Rows.Item(rowCount).Cells;
    const lastCount = Number(lastCells.Count) || 0;
    for (let i = 1; i <= lastCount; i++) {
      let cell = null;
      try { cell = lastCells.Item(i); } catch (e) { cell = null; }
      if (cell) setCellBorder(cell, -3, true);
    }
  }
}

function applyTableStyleConfigToTable(table, config) {
  if (!table || !config) return;
  if (config.rowHeightCm != null && config.rowHeightCm > 0) {
    try {
      table.Rows.Height = config.rowHeightCm * 28.3464566929;
      table.Rows.HeightRule = 1; // wdRowHeightAtLeast
    } catch (e) { /* ignore */ }
  }
  if (config.cellAlignment) applyCellAlignment(table, config.cellAlignment);
  if (typeof config.threeLineTable === "boolean") applyThreeLineTable(table, config.threeLineTable);
  let rowCount = 0;
  try { rowCount = Number(table.Rows.Count) || 0; } catch (e) { rowCount = 0; }
  if (rowCount > 0) {
    if (hasFontStyle(config.headerFont)) {
      try { applyFontStyle(table.Rows.Item(1).Range.Font, config.headerFont); } catch (e) { /* ignore */ }
    }
    if (hasFontStyle(config.bodyFont)) {
      for (let i = 2; i <= rowCount; i++) {
        try { applyFontStyle(table.Rows.Item(i).Range.Font, config.bodyFont); } catch (e) { /* ignore */ }
      }
    }
    if (typeof config.repeatHeader === "boolean") {
      try { table.Rows.Item(1).HeadingFormat = config.repeatHeader; } catch (e) { /* ignore */ }
    }
  }
}

function resetTableStyles() {
  const app = baseApp();
  const notify = (message, error) => {
    try { app.StatusBar = "数据穿梭：" + message; } catch (e) { /* ignore */ }
    queueCommand("refresh", { message, error: !!error });
  };
  try {
    if (!app.ActiveDocument) throw new Error("请先打开一个WPS文字文档。");
    const tables = collectSelectedTables(app);
    if (!tables.length) {
      notify("请先选中一个或多个表格，或将光标放在表格中，再点击“样式调整”。", false);
      return;
    }
    const styleConfig = loadTableStyleConfig(app);
    let count = 0;
    try { app.ScreenUpdating = false; } catch (e) { /* ignore */ }
    try {
      for (const table of tables) {
        let format = null;
        try { format = table.Range.ParagraphFormat; } catch (e) { format = null; }
        if (!format) continue;
        resetTableParagraphFormat(format);
        applyTableStyleConfigToTable(table, styleConfig);
        count++;
      }
      // WPS can ignore format writes on Table.Range while a whole table is
      // selected through its top-left handle. Apply the same reset through the
      // selection range when the selection lies completely inside these tables.
      try {
        const selected = app.Selection.Range;
        const start = Number(selected.Start);
        const end = Number(selected.End);
        let insideTable = false;
        for (const table of tables) {
          const range = table.Range;
          if (Number(range.Start) <= start && Number(range.End) >= end) {
            insideTable = true;
            break;
          }
        }
        if (insideTable) {
          let format = selected.ParagraphFormat;
          if (!format) {
            try { format = app.Selection.ParagraphFormat; } catch (e) { format = null; }
          }
          if (format) resetTableParagraphFormat(format);
        }
      } catch (e) { /* the table ranges above are still applied */ }
    } finally {
      try { app.ScreenRefresh(); } catch (e) { /* ignore */ }
      try { app.ScreenUpdating = true; } catch (e) { /* ignore */ }
      try {
        const view = app.ActiveWindow && app.ActiveWindow.View;
        if (view && typeof view.Refresh === "function") view.Refresh();
      } catch (e) { /* ignore */ }
      try {
        if (app.ActiveWindow && typeof app.ActiveWindow.SetFocus === "function") app.ActiveWindow.SetFocus();
      } catch (e) { /* ignore */ }
    }
    let message = "已调整 " + count + " 个表格的样式：左右缩进0、特殊格式无、段前段后间距0、单倍行距，并取消“对齐到网格”和“自动调整右缩进”";
    message += hasAnyTableStyleConfig(styleConfig) ? "，并应用了样式配置。" : "。";
    notify(message, false);
  } catch (e) {
    notify(e && e.message ? e.message : String(e), true);
  }
}

function showTableStyleConfigDialog() {
  const app = baseApp();
  const url = addinBaseUrl() + "/ui/table-config.html";
  try {
    if (typeof app.ShowDialog === "function") {
      app.ShowDialog(url, "样式配置", 580, 690, true);
    }
  } catch (e) {
    try { alert("无法打开样式配置窗口：" + (e && e.message ? e.message : String(e))); } catch (e2) { /* ignore */ }
  }
}

function showHelp() {
  const app = baseApp();
  const url = addinBaseUrl() + "/ui/help.html";
  try {
    if (typeof app.ShowDialog === "function") {
      app.ShowDialog(url, "数据穿梭 · 使用说明", 460, 560, false);
      return;
    }
  } catch (e) { /* fallback below */ }
  const text =
    "数据穿梭 · 快速使用说明\n\n" +
    "1. 在Excel中准备数据：A列为名称，B列为数值或公式，从第1行开始，名称不能有空格且不能重复。\n\n" +
    "2. 在WPS中点击“选择Excel”选择工作簿，选择工作表并点击“更新数据”。\n\n" +
    "3. 在数据窗格双击数值插入引用，双击名称定位使用位置；修改Excel并保存后点击“更新数据”。\n\n" +
    "4. 数据卡片右侧颜色按钮：单击应用当前颜色并固定，双击打开色盘。";
  alert(text);
}

window.OnAddinLoad = function OnAddinLoad(ribbonUI) {
  try {
    const app = baseApp();
    if (app && typeof app.ribbonUI !== "object") app.ribbonUI = ribbonUI;
  } catch (e) { /* ignore */ }
  return true;
};

window.OnAction = function OnAction(control) {
  const id = control && (control.Id || control.id);
  try {
    switch (id) {
      case "DS_ChooseExcel":
        showPane("data", "chooseExcel");
        break;
      case "DS_Sheet":
        showPane("data", "cycleSheet");
        break;
      case "DS_Update":
        showPane("history", "update");
        break;
      case "DS_ShowData":
        showPane("data", "showData");
        break;
      case "DS_ShowHistory":
        showPane("history", "showHistory");
        break;
      case "DS_Highlight":
        showPane("data");
        runColorFromRibbon("highlight");
        break;
      case "DS_Black":
        showPane("data");
        runColorFromRibbon("black");
        break;
      case "DS_TableStyleApply":
        resetTableStyles();
        break;
      case "DS_TableStyleConfig":
        showTableStyleConfigDialog();
        break;
      case "DS_Help":
        showHelp();
        break;
      default:
        break;
    }
  } catch (e) {
    if (typeof alert === "function") alert(e && e.message ? e.message : String(e));
  }
  return true;
};

window.GetImage = function GetImage(control) {
  const id = control && (control.Id || control.id);
  switch (id) {
    case "DS_ChooseExcel": return "images/source.svg";
    case "DS_Sheet": return "images/sheet.svg";
    case "DS_Update": return "images/update.svg";
    case "DS_ShowData": return "images/show-data.svg";
    case "DS_ShowHistory": return "images/history.svg";
    case "DS_Highlight": return "images/highlight.svg";
    case "DS_Black": return "images/black.svg";
    case "DS_TableStyleApply": return "images/table.svg";
    case "DS_TableStyleConfig": return "images/config.svg";
    case "DS_Help": return "images/help.svg";
    default: return "images/update.svg";
  }
};

window.OnGetEnabled = function OnGetEnabled() {
  return true;
};

// Called from the task pane through a sibling browser's ExecFunc. Running the
// colour change in the ribbon/main-window page context is what makes WPS
// repaint the document while keyboard focus is still inside the task pane.
window.__dsRunColorFromPane = function __dsRunColorFromPane(kind) {
  return runColorFromRibbon(kind === "black" ? "black" : "highlight", false);
};

window.__dsSetFixedColorFromPane = function __dsSetFixedColorFromPane(id, colorArgb) {
  return runFixedColorFromRibbon(id, colorArgb);
};
