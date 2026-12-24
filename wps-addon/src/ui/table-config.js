import {
  loadTableStyleConfig, normalizeTableStyleConfig, saveTableStyleConfig
} from "../core/tableStyleConfig.js";

const app = window.Application || window.wps;
const $ = id => document.getElementById(id);
const message = $("message");

const CHINESE_FONTS = [
  "宋体", "黑体", "微软雅黑", "等线", "楷体", "仿宋", "仿宋_GB2312", "楷体_GB2312",
  "华文中宋", "华文仿宋", "华文楷体", "思源黑体", "思源宋体",
  "方正小标宋简体", "方正仿宋_GBK", "方正黑体_GBK"
];
const WESTERN_FONTS = [
  "Times New Roman", "Arial", "Calibri", "Cambria", "Georgia", "Verdana",
  "Tahoma", "Segoe UI", "Consolas", "Courier New"
];
const CHINESE_SIZES = [
  ["初号", 42], ["小初", 36], ["一号", 26], ["小一", 24], ["二号", 22], ["小二", 18],
  ["三号", 16], ["小三", 15], ["四号", 14], ["小四", 12], ["五号", 10.5], ["小五", 9],
  ["六号", 7.5], ["小六", 6.5], ["七号", 5.5], ["八号", 5]
];
const SIZE_OPTIONS = CHINESE_SIZES.map(pair => `${pair[0]}（${pair[1]}磅）`).concat([
  "8磅", "9磅", "10磅", "10.5磅", "11磅", "12磅", "14磅", "16磅", "18磅", "20磅",
  "22磅", "24磅", "26磅", "28磅", "36磅", "42磅"
]);
const ALIGN_OPTIONS = [
  ["left-top", "左上"], ["center-top", "中上"], ["right-top", "右上"],
  ["left-center", "左中"], ["center-center", "居中"], ["right-center", "右中"],
  ["left-bottom", "左下"], ["center-bottom", "中下"], ["right-bottom", "右下"]
];

let cellAlignment = null;

function showMessage(text, ok) {
  message.textContent = text || "";
  message.classList.toggle("ok", !!ok);
}

function closeMenus() {
  document.querySelectorAll(".combo-menu.open").forEach(menu => menu.classList.remove("open"));
}

function setupCombo(input, items) {
  const wrapper = input.parentElement;
  const toggle = wrapper.querySelector(".combo-toggle");
  const menu = wrapper.querySelector(".combo-menu");
  menu.innerHTML = "";
  items.forEach(text => {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = text;
    button.addEventListener("click", event => {
      event.stopPropagation();
      input.value = text;
      closeMenus();
    });
    menu.appendChild(button);
  });
  const toggleMenu = event => {
    if (event) event.stopPropagation();
    const open = menu.classList.contains("open");
    closeMenus();
    if (!open) menu.classList.add("open");
  };
  toggle.addEventListener("click", toggleMenu);
  input.addEventListener("click", toggleMenu);
  input.addEventListener("focus", () => {
    const open = menu.classList.contains("open");
    if (!open) {
      closeMenus();
      menu.classList.add("open");
    }
  });
}

function initCombos() {
  setupCombo($("headerZh"), CHINESE_FONTS);
  setupCombo($("bodyZh"), CHINESE_FONTS);
  setupCombo($("headerWest"), WESTERN_FONTS);
  setupCombo($("bodyWest"), WESTERN_FONTS);
  setupCombo($("headerSize"), SIZE_OPTIONS);
  setupCombo($("bodySize"), SIZE_OPTIONS);
  document.addEventListener("click", event => {
    if (!event.target.closest(".combo")) closeMenus();
  });
  document.addEventListener("keydown", event => {
    if (event.key === "Escape") closeMenus();
  });
}

function formatSize(pt) {
  const found = CHINESE_SIZES.find(pair => Math.abs(pair[1] - pt) < 0.01);
  if (found) return `${found[0]}（${Number(pt)}磅）`;
  return `${Number(pt)}磅`;
}

function parseSize(text) {
  const input = String(text == null ? "" : text).trim();
  if (!input) return { ok: true, value: null };
  const compact = input.replace(/\s+/g, "").replace(/（/g, "(").replace(/）/g, ")");
  for (const pair of CHINESE_SIZES) {
    if (compact === pair[0] || compact.startsWith(pair[0] + "(")) return { ok: true, value: pair[1] };
  }
  const numbers = compact.replace(/[^0-9.\-]/g, "");
  const value = Number(numbers);
  if (!numbers || !isFinite(value) || value <= 0) return { ok: false, value: null };
  return { ok: true, value };
}

function radioValue(name) {
  const checked = document.querySelector(`input[name="${name}"]:checked`);
  if (!checked) return null;
  return checked.value === "true";
}

function setRadio(name, value) {
  document.querySelectorAll(`input[name="${name}"]`).forEach(input => {
    input.checked = typeof value === "boolean" && (input.value === "true") === value;
  });
}

function clearFont(prefix) {
  $(prefix + "Zh").value = "";
  $(prefix + "West").value = "";
  $(prefix + "Size").value = "";
  setRadio(prefix + "Bold", null);
  closeMenus();
}

function clearAll() {
  $("rowHeight").value = "";
  cellAlignment = null;
  updateAlignButtons();
  clearFont("header");
  clearFont("body");
  setRadio("repeatHeader", null);
  setRadio("threeLine", null);
  showMessage("");
}

function updateAlignButtons() {
  document.querySelectorAll(".align-btn").forEach(button => {
    button.classList.toggle("selected", button.dataset.align === cellAlignment);
  });
}

function buildAlignGrid() {
  const grid = $("alignGrid");
  ALIGN_OPTIONS.forEach(option => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "align-btn";
    button.dataset.align = option[0];
    button.textContent = option[1];
    button.addEventListener("click", event => {
      event.stopPropagation();
      cellAlignment = option[0];
      updateAlignButtons();
    });
    grid.appendChild(button);
  });
}

function loadFields() {
  const config = loadTableStyleConfig(app);
  $("rowHeight").value = config.rowHeightCm != null ? String(config.rowHeightCm) : "";
  cellAlignment = config.cellAlignment || null;
  updateAlignButtons();
  for (const prefix of ["header", "body"]) {
    const font = config[prefix + "Font"] || {};
    $(prefix + "Zh").value = font.chinese || "";
    $(prefix + "West").value = font.western || "";
    $(prefix + "Size").value = font.sizePt != null ? formatSize(font.sizePt) : "";
    setRadio(prefix + "Bold", typeof font.bold === "boolean" ? font.bold : null);
  }
  setRadio("repeatHeader", typeof config.repeatHeader === "boolean" ? config.repeatHeader : null);
  setRadio("threeLine", typeof config.threeLineTable === "boolean" ? config.threeLineTable : null);
}

function collectFont(prefix) {
  const size = parseSize($(prefix + "Size").value);
  if (!size.ok) throw new Error("字号格式不正确。可输入“小四”、“11磅”，或直接输入数字（单位：磅）。");
  return {
    chinese: $(prefix + "Zh").value.trim() || null,
    western: $(prefix + "West").value.trim() || null,
    sizePt: size.value,
    bold: radioValue(prefix + "Bold")
  };
}

function collect() {
  const heightText = $("rowHeight").value.trim();
  let height = null;
  if (heightText) {
    height = Number(heightText);
    if (!isFinite(height) || height <= 0) throw new Error("表格高度必须是大于 0 的数字。");
  }
  return normalizeTableStyleConfig({
    rowHeightCm: height,
    cellAlignment,
    headerFont: collectFont("header"),
    bodyFont: collectFont("body"),
    repeatHeader: radioValue("repeatHeader"),
    threeLineTable: radioValue("threeLine")
  });
}

function save() {
  try {
    const config = collect();
    if (!app || !saveTableStyleConfig(app, config)) {
      showMessage("无法保存配置，请确认当前用户有写入应用数据目录的权限。");
      return;
    }
    showMessage("配置已保存。", true);
    setTimeout(() => { try { window.close(); } catch (e) { /* ignore */ } }, 160);
  } catch (e) {
    showMessage(e && e.message ? e.message : String(e), false);
  }
}

function init() {
  buildAlignGrid();
  initCombos();
  loadFields();
  $("clearAll").addEventListener("click", clearAll);
  $("cancel").addEventListener("click", () => window.close());
  $("save").addEventListener("click", save);
  document.addEventListener("click", event => {
    const button = event.target.closest("[data-clear]");
    if (!button) return;
    const kind = button.dataset.clear;
    if (kind === "height") $("rowHeight").value = "";
    else if (kind === "align") { cellAlignment = null; updateAlignButtons(); }
    else if (kind === "headerZh") $("headerZh").value = "";
    else if (kind === "headerWest") $("headerWest").value = "";
    else if (kind === "headerSize") $("headerSize").value = "";
    else if (kind === "headerBold") setRadio("headerBold", null);
    else if (kind === "bodyZh") $("bodyZh").value = "";
    else if (kind === "bodyWest") $("bodyWest").value = "";
    else if (kind === "bodySize") $("bodySize").value = "";
    else if (kind === "bodyBold") setRadio("bodyBold", null);
    else if (kind === "repeat") setRadio("repeatHeader", null);
    else if (kind === "threeLine") setRadio("threeLine", null);
  });
}

if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
else init();
