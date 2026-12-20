import { openListPopover } from './chunk-YT74G3VA.js';
import { ribbonIcon } from './chunk-AIVGOBMC.js';
import { emit } from './chunk-KGFONXPF.js';
import { findLocalizedControl } from './chunk-Z7YCQDRB.js';
import { buildFontCatalog } from './chunk-MZGVOHL4.js';

// src/docx/ribbon-combo.ts
var FONT_FAMILIES = [
  "Arial",
  "Arial Black",
  "Calibri",
  "Cambria",
  "Candara",
  "Comic Sans MS",
  "Consolas",
  "Constantia",
  "Corbel",
  "Courier New",
  "Garamond",
  "Georgia",
  "Impact",
  "Lucida Console",
  "Palatino Linotype",
  "Segoe UI",
  "Tahoma",
  "Times New Roman",
  "Trebuchet MS",
  "Verdana"
];
function fontFamilyItems(families = FONT_FAMILIES) {
  return buildFontCatalog({ allFonts: families }).flatMap(
    (group) => group.entries.map((entry) => entry.family)
  );
}
function setFontFamilyItems(toolbar, families) {
  let combo = findLocalizedControl(toolbar, "Font family");
  combo?.comboItems && (combo.comboItems = fontFamilyItems(families));
}
var FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
function parseFontSize(text) {
  let value = Number(text.trim().replace(",", "."));
  return !Number.isFinite(value) || value < 1 || value > 1638 ? null : Math.round(value * 2) / 2;
}
function parseFontFamily(text) {
  let name = text.trim().replace(/\s+/g, " ");
  return name && name.length <= 64 && !/[;{}"<>\\]/.test(name) ? name : null;
}
function comboBox(label, items, parse, action, options = {}) {
  let wrap = document.createElement("div");
  wrap.className = `ribbon-combo ${options.className ?? ""}`.trim();
  let input = document.createElement("input");
  input.type = "text", input.setAttribute("role", "combobox"), input.setAttribute("aria-label", label), input.setAttribute("aria-autocomplete", "list"), input.setAttribute("aria-haspopup", "listbox"), input.setAttribute("aria-expanded", "false"), input.autocomplete = "off", input.spellcheck = false, input.comboItems = options.preview ? fontFamilyItems(items) : [...items];
  let committed = "", commit = (raw) => {
    let value = parse(raw);
    value === null ? input.value = committed : (committed = value, input.value = value, emit(input, "ribbon-action", action(value)));
  };
  input.addEventListener("focus", () => input.select()), input.addEventListener("keydown", (event) => {
    event.key === "Enter" ? (event.preventDefault(), commit(input.value)) : event.key === "Escape" ? input.value = committed : event.key === "ArrowDown" && (event.preventDefault(), toggle());
  }), input.addEventListener("change", () => commit(input.value)), input.addEventListener("dve-sync", () => committed = input.value);
  let caret = document.createElement("button");
  caret.type = "button", caret.className = "ribbon-caret ribbon-combo-caret", caret.dataset.splitCaret = "", caret.title = label, caret.tabIndex = -1, caret.setAttribute("aria-hidden", "true"), caret.append(ribbonIcon("caret", 12)), caret.addEventListener("mousedown", (event) => event.preventDefault());
  let toggle = () => openListPopover(wrap, input.comboItems, input.value, options.preview ?? false, (value) => {
    input.focus(), commit(value);
  });
  return caret.addEventListener("click", toggle), wrap.append(input, caret), wrap;
}
function setComboValue(input, value) {
  value !== null && !input.comboItems.includes(value) && (input.comboItems = [...input.comboItems, value].sort(
    (a, b) => a.localeCompare(b, void 0, { numeric: true })
  )), document.activeElement !== input && (input.value = value ?? "", input.dispatchEvent(new Event("dve-sync")));
}

export { FONT_FAMILIES, FONT_SIZES, comboBox, fontFamilyItems, parseFontFamily, parseFontSize, setComboValue, setFontFamilyItems };
