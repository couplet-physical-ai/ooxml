import { syncInstalledRibbonTabs } from './chunk-NUGU4KG5.js';
import { openOfficeAddIns } from './chunk-5TRTA4XT.js';
import { ERROR_RULES, getCell, DEFAULT_ERROR_RULES, isProofableCellInput, isCellError } from 'ooxml-core/xlsx';
import { sheetLocked, target } from 'ooxml-core/xlsx/ui';

function excelAddInSelection(ctx) {
  let singleCell = () => {
    let selected = target(ctx);
    if (!selected || selected.ranges.length !== 1) return;
    let { start, end } = selected.range;
    if (start.row === end.row && start.col === end.col) return selected;
  };
  return {
    readText() {
      let selected = singleCell();
      if (!selected) return;
      let { row, col } = selected.active, value = getCell(selected.ws, row, col)?.value;
      if (value == null) return "";
      if (typeof value == "string" || typeof value == "number" || typeof value == "boolean")
        return String(value);
    },
    writeText(text) {
      let selected = singleCell();
      if (!selected || ctx.readOnly() || sheetLocked(ctx)) return false;
      let { row, col } = selected.active;
      return selected.session.setCellValue(selected.sheet, row, col, text), true;
    }
  };
}
function openExcelAddIns(ctx, mode) {
  openOfficeAddIns(
    ctx.root,
    mode,
    (text) => ctx.t(text),
    "excel",
    ctx.locale(),
    () => excelAddInSelection(ctx),
    syncInstalledRibbonTabs
  );
}
function addInCommands() {
  let launch = (id, label, mode) => ({
    id,
    label,
    icon: "addIns",
    run: (ctx) => openExcelAddIns(ctx, mode)
  });
  return [
    launch("home.add-ins", "Add-ins", "myAddIns"),
    launch("insert.get-add-ins", "Get Add-ins", "getAddIns"),
    launch("insert.my-add-ins", "My Add-ins", "myAddIns")
  ];
}
var ERROR_RULES_KEY = "ooxml.xlsx.errorCheckingRules", VALID_RULES = new Set(ERROR_RULES), memory;
function parseRules(raw) {
  try {
    let parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.filter(
      (item) => typeof item == "string" && VALID_RULES.has(item)
    ) : void 0;
  } catch {
    return;
  }
}
function savedErrorRules() {
  try {
    let raw = globalThis.localStorage?.getItem(ERROR_RULES_KEY);
    if (raw != null) {
      let parsed = parseRules(raw);
      if (parsed) return parsed;
    }
  } catch {
  }
  return memory ? [...memory] : [...DEFAULT_ERROR_RULES];
}
function saveErrorRules(rules) {
  memory = [...rules.filter((rule) => VALID_RULES.has(rule))];
  try {
    globalThis.localStorage?.setItem(ERROR_RULES_KEY, JSON.stringify(memory));
  } catch {
  }
}
var EXCEL_PROOFING_DEFAULTS = {
  spellCheck: false,
  commonTypos: false,
  symbols: false
}, settings = /* @__PURE__ */ new WeakMap();
function excelProofing(ctx) {
  return settings.get(ctx) ?? EXCEL_PROOFING_DEFAULTS;
}
function setExcelProofing(ctx, proofing) {
  settings.set(ctx, proofing), ctx.requestRender();
}
function updateCellSpellcheck(input, ctx, editing) {
  let check = editing && excelProofing(ctx).spellCheck && (input.value === "" || isProofableCellInput(input.value)), value = String(check);
  input.getAttribute("spellcheck") !== value && input.setAttribute("spellcheck", value);
}
var KEY = "ooxml.xlsx.customLists", memory2 = [];
function write(lists) {
  memory2 = lists.map((list) => [...list]);
  try {
    globalThis.localStorage?.setItem(KEY, JSON.stringify(memory2));
  } catch {
  }
}
function read() {
  try {
    let raw = globalThis.localStorage?.getItem(KEY);
    if (raw == null) return memory2;
    let parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.filter(
      (list) => Array.isArray(list) && list.every((s) => typeof s == "string")
    ).filter((list) => list.length > 0) : memory2;
  } catch {
    return memory2;
  }
}
var cleanItems = (items) => items.map((item) => item.trim()).filter((item) => item.length > 0), userSortLists = () => read().map((list) => [...list]);
function saveUserSortList(items) {
  let cleaned = cleanItems(items);
  if (cleaned.length === 0) return -1;
  let lists = read(), same = lists.findIndex(
    (list) => list.length === cleaned.length && list.every((item, i) => item === cleaned[i])
  );
  return same >= 0 ? same : (write([...lists, cleaned]), memory2.length - 1);
}
function updateUserSortList(index, items) {
  let cleaned = cleanItems(items), lists = read();
  if (index < 0 || index >= lists.length || cleaned.length === 0) return false;
  let next = lists.map((list, i) => i === index ? cleaned : [...list]);
  return write(next), true;
}
function deleteUserSortList(index) {
  let lists = read();
  return index < 0 || index >= lists.length ? false : (write(lists.filter((_, i) => i !== index)), true);
}
function importSortListFromRange(sheet, range) {
  let r0 = Math.min(range.start.row, range.end.row), r1 = Math.max(range.start.row, range.end.row), c0 = Math.min(range.start.col, range.end.col), c1 = Math.max(range.start.col, range.end.col), out = [];
  for (let r = r0; r <= r1; r++)
    for (let c = c0; c <= c1; c++) {
      let cell = getCell(sheet, r, c);
      if (!cell || cell.value === null || isCellError(cell.value)) continue;
      let text = String(cell.value).trim();
      text.length > 0 && out.push(text);
    }
  return out;
}

export { EXCEL_PROOFING_DEFAULTS, addInCommands, deleteUserSortList, excelAddInSelection, excelProofing, importSortListFromRange, openExcelAddIns, saveErrorRules, saveUserSortList, savedErrorRules, setExcelProofing, updateCellSpellcheck, updateUserSortList, userSortLists };
