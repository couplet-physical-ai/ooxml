import { closeRibbonOverflow, refitRibbon } from './chunk-6IHET2RT.js';
import { panelsOf, setTabHidden } from './chunk-PRM37JPW.js';
import { localPreference } from './chunk-T6EMGSYR.js';
import { ribbonActionIdForLabel } from 'ooxml-core/docx/ui';

var HIDDEN = "data-dve-hidden", CONTROLS = "button[aria-label]:not(.ribbon-overflow-button), select[aria-label], input[aria-label]", lastSettings = /* @__PURE__ */ new WeakMap();
function reapplyRibbonVisibility(toolbar) {
  let settings = lastSettings.get(toolbar);
  settings && applyRibbonVisibility(toolbar, ...settings);
}
function ribbonControlId(control) {
  let label = control.dataset.localearialabel ?? control.getAttribute("aria-label");
  return ribbonActionIdForLabel(label);
}
function applyRibbonVisibility(toolbar, showToolbar, hiddenActions) {
  lastSettings.set(toolbar, [showToolbar, hiddenActions]), toolbar.toggleAttribute(HIDDEN, !showToolbar);
  let layout = readRibbonLayout();
  applyRibbonOrder(toolbar, layout);
  let hidden = /* @__PURE__ */ new Set([...hiddenActions, ...layout.hidden]), allHidden = (root) => {
    let controls = [...root.querySelectorAll(CONTROLS)];
    return controls.length > 0 && controls.every((control) => control.hasAttribute(HIDDEN));
  };
  for (let control of toolbar.querySelectorAll(`.ribbon-panel ${CONTROLS}`))
    control.toggleAttribute(HIDDEN, hidden.has(ribbonControlId(control) ?? ""));
  for (let menu of toolbar.querySelectorAll(".ribbon-menu"))
    menu.toggleAttribute(HIDDEN, !!menu.querySelector(`select[${HIDDEN}]`));
  for (let combo of toolbar.querySelectorAll(".ribbon-combo"))
    combo.toggleAttribute(HIDDEN, !!combo.querySelector(`input[${HIDDEN}]`));
  for (let split of toolbar.querySelectorAll(".ribbon-split"))
    split.querySelector("[data-split-caret]")?.toggleAttribute(HIDDEN, !!split.querySelector(`button[${HIDDEN}]`));
  for (let split of toolbar.querySelectorAll(".ribbon-command-split")) {
    let isHidden = !!split.querySelector(`button[${HIDDEN}]`);
    split.toggleAttribute(HIDDEN, isHidden);
    let menu = split.querySelector("select");
    menu?.toggleAttribute(HIDDEN, isHidden || menu.hasAttribute(HIDDEN));
  }
  for (let group of toolbar.querySelectorAll(".ribbon-group"))
    group.toggleAttribute(HIDDEN, allHidden(group));
  for (let panel of panelsOf(toolbar))
    setTabHidden(toolbar, panel.dataset.ribbonTab, "custom", allHidden(panel));
}

// src/docx/ribbon-layout.ts
var EMPTY_RIBBON_LAYOUT = { hidden: [], groups: {}, commands: {} }, RIBBON_LAYOUT_KEY = "ooxml.docx.ribbonLayout", LIMIT = 2e3, ids = (value) => Array.isArray(value) ? [...new Set(value.filter((id) => typeof id == "string" && id.length < 200))] : [];
function lists(value) {
  if (!value || typeof value != "object" || Array.isArray(value)) return {};
  let out = {};
  for (let [key, list] of Object.entries(value).slice(0, LIMIT))
    key.length < 200 && key !== "__proto__" && (out[key] = ids(list).slice(0, LIMIT));
  return out;
}
function normalizeRibbonLayout(value) {
  if (!value || typeof value != "object") return EMPTY_RIBBON_LAYOUT;
  let raw = value;
  return {
    hidden: ids(raw.hidden).slice(0, LIMIT),
    groups: lists(raw.groups),
    commands: lists(raw.commands)
  };
}
var preference = localPreference(RIBBON_LAYOUT_KEY, normalizeRibbonLayout), readRibbonLayout = preference.get, writeRibbonLayout = preference.set, GROUP_ORDER = "dveGroupOrder", COMMAND_ORDER = "dveCommandOrder", LISTED_CONTROLS = "button[aria-label]:not(.ribbon-launcher):not(.ribbon-overflow-button):not(.style-tile), select[aria-label], input[aria-label]", COMPOUND = ".ribbon-split, .ribbon-command-split, .ribbon-split-inline, .ribbon-menu, .ribbon-combo, .ribbon-spinner", groupKey = (panel, group) => `${panel.dataset.ribbonTab ?? ""}:${group.dataset.label ?? ""}`, groupsOf = (panel) => [
  ...panel.querySelectorAll(":scope > .ribbon-group")
];
function commandControls(root) {
  return [...root.querySelectorAll(LISTED_CONTROLS)].flatMap((control) => {
    let id = ribbonControlId(control);
    return id ? [{ id, control }] : [];
  });
}
function commandUnits(group) {
  let units = [], seen = /* @__PURE__ */ new Set();
  for (let { id, control } of commandControls(group)) {
    let unit = control.closest(COMPOUND) ?? control;
    (!group.contains(unit) || unit === group) && (unit = control), !seen.has(unit) && (seen.add(unit), units.push({ id, unit }));
  }
  return units;
}
function stamp(elements, key) {
  elements.forEach((element, index) => {
    if (element.dataset[key] !== void 0) return;
    let next = elements.slice(index + 1).find((item) => item.dataset[key] !== void 0), previous = elements.slice(0, index).reverse().find((item) => item.dataset[key] !== void 0), value = next ? Number(next.dataset[key]) - 1e-3 : previous ? Number(previous.dataset[key]) + 1 : index;
    element.dataset[key] = String(value);
  });
}
function ordered(items, keyOf, saved, position) {
  let base = [...items].sort((a, b) => position(a) - position(b));
  if (!saved?.length) return base;
  let rank = new Map(saved.map((key, index) => [key, index])), listed = base.filter((item) => rank.has(keyOf(item)));
  listed.sort((a, b) => rank.get(keyOf(a)) - rank.get(keyOf(b)));
  let next = 0;
  return base.map((item) => rank.has(keyOf(item)) ? listed[next++] : item);
}
function place(current, order) {
  if (current.every((element, index) => element === order[index])) return;
  current.map((element) => {
    let mark = element.ownerDocument.createComment("");
    return element.replaceWith(mark), mark;
  }).forEach((mark, index) => mark.replaceWith(order[index]));
}
function applyRibbonOrder(toolbar, layout) {
  for (let panel of panelsOf(toolbar)) {
    let groups = groupsOf(panel);
    stamp(groups, GROUP_ORDER);
    let tab = panel.dataset.ribbonTab ?? "";
    place(
      groups,
      ordered(
        groups,
        (group) => groupKey(panel, group),
        layout.groups[tab],
        (group) => Number(group.dataset[GROUP_ORDER])
      )
    );
    for (let group of groups) {
      let units = commandUnits(group), elements = units.map(({ unit }) => unit);
      stamp(elements, COMMAND_ORDER), place(
        elements,
        ordered(
          units,
          ({ id }) => id,
          layout.commands[groupKey(panel, group)],
          ({ unit }) => Number(unit.dataset[COMMAND_ORDER])
        ).map(({ unit }) => unit)
      );
    }
  }
}
function moveKey(keys, key, by) {
  let next = [...keys], from = next.indexOf(key), to = from + by;
  return from < 0 || to < 0 || to >= next.length || ([next[from], next[to]] = [next[to], next[from]]), next;
}
function arrangeRibbon(ribbon, layout) {
  writeRibbonLayout(layout), closeRibbonOverflow(), applyRibbonOrder(ribbon, layout), refitRibbon(ribbon);
}

export { EMPTY_RIBBON_LAYOUT, LISTED_CONTROLS, applyRibbonVisibility, arrangeRibbon, commandUnits, groupKey, groupsOf, moveKey, readRibbonLayout, reapplyRibbonVisibility, ribbonControlId, writeRibbonLayout };
