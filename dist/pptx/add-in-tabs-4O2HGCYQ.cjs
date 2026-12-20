'use strict';

var chunkBI5RL2PV_cjs = require('./chunk-BI5RL2PV.cjs');
var chunkT7ZAVLEE_cjs = require('./chunk-T7ZAVLEE.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
var ribbon = require('ooxml-core/ribbon');

function defineRibbonAddInElements(registry) {
  if (!registry) return;
  for (const define of [
    chunkBI5RL2PV_cjs.defineRibbonGroup,
    chunkBI5RL2PV_cjs.defineRibbonStack,
    chunkBI5RL2PV_cjs.defineButton,
    chunkT7ZAVLEE_cjs.defineMenuItem,
    chunkT7ZAVLEE_cjs.defineMenuButton
  ])
    define(registry);
}
var SMALL_ROWS = 3;
function button(doc, spec) {
  const menu = !!spec.items?.length;
  const el = doc.createElement(menu ? "office-ui-menu-button" : "office-ui-button");
  if (!menu) el.setAttribute("command", spec.id);
  el.dataset.addInCommand = spec.id;
  el.setAttribute("label", spec.label);
  el.setAttribute("title", spec.title ?? spec.label);
  if (spec.icon) el.setAttribute("icon", spec.icon);
  if (!menu && spec.iconImage) el.setAttribute("icon-image", spec.iconImage);
  if (spec.disabled && spec.title) el.setAttribute("aria-description", spec.title);
  const small = spec.size === "small";
  if (!menu) el.setAttribute("size", small ? "small" : "large");
  else if (!small) el.setAttribute("variant", "stacked");
  else el.style.setProperty("--office-target-size", "var(--office-control-height)");
  if (spec.disabled) el.setAttribute("disabled", "");
  for (const item of spec.items ?? []) {
    const entry = doc.createElement("office-ui-menu-item");
    entry.setAttribute("command", item.id);
    entry.dataset.addInCommand = item.id;
    entry.setAttribute("label", item.label);
    if (item.title) entry.setAttribute("title", item.title);
    if (item.icon) entry.setAttribute("icon", item.icon);
    if (item.disabled) entry.setAttribute("disabled", "");
    el.append(entry);
  }
  return el;
}
function group(doc, spec) {
  const el = doc.createElement("office-ui-ribbon-group");
  el.setAttribute("label", spec.label);
  let column;
  for (const command of spec.commands) {
    if (command.size !== "small") {
      column = void 0;
      el.append(button(doc, command));
      continue;
    }
    if (!column || column.childElementCount >= SMALL_ROWS) {
      column = doc.createElement("office-ui-ribbon-stack");
      el.append(column);
    }
    column.append(button(doc, command));
  }
  return el;
}
var ownTabs = (ribbon) => new Set(
  [...ribbon.children].flatMap(
    (child) => child instanceof HTMLElement && child.dataset.ribbonTab && !("addIn" in child.dataset) ? [child.dataset.ribbonTab] : []
  )
);
var shown = /* @__PURE__ */ new WeakMap();
var MANIFEST_TABS = /* @__PURE__ */ Symbol.for("office-ui.manifest-ribbon-tabs");
var TAB_INPUTS = /* @__PURE__ */ Symbol.for("office-ui.ribbon-add-in-inputs");
function syncInstalledRibbonTabs(ribbon, tabs) {
  ribbon[MANIFEST_TABS] = tabs;
  const inputs = ribbon[TAB_INPUTS];
  if (inputs) syncRibbonAddIns(ribbon, inputs.tabs, inputs.options);
}
var addInPanels = (ribbon) => [...ribbon.children].filter(
  (child) => child instanceof HTMLElement && "addIn" in child.dataset
);
function syncRibbonAddIns(ribbon$1, tabs, options = {}) {
  const doc = ribbon$1.ownerDocument;
  ribbon$1[TAB_INPUTS] = { tabs, options };
  const accepted = ribbon.acceptedRibbonAddIns(
    [...tabs, ...ribbon$1[MANIFEST_TABS] ?? []],
    ownTabs(ribbon$1)
  );
  if (accepted.length) defineRibbonAddInElements(doc.defaultView?.customElements);
  const ids = accepted.map((tab) => tab.id);
  const look = JSON.stringify([options.panelClass ?? "", accepted]);
  const current = new Map(accepted.map((tab) => [tab.id, tab]));
  const existing = addInPanels(ribbon$1);
  const before = shown.get(ribbon$1);
  shown.set(ribbon$1, { look, tabs: current });
  if (before?.look === look && existing.length === ids.length && existing.every((panel, index) => panel.dataset.ribbonTab === ids[index]))
    return ids;
  for (const panel of existing) panel.remove();
  for (const tab of accepted) {
    const panel = doc.createElement("div");
    if (options.panelClass) panel.className = options.panelClass;
    panel.id = `add-in-${tab.id}-panel`;
    panel.dataset.addIn = "";
    panel.dataset.ribbonTab = tab.id;
    panel.dataset.label = tab.label;
    if (tab.keytip) panel.dataset.tabKeytip = tab.keytip;
    const groups = tab.groups.map((spec) => group(doc, spec));
    panel.append(...options.wrap ? options.wrap(doc, tab, groups) : groups);
    panel.addEventListener("office-command", (event) => {
      event.stopPropagation();
      const id = event.detail?.command;
      const latest = shown.get(ribbon$1)?.tabs.get(tab.id);
      const command = latest && ribbon.findRibbonAddInCommand(latest, id);
      if (!command) return;
      command.run?.();
      ribbon$1.dispatchEvent(
        new CustomEvent(ribbon.RIBBON_ADD_IN_EVENT, {
          detail: { tab: tab.id, command: command.id },
          bubbles: true,
          composed: true
        })
      );
    });
    ribbon$1.append(panel);
  }
  return ids;
}

Object.defineProperty(exports, "RIBBON_ADD_IN_EVENT", {
  enumerable: true,
  get: function () { return ribbon.RIBBON_ADD_IN_EVENT; }
});
exports.defineRibbonAddInElements = defineRibbonAddInElements;
exports.syncInstalledRibbonTabs = syncInstalledRibbonTabs;
exports.syncRibbonAddIns = syncRibbonAddIns;
