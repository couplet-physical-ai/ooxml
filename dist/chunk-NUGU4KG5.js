import { defineRibbonGroup, defineRibbonStack, defineButton } from './chunk-H3QEETLK.js';
import { defineMenuItem, defineMenuButton } from './chunk-CTSB7KYE.js';
import { acceptedRibbonAddIns, findRibbonAddInCommand, RIBBON_ADD_IN_EVENT } from 'ooxml-core/ribbon';
export { RIBBON_ADD_IN_EVENT } from 'ooxml-core/ribbon';

function defineRibbonAddInElements(registry) {
  if (registry)
    for (let define of [
      defineRibbonGroup,
      defineRibbonStack,
      defineButton,
      defineMenuItem,
      defineMenuButton
    ])
      define(registry);
}
var SMALL_ROWS = 3;
function button(doc, spec) {
  let menu = !!spec.items?.length, el = doc.createElement(menu ? "office-ui-menu-button" : "office-ui-button");
  menu || el.setAttribute("command", spec.id), el.dataset.addInCommand = spec.id, el.setAttribute("label", spec.label), el.setAttribute("title", spec.title ?? spec.label), spec.icon && el.setAttribute("icon", spec.icon), !menu && spec.iconImage && el.setAttribute("icon-image", spec.iconImage), spec.disabled && spec.title && el.setAttribute("aria-description", spec.title);
  let small = spec.size === "small";
  menu ? small ? el.style.setProperty("--office-target-size", "var(--office-control-height)") : el.setAttribute("variant", "stacked") : el.setAttribute("size", small ? "small" : "large"), spec.disabled && el.setAttribute("disabled", "");
  for (let item of spec.items ?? []) {
    let entry = doc.createElement("office-ui-menu-item");
    entry.setAttribute("command", item.id), entry.dataset.addInCommand = item.id, entry.setAttribute("label", item.label), item.title && entry.setAttribute("title", item.title), item.icon && entry.setAttribute("icon", item.icon), item.disabled && entry.setAttribute("disabled", ""), el.append(entry);
  }
  return el;
}
function group(doc, spec) {
  let el = doc.createElement("office-ui-ribbon-group");
  el.setAttribute("label", spec.label);
  let column;
  for (let command of spec.commands) {
    if (command.size !== "small") {
      column = void 0, el.append(button(doc, command));
      continue;
    }
    (!column || column.childElementCount >= SMALL_ROWS) && (column = doc.createElement("office-ui-ribbon-stack"), el.append(column)), column.append(button(doc, command));
  }
  return el;
}
var ownTabs = (ribbon) => new Set(
  [...ribbon.children].flatMap(
    (child) => child instanceof HTMLElement && child.dataset.ribbonTab && !("addIn" in child.dataset) ? [child.dataset.ribbonTab] : []
  )
), shown = /* @__PURE__ */ new WeakMap(), MANIFEST_TABS = /* @__PURE__ */ Symbol.for("office-ui.manifest-ribbon-tabs"), TAB_INPUTS = /* @__PURE__ */ Symbol.for("office-ui.ribbon-add-in-inputs");
function syncInstalledRibbonTabs(ribbon, tabs) {
  ribbon[MANIFEST_TABS] = tabs;
  let inputs = ribbon[TAB_INPUTS];
  inputs && syncRibbonAddIns(ribbon, inputs.tabs, inputs.options);
}
var addInPanels = (ribbon) => [...ribbon.children].filter(
  (child) => child instanceof HTMLElement && "addIn" in child.dataset
);
function syncRibbonAddIns(ribbon, tabs, options = {}) {
  let doc = ribbon.ownerDocument;
  ribbon[TAB_INPUTS] = { tabs, options };
  let accepted = acceptedRibbonAddIns(
    [...tabs, ...ribbon[MANIFEST_TABS] ?? []],
    ownTabs(ribbon)
  );
  accepted.length && defineRibbonAddInElements(doc.defaultView?.customElements);
  let ids = accepted.map((tab) => tab.id), look = JSON.stringify([options.panelClass ?? "", accepted]), current = new Map(accepted.map((tab) => [tab.id, tab])), existing = addInPanels(ribbon), before = shown.get(ribbon);
  if (shown.set(ribbon, { look, tabs: current }), before?.look === look && existing.length === ids.length && existing.every((panel, index) => panel.dataset.ribbonTab === ids[index]))
    return ids;
  for (let panel of existing) panel.remove();
  for (let tab of accepted) {
    let panel = doc.createElement("div");
    options.panelClass && (panel.className = options.panelClass), panel.id = `add-in-${tab.id}-panel`, panel.dataset.addIn = "", panel.dataset.ribbonTab = tab.id, panel.dataset.label = tab.label, tab.keytip && (panel.dataset.tabKeytip = tab.keytip);
    let groups = tab.groups.map((spec) => group(doc, spec));
    panel.append(...options.wrap ? options.wrap(doc, tab, groups) : groups), panel.addEventListener("office-command", (event) => {
      event.stopPropagation();
      let id = event.detail?.command, latest = shown.get(ribbon)?.tabs.get(tab.id), command = latest && findRibbonAddInCommand(latest, id);
      command && (command.run?.(), ribbon.dispatchEvent(
        new CustomEvent(RIBBON_ADD_IN_EVENT, {
          detail: { tab: tab.id, command: command.id },
          bubbles: true,
          composed: true
        })
      ));
    }), ribbon.append(panel);
  }
  return ids;
}

export { defineRibbonAddInElements, syncInstalledRibbonTabs, syncRibbonAddIns };
