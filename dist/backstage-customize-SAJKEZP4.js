import { readRibbonLayout, groupsOf, groupKey, commandUnits, LISTED_CONTROLS, ribbonControlId, arrangeRibbon, EMPTY_RIBBON_LAYOUT, writeRibbonLayout, moveKey } from './chunk-WOFLDOT6.js';
import './chunk-6IHET2RT.js';
import { panelsOf } from './chunk-PRM37JPW.js';
import './chunk-AIVGOBMC.js';
import './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-T6EMGSYR.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { interpolate } from 'ooxml-core/i18n';

function moveButton(t, name, by, disabled, run) {
  let button = document.createElement("button");
  button.type = "button", button.className = "dve-customize-move", button.dataset.move = by < 0 ? "up" : "down";
  let label = interpolate(t(by < 0 ? "Move {command} up" : "Move {command} down"), {
    command: name
  });
  return button.setAttribute("aria-label", label), button.title = label, button.textContent = by < 0 ? "\u2191" : "\u2193", button.disabled = disabled, button.addEventListener("click", run), button;
}
function renderCustomizeRibbon(host, handlers, t) {
  let ribbon = handlers.ribbon(), layout = readRibbonLayout(), hidden = /* @__PURE__ */ new Set([...handlers.hiddenActions(), ...layout.hidden]), policy = new Set(handlers.customization().hiddenActions), seen = /* @__PURE__ */ new Set(), boxes = [], commit = () => {
    let unchecked = boxes.filter((b) => !b.input.checked).map((b) => b.id);
    writeRibbonLayout({ ...readRibbonLayout(), hidden: unchecked }), handlers.setHiddenActions(unchecked);
  }, redraw = (focus) => {
    renderCustomizeRibbon(host, handlers, t);
    let [base, by] = [
      focus.slice(0, focus.lastIndexOf("|")),
      focus.slice(focus.lastIndexOf("|") + 1)
    ], find = (key) => host.querySelector(`[data-focus-key="${CSS.escape(key)}"]`), pressed = find(focus);
    (pressed && !pressed.disabled ? pressed : find(`${base}|${by === "1" ? -1 : 1}`))?.focus();
  }, move = (update, focus) => {
    ribbon && (arrangeRibbon(ribbon, update(readRibbonLayout())), redraw(focus));
  }, sections = [];
  for (let panel of ribbon ? panelsOf(ribbon) : []) {
    let tab = panel.dataset.ribbonTab ?? "", tabSection = document.createElement("section");
    tabSection.className = "dve-customize-tab";
    let title = document.createElement("h3");
    title.textContent = panel.dataset.label ?? "", tabSection.append(title);
    let listed = [];
    for (let group of groupsOf(panel)) {
      let key = groupKey(panel, group), name = group.dataset.caption ?? group.dataset.label ?? "", list = document.createElement("fieldset");
      list.className = "dve-customize-group", list.dataset.group = key;
      let legend = document.createElement("legend"), caption = document.createElement("span");
      caption.textContent = name, legend.append(caption), list.append(legend);
      let column = document.createElement("div");
      column.className = "dve-customize-list";
      let entries = [];
      for (let { id, unit } of commandUnits(group)) {
        if (policy.has(id) || seen.has(id)) continue;
        let items = [];
        for (let control of unit.matches(LISTED_CONTROLS) ? [unit] : unit.querySelectorAll(LISTED_CONTROLS)) {
          let controlId = ribbonControlId(control);
          if (!controlId || seen.has(controlId) || policy.has(controlId)) continue;
          seen.add(controlId);
          let row = document.createElement("label");
          row.className = "dve-customize-row";
          let input = document.createElement("input");
          input.type = "checkbox", input.checked = !hidden.has(controlId), input.addEventListener("change", commit);
          let text = document.createElement("span");
          text.textContent = control.getAttribute("aria-label") ?? controlId, row.append(input, text), boxes.push({ id: controlId, input });
          let item = document.createElement("div");
          item.className = "dve-customize-item", item.append(row), items.push(item);
        }
        items.length && entries.push({ id, items });
      }
      let order = entries.map(({ id }) => id);
      entries.forEach(({ id, items }, index) => {
        let first = items[0], label = first.querySelector("span").textContent ?? id;
        for (let by of [-1, 1]) {
          let focusKey = `${key}|${id}|${by}`, button = moveButton(
            t,
            label,
            by,
            by < 0 ? index === 0 : index === order.length - 1,
            () => move(
              (current) => ({
                ...current,
                commands: { ...current.commands, [key]: moveKey(order, id, by) }
              }),
              focusKey
            )
          );
          button.dataset.focusKey = focusKey, first.append(button);
        }
        column.append(...items);
      }), entries.length && (list.append(column), listed.push({ key, list, name }));
    }
    let keys = listed.map(({ key }) => key);
    listed.forEach(({ key, list, name }, index) => {
      let legend = list.querySelector("legend");
      for (let by of [-1, 1]) {
        let button = moveButton(
          t,
          name,
          by,
          by < 0 ? index === 0 : index === keys.length - 1,
          () => move(
            (current) => ({
              ...current,
              groups: { ...current.groups, [tab]: moveKey(keys, key, by) }
            }),
            `${key}|${by}`
          )
        );
        button.dataset.focusKey = `${key}|${by}`, legend.append(button);
      }
      tabSection.append(list);
    }), tabSection.children.length > 1 && sections.push(tabSection);
  }
  let note = document.createElement("p");
  note.className = "dve-options-note", note.textContent = t("Choose which commands the ribbon shows.");
  let reset = document.createElement("button");
  reset.type = "button", reset.className = "dve-options-action", reset.textContent = t("Reset all customizations"), reset.addEventListener("click", () => {
    for (let box of boxes) box.input.checked = true;
    ribbon ? arrangeRibbon(ribbon, EMPTY_RIBBON_LAYOUT) : writeRibbonLayout(EMPTY_RIBBON_LAYOUT), handlers.setHiddenActions([]), renderCustomizeRibbon(host, handlers, t), host.querySelector(".dve-options-action")?.focus();
  }), host.replaceChildren(note, reset, ...sections);
}

export { renderCustomizeRibbon };
