import { localeOf, translate } from './chunk-Z7YCQDRB.js';
import { showInTopLayer, placePopover, hideFromTopLayer, centreInList } from './chunk-QHBIZZ3I.js';
import { composedWithin } from './chunk-5M7LW5LN.js';
import { swatchColor } from 'ooxml-core/docx/ui';

var close, popoverIds = 0, open;
function closeRibbonPopover(scope) {
  (!scope || composedWithin(open, scope)) && close?.();
}
function activeIn(root) {
  return root instanceof ShadowRoot ? root.activeElement : document.activeElement;
}
function focusAnchor(anchor, expanded) {
  expanded instanceof HTMLSelectElement ? expanded.focus({ preventScroll: true }) : anchor instanceof HTMLButtonElement ? anchor.focus({ preventScroll: true }) : anchor.querySelector("input")?.focus({ preventScroll: true });
}
function mountPopover(anchor, pop, expanded, align = "start", escaped) {
  let wasOpen = expanded.getAttribute("aria-expanded") === "true";
  if (close?.(), wasOpen) return false;
  let box = anchor.getBoundingClientRect();
  pop.style.left = `${Math.max(4, box.left)}px`, pop.style.top = `${box.bottom + 2}px`;
  let root = anchor.getRootNode();
  (root instanceof ShadowRoot ? root : document.body).append(pop), showInTopLayer(pop), placePopover(pop, box, align);
  let wasExpanded = expanded.getAttribute("aria-expanded");
  expanded.setAttribute("aria-expanded", "true"), pop.id ||= `ribbon-popover-${++popoverIds}`, expanded.setAttribute("aria-controls", pop.id), open = pop;
  let outside = (event) => {
    !event.composedPath().includes(pop) && !event.composedPath().includes(anchor) && close?.();
  }, escape = (event) => {
    event.key === "Escape" && (event.preventDefault(), event.stopPropagation(), close?.(), escaped?.() || focusAnchor(anchor, expanded));
  }, resized = () => {
    let restore = composedWithin(activeIn(root) ?? void 0, pop);
    close?.(), restore && anchor.isConnected && focusAnchor(anchor, expanded);
  };
  return document.addEventListener("pointerdown", outside, true), document.addEventListener("keydown", escape, true), window.addEventListener("resize", resized), close = () => {
    document.removeEventListener("pointerdown", outside, true), document.removeEventListener("keydown", escape, true), window.removeEventListener("resize", resized), hideFromTopLayer(pop), pop.remove(), wasExpanded === null ? expanded.removeAttribute("aria-expanded") : expanded.setAttribute("aria-expanded", wasExpanded), expanded.removeAttribute("aria-controls"), close = open = void 0;
  }, true;
}
function openSwatchPopover(anchor, choices, choose) {
  let locale = localeOf(anchor), pop = document.createElement("div");
  pop.className = "ribbon-popover", pop.setAttribute("role", "menu");
  for (let [value, name] of choices) {
    let item = document.createElement("button");
    item.type = "button", item.setAttribute("role", "menuitem");
    let label = translate(locale, name);
    item.setAttribute("aria-label", label), item.title = label, item.className = value === "none" ? "swatch swatch-none" : "swatch", item.style.setProperty("--swatch", swatchColor(value)), item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
      close?.(), choose(value);
    }), pop.append(item);
  }
  let box = anchor.getBoundingClientRect();
  mountPopover(anchor, pop, anchor), pop.style.left = `${Math.max(4, box.left - 60)}px`;
}
function openListPopover(anchor, items, current, preview, choose) {
  let pop = document.createElement("div");
  pop.className = "ribbon-popover ribbon-list", pop.setAttribute("role", "listbox");
  let buttons = items.map((value, index) => {
    let item = document.createElement("button");
    return item.type = "button", item.setAttribute("role", "option"), item.textContent = value, item.setAttribute(
      "aria-selected",
      String(typeof current == "number" ? index === current : value === current)
    ), preview && (item.style.fontFamily = `"${value}", sans-serif`), item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
      close?.(), choose(value, index);
    }), item.addEventListener("keydown", (event) => {
      let at = buttons.indexOf(item), next = event.key === "ArrowDown" ? at + 1 : event.key === "ArrowUp" ? at - 1 : Number.NaN;
      Number.isNaN(next) || (event.preventDefault(), buttons[(next + buttons.length) % buttons.length]?.focus());
    }), pop.append(item), item;
  });
  if (preview || (pop.style.minWidth = `${anchor.getBoundingClientRect().width}px`), !mountPopover(anchor, pop, anchor.querySelector("input") ?? anchor)) return;
  let target = buttons.find((item) => item.getAttribute("aria-selected") === "true") ?? buttons[0];
  target && (centreInList(pop, target), target.focus({ preventScroll: true }));
}

export { closeRibbonPopover, mountPopover, openListPopover, openSwatchPopover };
