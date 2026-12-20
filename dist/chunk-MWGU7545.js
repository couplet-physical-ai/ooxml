import { defineColorGrid } from './chunk-H3QEETLK.js';
import { showInTopLayer, placePopover, hideFromTopLayer, centreInList } from './chunk-QHBIZZ3I.js';
import { composedWithin } from './chunk-5M7LW5LN.js';
import { getIcon } from './chunk-BLDJNF5J.js';
import { ICON_PATHS, ICON_ACCENTS } from 'ooxml-core/xlsx/ui';
import { DEFAULT_THEME, resolveColor } from 'ooxml-core/xlsx';

var NS = "http://www.w3.org/2000/svg", STROKE = 1.7;
function registerRibbonIcon(name, path) {
  return !name || !path ? false : (ICON_PATHS[name] = path, true);
}
function ribbonIcon(doc, name, size = 16) {
  let svg = doc.createElementNS(NS, "svg");
  if (svg.setAttribute("width", String(size)), svg.setAttribute("height", String(size)), svg.setAttribute("aria-hidden", "true"), svg.classList.add("ribbon-icon"), !name) return svg;
  svg.dataset.icon = name;
  let accent = ICON_ACCENTS[name];
  accent && (svg.dataset.accent = accent);
  let local = ICON_PATHS[name], shared = local ? void 0 : getIcon(name);
  svg.setAttribute("viewBox", local ? "0 0 24 24" : shared?.viewBox ?? "0 0 20 20");
  let d = local ?? shared?.d;
  if (!d) return svg;
  let path = doc.createElementNS(NS, "path");
  return path.setAttribute("d", d), path.setAttribute("fill", "none"), path.setAttribute("stroke", "currentColor"), path.setAttribute("stroke-width", String(local ? STROKE : 1.5)), path.setAttribute("stroke-linecap", "round"), path.setAttribute("stroke-linejoin", "round"), svg.append(path), svg;
}

// src/xlsx/ribbon/popover.ts
var closeOpen, open;
function closeRibbonPopover(scope) {
  (!scope || composedWithin(open, scope)) && closeOpen?.();
}
function mountPopover(anchor, pop, expanded = anchor, onClose) {
  let wasOpen = expanded.getAttribute("aria-expanded") === "true";
  if (closeOpen?.(), wasOpen) return false;
  let doc = anchor.ownerDocument, view = doc.defaultView, box = anchor.getBoundingClientRect();
  pop.style.left = `${Math.max(4, box.left)}px`, pop.style.top = `${box.bottom + 2}px`;
  let root = anchor.getRootNode();
  (root instanceof ShadowRoot ? root : doc.body).append(pop), showInTopLayer(pop), placePopover(pop, box), expanded.setAttribute("aria-expanded", "true"), open = pop;
  let outside = (event) => {
    let path = event.composedPath();
    !path.includes(pop) && !path.includes(anchor) && closeOpen?.();
  }, escape = (event) => {
    event.key === "Escape" && (event.stopPropagation(), closeOpen?.(), expanded.focus());
  }, resized = () => closeOpen?.();
  return doc.addEventListener("pointerdown", outside, true), doc.addEventListener("keydown", escape, true), view?.addEventListener("resize", resized), closeOpen = () => {
    let active = root instanceof ShadowRoot ? root.activeElement : doc.activeElement, restoreFocus = active !== null && pop.contains(active);
    doc.removeEventListener("pointerdown", outside, true), doc.removeEventListener("keydown", escape, true), view?.removeEventListener("resize", resized), hideFromTopLayer(pop), pop.remove(), expanded.setAttribute("aria-expanded", "false"), closeOpen = open = void 0, restoreFocus && expanded.isConnected && expanded.focus({ preventScroll: true }), onClose?.();
  }, true;
}
function arrowNavigation(container, selector) {
  container.addEventListener("keydown", (event) => {
    let items = [...container.querySelectorAll(selector)].filter(
      (item) => !item.disabled
    );
    if (!items.length) return;
    let at = items.indexOf(event.target), next = event.key === "ArrowDown" ? at + 1 : event.key === "ArrowUp" ? at - 1 : event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : Number.NaN;
    Number.isNaN(next) || (event.preventDefault(), items[(next + items.length) % items.length]?.focus());
  });
}
function openMenu(anchor, entries, label = "") {
  let doc = anchor.ownerDocument, pop = doc.createElement("div");
  pop.className = "ribbon-popover ribbon-menu-list", pop.setAttribute("role", "menu"), label && pop.setAttribute("aria-label", label);
  for (let entry of entries) {
    if ("separator" in entry) {
      let line = doc.createElement("div");
      line.setAttribute("role", "separator"), pop.append(line);
      continue;
    }
    let item = doc.createElement("button");
    item.type = "button", item.setAttribute("role", entry.checked === void 0 ? "menuitem" : "menuitemcheckbox"), entry.checked !== void 0 && item.setAttribute("aria-checked", String(entry.checked)), item.disabled = entry.disabled ?? false, item.disabled && entry.reason && (item.title = entry.reason, item.setAttribute("aria-description", entry.reason));
    let icon = doc.createElement("span");
    icon.className = "ribbon-menu-icon", entry.icon && icon.append(ribbonIcon(doc, entry.icon, 16));
    let text = doc.createElement("span");
    if (text.textContent = entry.label, item.append(icon, text), entry.shortcut) {
      let keys = doc.createElement("span");
      keys.className = "ribbon-menu-shortcut", keys.textContent = entry.shortcut, item.append(keys);
    }
    item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
      closeRibbonPopover(), entry.run();
    }), pop.append(item);
  }
  return arrowNavigation(pop, '[role^="menuitem"]'), mountPopover(anchor, pop) ? (pop.querySelector('[role^="menuitem"]:not(:disabled)')?.focus(), pop) : null;
}
function openList(anchor, items, current, choose, options = {}) {
  let doc = anchor.ownerDocument, pop = doc.createElement("div");
  pop.className = "ribbon-popover ribbon-list", pop.setAttribute("role", "listbox");
  for (let { value, label } of items) {
    let item = doc.createElement("button");
    item.type = "button", item.setAttribute("role", "option"), item.textContent = label, item.setAttribute("aria-selected", String(value === current)), options.preview && (item.style.fontFamily = `"${value}", sans-serif`), item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
      closeRibbonPopover(), choose(value);
    }), pop.append(item);
  }
  if (arrowNavigation(pop, '[role="option"]'), !mountPopover(anchor, pop, options.expanded ?? anchor)) return;
  let selected = pop.querySelector('[aria-selected="true"]') ?? pop.querySelector('[role="option"]');
  selected && centreInList(pop, selected), selected?.focus({ preventScroll: true });
}

// src/xlsx/ribbon/color-grid.ts
var THEME_COLUMNS = [
  "Background 1",
  "Text 1",
  "Background 2",
  "Text 2",
  "Accent 1",
  "Accent 2",
  "Accent 3",
  "Accent 4",
  "Accent 5",
  "Accent 6"
], STANDARD_COLORS = [
  ["C00000", "Dark Red"],
  ["FF0000", "Red"],
  ["FFC000", "Orange"],
  ["FFFF00", "Yellow"],
  ["92D050", "Light Green"],
  ["00B050", "Green"],
  ["00B0F0", "Light Blue"],
  ["0070C0", "Blue"],
  ["002060", "Dark Blue"],
  ["7030A0", "Purple"]
];
function cssColor(color, theme = DEFAULT_THEME) {
  return resolveColor(color, theme) ?? "transparent";
}
var hex = (css) => {
  let digits = css?.replace(/^#/, "").slice(-6);
  return digits && /^[0-9a-f]{6}$/i.test(digits) ? `#${digits.toLowerCase()}` : void 0;
};
function excelColorGrid(doc, theme, t, options = {}) {
  defineColorGrid();
  let grid = doc.createElement("office-ui-color-grid");
  return grid.themeColors = THEME_COLUMNS.map((_, slot) => hex(resolveColor({ theme: slot }, theme))), grid.themeNames = THEME_COLUMNS.map((name) => t(name)), grid.variantLabel = (column, variant) => `${column}, ${t(variant.kind === "lighter" ? "Lighter {percent}%" : "Darker {percent}%", {
    percent: variant.percent
  })}`, grid.standardColors = STANDARD_COLORS.map(([rgb, name]) => ({
    hex: `#${rgb.toLowerCase()}`,
    label: t(name)
  })), grid.themeHeading = t("Theme Colors"), grid.standardHeading = t("Standard Colors"), options.label && (grid.label = options.label), options.noneLabel && (grid.automaticLabel = t(options.noneLabel)), options.moreLabel && (grid.moreLabel = t(options.moreLabel)), grid;
}
function pickedExcelColor(pick, alpha = false) {
  if (pick.source === "automatic" || pick.source === "none") return;
  if (pick.source === "theme" && pick.theme) {
    let variant = pick.theme.variant, tint = variant ? (variant.kind === "lighter" ? 1 : -1) * (variant.percent / 100) : 0;
    return tint ? { theme: pick.theme.column, tint } : { theme: pick.theme.column };
  }
  let rgb = pick.color.slice(1).toUpperCase();
  return { rgb: alpha ? `FF${rgb}` : rgb };
}
function excelGridValue(color, theme) {
  return (color ? hex(resolveColor(color, theme)) : void 0) ?? "automatic";
}
function openColorGrid(anchor, choose, options) {
  let theme = options.theme ?? DEFAULT_THEME, doc = anchor.ownerDocument, pop = doc.createElement("div");
  pop.className = "ribbon-popover color-grid";
  let pick = (color) => {
    closeRibbonPopover(), choose(color);
  }, grid = excelColorGrid(doc, theme, options.t, {
    ...options.automaticLabel ? { noneLabel: options.automaticLabel } : {},
    moreLabel: "More Colors..."
  }), input = doc.createElement("input");
  input.type = "color", input.className = "color-grid-input", input.tabIndex = -1, input.addEventListener("change", () => pick({ rgb: input.value.slice(1).toUpperCase() })), grid.addEventListener(
    "office-color-pick",
    (event) => pick(pickedExcelColor(event.detail))
  ), grid.addEventListener("office-color-more", () => input.click()), pop.addEventListener("mousedown", (event) => event.preventDefault()), pop.append(grid, input), mountPopover(anchor, pop) && grid.focus();
}

export { arrowNavigation, closeRibbonPopover, cssColor, excelColorGrid, excelGridValue, mountPopover, openColorGrid, openList, openMenu, pickedExcelColor, registerRibbonIcon, ribbonIcon };
