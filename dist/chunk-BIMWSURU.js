import { mountPopover, closeRibbonPopover } from './chunk-YT74G3VA.js';
import { localeOf, translate } from './chunk-Z7YCQDRB.js';
import { defineColorGrid } from './chunk-H3QEETLK.js';
import { wordThemePickerPalette, wordThemePickerReference } from 'ooxml-core/docx/ui';

var THEME = [
  ["#ffffff", "White, Background 1"],
  ["#000000", "Black, Text 1"],
  ["#e7e6e6", "Light Gray, Background 2"],
  ["#44546a", "Blue-Gray, Text 2"],
  ["#4472c4", "Blue, Accent 1"],
  ["#ed7d31", "Orange, Accent 2"],
  ["#a5a5a5", "Gray, Accent 3"],
  ["#ffc000", "Gold, Accent 4"],
  ["#5b9bd5", "Blue, Accent 5"],
  ["#70ad47", "Green, Accent 6"]
], STANDARD = [
  ["#c00000", "Dark Red"],
  ["#ff0000", "Red"],
  ["#ffc000", "Orange"],
  ["#ffff00", "Yellow"],
  ["#92d050", "Light Green"],
  ["#00b050", "Green"],
  ["#00b0f0", "Light Blue"],
  ["#0070c0", "Blue"],
  ["#002060", "Dark Blue"],
  ["#7030a0", "Purple"]
], SLOT_NAMES = [
  "design.light1",
  "design.dark1",
  "design.light2",
  "design.dark2",
  "design.accent1",
  "design.accent2",
  "design.accent3",
  "design.accent4",
  "design.accent5",
  "design.accent6"
];
function documentTheme(anchor) {
  let detail = {};
  return anchor.dispatchEvent(
    new CustomEvent("docx-document-theme", { bubbles: true, composed: true, detail })
  ), detail.theme;
}
function openColorGridPopover(anchor, choose, options = {}) {
  let locale = localeOf(anchor), say = (text) => translate(locale, text);
  defineColorGrid();
  let pop = document.createElement("div");
  pop.className = "ribbon-popover color-grid";
  let pick = (value, theme) => {
    closeRibbonPopover(), choose(value, theme);
  }, grid = document.createElement("office-ui-color-grid"), palette = wordThemePickerPalette(options.theme ?? documentTheme(anchor)), names = palette.every((column, index) => column.base.hex === THEME[index]?.[0]) ? THEME.map(([, name]) => say(name)) : SLOT_NAMES.map((key) => translate(locale, key));
  grid.palette = palette.map((column, index) => ({
    ...column,
    name: names[index],
    base: { ...column.base, label: names[index] },
    variants: column.variants.map((swatch) => ({ ...swatch, label: names[index] }))
  })), grid.standardColors = STANDARD.map(([hex, name]) => ({ hex, label: say(name) })), grid.themeHeading = say("Theme Colors"), grid.standardHeading = say("Standard Colors"), grid.moreLabel = say("More Colors\u2026"), options.noneLabel && (grid.noneLabel = say(options.noneLabel));
  let input = Object.assign(document.createElement("input"), { type: "color" });
  if (input.className = "color-grid-input", input.tabIndex = -1, input.addEventListener("change", () => pick(input.value)), grid.addEventListener("office-color-pick", (event) => {
    let { color, theme } = event.detail;
    pick(color, theme && wordThemePickerReference(theme.column, theme.variant));
  }), grid.addEventListener("office-color-more", () => input.click()), pop.addEventListener("mousedown", (event) => event.preventDefault()), pop.append(grid, input), !mountPopover(anchor, pop, anchor)) return;
  anchor.closest("office-ui-dialog")?.append(pop);
  let box = anchor.getBoundingClientRect();
  pop.style.left = `${Math.max(4, box.left - 120)}px`, grid.focus({ preventScroll: true });
}

export { openColorGridPopover };
