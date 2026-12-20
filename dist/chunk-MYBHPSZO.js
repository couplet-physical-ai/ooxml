import { openColorGridPopover } from './chunk-BIMWSURU.js';
import { openSwatchPopover } from './chunk-YT74G3VA.js';
import { ribbonIcon } from './chunk-AIVGOBMC.js';
import { emit } from './chunk-KGFONXPF.js';
import { writeLargeCaption } from './chunk-Z7YCQDRB.js';
import { strings } from './chunk-H5AT22L4.js';
import { swatchColor } from 'ooxml-core/docx/ui';

var button = (label, text, action, className = "") => {
  let el = document.createElement("button");
  return el.type = "button", el.textContent = text, el.setAttribute("aria-label", label), action?.type !== "officeAddIns" && el.addEventListener("mousedown", (event) => event.preventDefault()), action ? el.dataset.action = JSON.stringify(action) : (el.disabled = true, el.dataset.unavailable = ""), className && (el.className = className), el;
}, select = (label, values, action) => {
  let el = document.createElement("select");
  el.setAttribute("aria-label", label);
  let stableControlClass = {
    "Font family": "font-family-select",
    "Font size": "font-size-select",
    "Spacing after": "spacing-select",
    "Spacing before": "spacing-select",
    "Line spacing": "line-spacing-select"
  };
  stableControlClass[label] && el.classList.add(stableControlClass[label]);
  for (let [value, text] of values) {
    let option = document.createElement("option");
    option.value = value, option.textContent = text, el.append(option);
  }
  return el.dataset.action = "select", el.addEventListener("change", () => emit(el, "ribbon-action", action(el.value))), el;
}, menuSelect = (label, icon, values, action, options = {}) => menuAround(select(label, values, action), label, icon, options), splitInline = (main, menuLabel, values, action) => {
  let wrap = document.createElement("div");
  wrap.className = "ribbon-split-inline";
  let control = select(menuLabel, values, action);
  control.title = menuLabel, control.classList.add("ribbon-menu-input"), control.selectedIndex = -1, control.addEventListener("change", () => control.selectedIndex = -1);
  let caret = document.createElement("span");
  return caret.className = "ribbon-menu ribbon-menu-caret", caret.append(ribbonIcon("caret", 12), control), wrap.append(main, caret), wrap;
}, menuAround = (control, label, icon, options = {}) => {
  let wrap = document.createElement("div");
  if (wrap.className = "ribbon-menu", options.compact && wrap.classList.add("ribbon-menu-compact"), options.inline && wrap.classList.add("ribbon-menu-inline"), control.title = label, control.classList.add("ribbon-menu-input"), wrap.append(ribbonIcon(icon, options.compact || options.inline ? 16 : 28)), !options.compact) {
    let caption = document.createElement("span");
    caption.textContent = options.caption ?? label, wrap.append(caption);
  }
  return wrap.append(ribbonIcon("caret", 12), control), options.momentary && (control.selectedIndex = -1, control.addEventListener("change", () => control.selectedIndex = -1)), wrap;
}, spinner = (label, action, options) => {
  let wrap = document.createElement("label");
  wrap.className = "ribbon-spinner";
  let text = document.createElement("span");
  text.textContent = options.caption ?? label;
  let input = document.createElement("input");
  return input.type = "number", input.min = String(options.min), input.max = String(options.max), input.step = String(options.step), input.setAttribute("aria-label", label), options.caption && (input.title = label), input.addEventListener("change", () => {
    input.value !== "" && input.checkValidity() && emit(input, "ribbon-action", action(Number(input.value)));
  }), wrap.append(text, input), wrap;
}, launcher = (label, action) => {
  let el = button(label, "", action, "ribbon-launcher");
  return el.title = label, el.append(ribbonIcon("launcher", 10)), el;
}, group = (label, ...children) => {
  let el = document.createElement("div");
  return el.className = "ribbon-group", el.dataset.label = label, el.dataset.caption = label, el.setAttribute("role", "group"), el.setAttribute("aria-label", `${label} controls`), el.append(...children), el;
}, row = (...children) => {
  let el = document.createElement("div");
  return el.className = "ribbon-row", el.append(...children), el;
}, tool = (label, icon, action, options = {}) => {
  let el = button(options.name ? strings.en[options.name] : label, "", action, options.className);
  if (options.name && (el.dataset.localearialabel = label, el.dataset.localename = options.name), el.title = action ? label : options.unavailableReason ?? "Not available in this editor", !action && options.unavailableReason && (el.dataset.localeariadescription = options.unavailableReason), el.classList.add(
    options.large ? "ribbon-large" : options.inline ? "ribbon-inline" : "ribbon-small"
  ), el.append(ribbonIcon(icon, options.large ? 28 : 16)), options.large || options.inline) {
    let caption = document.createElement("span");
    options.large ? writeLargeCaption(caption, options.caption ?? label) : caption.textContent = options.caption ?? label, el.append(caption);
  }
  return el;
}, stack = (...children) => {
  let el = document.createElement("div");
  return el.className = "ribbon-stack", el.append(...children), el;
}, colorSplit = (label, icon, choices, action, initial, grid) => {
  let wrap = document.createElement("div");
  wrap.className = "ribbon-split";
  let main = button(label, "", action(initial));
  main.removeAttribute("data-action"), main.title = label, main.classList.add("ribbon-small", "ribbon-color"), main.dataset.value = initial, main.append(ribbonIcon(icon, 16));
  let setBar = (value) => {
    main.dataset.value = value, main.style.setProperty("--bar", swatchColor(value));
  };
  setBar(initial);
  let theme, apply = (value, reference) => {
    theme = reference, setBar(value), emit(main, "ribbon-action", action(value, reference));
  };
  main.addEventListener("click", () => apply(main.dataset.value ?? initial, theme));
  let caret = document.createElement("button");
  return caret.type = "button", caret.className = "ribbon-caret", caret.dataset.splitCaret = "", caret.setAttribute("aria-haspopup", "true"), caret.title = `${label} options`, caret.append(ribbonIcon("caret", 12)), caret.addEventListener("mousedown", (event) => event.preventDefault()), caret.addEventListener(
    "click",
    () => grid ? openColorGridPopover(caret, apply, grid) : openSwatchPopover(caret, choices, (value) => apply(value))
  ), wrap.append(main, caret), wrap;
};

export { colorSplit, group, launcher, menuSelect, row, select, spinner, splitInline, stack, tool };
