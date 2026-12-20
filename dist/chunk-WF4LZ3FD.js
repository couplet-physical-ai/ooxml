import { nextEnabledIndex } from './chunk-U4YVPWTS.js';

// src/xlsx/dialogs/fields.ts
var make = (ctx, tag, className) => {
  let el2 = ctx.host.ownerDocument.createElement(tag);
  return className && (el2.className = className), el2;
}, el = make, uid = 0, nextId = (prefix) => `xve-${prefix}-${++uid}`;
function field(ctx, label, control) {
  let wrapper = make(ctx, "label", "xve-field"), text2 = make(ctx, "span", "xve-field-label");
  return text2.textContent = ctx.t(label), control.setAttribute("aria-label", ctx.t(label)), wrapper.append(text2, control), wrapper;
}
function textInput(ctx, value = "", name) {
  let input = make(ctx, "input", "xve-input");
  return input.type = "text", input.value = value, name && (input.name = name), input;
}
function numberInput(ctx, value, min, max, step = 1) {
  let input = make(ctx, "input", "xve-input xve-input-number");
  return input.type = "number", input.min = String(min), input.max = String(max), input.step = String(step), input.value = String(value), input;
}
function textArea(ctx, value = "", rows = 3) {
  let area = make(ctx, "textarea", "xve-input");
  return area.rows = rows, area.value = value, area;
}
function select(ctx, options, value, raw = false) {
  let sel = make(ctx, "select", "xve-input");
  for (let [v, label] of options) {
    let option = make(ctx, "option");
    option.value = v, option.textContent = raw ? label : ctx.t(label), sel.append(option);
  }
  return value !== void 0 && (sel.value = value), sel;
}
function checkbox(ctx, label, checked = false) {
  let wrapper = make(ctx, "label", "xve-check"), input = make(ctx, "input");
  input.type = "checkbox", input.checked = checked, input.setAttribute("aria-label", ctx.t(label));
  let text2 = make(ctx, "span");
  return text2.textContent = ctx.t(label), wrapper.append(input, text2), { wrapper, input };
}
function radios(ctx, legend, options, value) {
  let name = nextId("radio"), inputs = [], set = make(ctx, "fieldset", "xve-fieldset"), title = make(ctx, "legend");
  title.textContent = ctx.t(legend), set.append(title);
  for (let [v, label] of options) {
    let wrapper = make(ctx, "label", "xve-check"), input = make(ctx, "input");
    input.type = "radio", input.name = name, input.value = v, input.checked = v === value, input.setAttribute("aria-label", ctx.t(label));
    let text2 = make(ctx, "span");
    text2.textContent = ctx.t(label), wrapper.append(input, text2), set.append(wrapper), inputs.push(input);
  }
  return {
    element: set,
    inputs,
    get: () => inputs.find((i) => i.checked)?.value ?? value,
    set(v) {
      for (let input of inputs) input.checked = input.value === v;
    }
  };
}
function fieldset(ctx, legend, ...children) {
  let set = make(ctx, "fieldset", "xve-fieldset"), title = make(ctx, "legend");
  return title.textContent = ctx.t(legend), set.append(title, ...children), set;
}
function row(ctx, ...children) {
  let div = make(ctx, "div", "xve-row");
  return div.append(...children), div;
}
function text(ctx, key, className = "xve-note", vars) {
  let p = make(ctx, "p", className);
  return p.textContent = ctx.t(key, vars), p;
}
function listBox(ctx, label, onChange, onActivate) {
  let box = make(ctx, "div", "xve-listbox");
  box.setAttribute("role", "listbox"), box.setAttribute("aria-label", ctx.t(label)), box.tabIndex = 0;
  let selected, options = () => [...box.querySelectorAll('[role="option"]')], choose = (value, notify = true) => {
    selected = value;
    for (let option of options()) {
      let on = option.dataset.value === value;
      option.setAttribute("aria-selected", String(on)), on && (box.setAttribute("aria-activedescendant", option.id), option.scrollIntoView?.({ block: "nearest" }));
    }
    notify && onChange?.(value);
  };
  return box.addEventListener("keydown", (event) => {
    let list = options(), index = list.findIndex((o) => o.dataset.value === selected), move = (to) => {
      let next = list[Math.max(0, Math.min(list.length - 1, to))];
      next?.dataset.value !== void 0 && choose(next.dataset.value);
    };
    if (event.key === "ArrowDown") move(index + 1);
    else if (event.key === "ArrowUp") move(index - 1);
    else if (event.key === "Home") move(0);
    else if (event.key === "End") move(list.length - 1);
    else if (event.key === "Enter" && selected !== void 0 && onActivate) onActivate(selected);
    else return;
    event.preventDefault(), event.stopPropagation();
  }), {
    element: box,
    setItems(items, raw = true) {
      box.replaceChildren(
        ...items.map(([value, text2]) => {
          let option = make(ctx, "div", "xve-option");
          return option.setAttribute("role", "option"), option.id = nextId("opt"), option.dataset.value = value, option.textContent = raw ? text2 : ctx.t(text2), option.addEventListener("click", () => choose(value)), option.addEventListener("dblclick", () => onActivate?.(value)), option;
        })
      ), selected !== void 0 && items.some(([v]) => v === selected) ? choose(selected, false) : (selected = void 0, box.removeAttribute("aria-activedescendant"));
    },
    value: () => selected,
    select: (value) => choose(value)
  };
}
function tabs(ctx, pages, initial) {
  let wrapper = make(ctx, "div", "xve-tabs"), list = make(ctx, "div", "xve-tablist");
  list.setAttribute("role", "tablist");
  let buttons = [], current = initial ?? pages[0]?.id ?? "", show = (id) => {
    current = id, pages.forEach((page, i) => {
      let on = page.id === id, b = buttons[i];
      b && (b.setAttribute("aria-selected", String(on)), b.tabIndex = on ? 0 : -1), page.panel.hidden = !on;
    });
  };
  return pages.forEach((page, i) => {
    let b = make(ctx, "button", "xve-tab");
    b.type = "button", b.id = nextId("tab"), b.setAttribute("role", "tab"), b.dataset.tab = page.id, b.textContent = ctx.t(page.label), page.panel.setAttribute("role", "tabpanel"), page.panel.setAttribute("aria-labelledby", b.id), page.panel.classList.add("xve-tabpanel"), b.addEventListener("click", () => show(page.id)), b.addEventListener("keydown", (event) => {
      let delta = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0;
      if (!delta) return;
      event.preventDefault();
      let next = buttons[nextEnabledIndex(buttons, i, delta)];
      !next || next === b || (next.click(), next.focus());
    }), buttons.push(b), list.append(b);
  }), wrapper.append(list, ...pages.map((p) => p.panel)), show(current), { element: wrapper, show, current: () => current };
}
function panel(ctx, ...children) {
  let div = make(ctx, "div");
  return div.append(...children), div;
}
function invalid(ctx, control, message, vars) {
  control.setAttribute("aria-invalid", "true"), ctx.toast(ctx.t(message, vars), "warning"), control.focus();
}

export { checkbox, el, field, fieldset, invalid, listBox, nextId, numberInput, panel, radios, row, select, tabs, text, textArea, textInput };
