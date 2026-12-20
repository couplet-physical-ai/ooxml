// src/docx/dialog-fields.ts
function labelled(label, control) {
  let wrapper = document.createElement("label"), text = document.createElement("span");
  return text.textContent = label, control.setAttribute("aria-label", label), wrapper.append(text, control), wrapper;
}
function textInput(options = {}) {
  let input = document.createElement("input");
  return input.type = "text", options.inputMode && (input.inputMode = options.inputMode), input;
}
function listInput(values) {
  let input = textInput(), list = document.createElement("datalist");
  list.id = `dve-list-${Math.random().toString(36).slice(2, 8)}`;
  for (let value of values) list.append(new Option(value));
  return input.setAttribute("list", list.id), { input, list };
}
function numberInput(min, max, step) {
  let input = document.createElement("input");
  return input.type = "number", input.min = String(min), input.max = String(max), input.step = String(step), input;
}
function selectOf(options) {
  let select = document.createElement("select");
  for (let [value, label] of options) select.append(new Option(label, value));
  return select;
}
function checkbox(label) {
  let wrapper = document.createElement("label");
  wrapper.className = "dve-dialog-check";
  let input = document.createElement("input");
  input.type = "checkbox";
  let text = document.createElement("span");
  return text.textContent = label, input.setAttribute("aria-label", label), wrapper.append(input, text), { wrapper, input };
}
function fieldset(legend, ...children) {
  let set = document.createElement("fieldset");
  set.className = "dve-dialog-fieldset";
  let title = document.createElement("legend");
  return title.textContent = legend, set.append(title, ...children), set;
}
function row(...children) {
  let el = document.createElement("div");
  return el.className = "dve-dialog-row dve-dialog-cols", el.style.setProperty("--cols", String(children.length)), el.append(...children), el;
}
function dialogButton(label, primary = false) {
  let button = document.createElement("button");
  return button.type = "button", button.textContent = label, primary && (button.className = "dve-dialog-primary"), button;
}
function setTriState(input, value) {
  input.indeterminate = value === null, input.checked = value === true;
}
function setDisabledReason(control, reason, title = "") {
  control.disabled = reason !== void 0, control.title = reason ?? title, reason !== void 0 ? control.setAttribute("aria-description", reason) : control.removeAttribute("aria-description");
}

export { checkbox, dialogButton, fieldset, labelled, listInput, numberInput, row, selectOf, setDisabledReason, setTriState, textInput };
