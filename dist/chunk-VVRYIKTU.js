// src/visio/viewer-dialog.ts
var ViewerDialog = class {
  dialog;
  body;
  error;
  buttons = /* @__PURE__ */ new Map();
  constructor(root, className, heading, buttons, press) {
    let doc = root.ownerDocument;
    this.dialog = doc.createElement("office-ui-dialog"), this.dialog.className = `viewer-dialog ${className}`, this.dialog.setAttribute("heading", heading), this.body = doc.createElement("div"), this.body.className = "viewer-dialog-body", this.error = doc.createElement("p"), this.error.setAttribute("role", "alert"), this.dialog.append(this.body, this.error);
    for (let name of buttons) {
      let button = doc.createElement("office-ui-button");
      button.slot = "footer", button.setAttribute("label", name), button.setAttribute("command", `${className}-${name.toLowerCase().replace(/\W+/g, "-")}`), button.addEventListener("office-command", () => {
        button.disabled || press(name);
      }), this.buttons.set(name, button), this.dialog.append(button);
    }
    root.append(this.dialog);
  }
  get open() {
    return this.dialog.open;
  }
  show() {
    this.error.textContent = "", this.dialog.show();
  }
  close() {
    this.dialog.close();
  }
  busy(value) {
    for (let control of this.body.querySelectorAll("input, select, button"))
      control.disabled = value || control.dataset.unavailable !== void 0;
    for (let button of this.buttons.values()) button.disabled = value;
  }
};
function choice(doc, type, name, value, label) {
  let row = doc.createElement("label");
  row.className = "viewer-dialog-choice";
  let input = doc.createElement("input");
  return input.type = type, input.name = name, input.value = value, row.append(input, label), { row, input };
}
function fieldset(doc, legend, ...children) {
  let set = doc.createElement("fieldset"), caption = doc.createElement("legend");
  return caption.textContent = legend, set.append(caption, ...children), set;
}

export { ViewerDialog, choice, fieldset };
