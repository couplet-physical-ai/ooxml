import { createDialogShell, dialogActions, onDialogDismiss, localizeDialog, setDialogOpen, isDialogOpen } from './chunk-3KBFP3ZH.js';

// src/docx/insert-parts-form.ts
function formDialog(host, form) {
  let element = createDialogShell(form.title, `dve-format-dialog ${form.className}`), locale = "en", actions = dialogActions(form.cancel, form.ok), origin, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), origin?.isConnected ? origin.focus() : host.focus();
  }, validate = () => {
    form.ok.disabled = !form.valid();
  };
  for (let input of form.inputs)
    input.addEventListener("input", validate), input.addEventListener("change", validate);
  return form.cancel.addEventListener("click", hide), form.ok.addEventListener("click", () => {
    host.editable() && form.valid() && form.apply() && hide();
  }), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Escape" ? event.stopPropagation() : event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), form.ok.disabled || form.ok.click());
  }), {
    element,
    close: hide,
    get isOpen() {
      return isDialogOpen(element);
    },
    setLocale(next) {
      locale = next;
    },
    open(opener) {
      origin = opener, !(!host.editable() || !form.reset(locale)) && (element.replaceChildren(...form.content, actions), localizeDialog(element, locale), validate(), setDialogOpen(element, true), form.first.focus());
    }
  };
}
function note(text) {
  let paragraph = document.createElement("p");
  return paragraph.textContent = text, paragraph;
}

export { formDialog, note };
