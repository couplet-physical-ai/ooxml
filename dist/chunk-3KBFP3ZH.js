import { localizeElement, translate } from './chunk-Z7YCQDRB.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';

// src/docx/dialog-shell.ts
function createDialogShell(title, className) {
  defineDialog();
  let element = document.createElement("office-ui-dialog");
  return element.className = `dve-dialog ${className}`.trim(), element.dataset.title = title, element.heading = title, element.setAttribute("close-label", "Close"), element;
}
function dialogActions(...buttons) {
  let actions = document.createElement("div");
  return actions.className = "dve-dialog-actions", actions.slot = "footer", actions.append(...buttons), actions;
}
var isDialogOpen = (element) => element.open;
function setDialogOpen(element, open) {
  element.open = open;
}
function onDialogDismiss(element, onDismiss) {
  element.addEventListener("office-dialog-close", (event) => {
    event.preventDefault(), onDismiss();
  });
}
function localizeDialog(element, locale) {
  localizeElement(element, locale);
  let title = element.dataset.title;
  title && (element.heading = translate(locale, title)), element.setAttribute("close-label", translate(locale, "Close"));
}

export { createDialogShell, dialogActions, isDialogOpen, localizeDialog, onDialogDismiss, setDialogOpen };
