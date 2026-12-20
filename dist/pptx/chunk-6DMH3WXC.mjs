import { defineDialogFooter } from './chunk-DR6UF2LR.mjs';
import { defineDialog } from './chunk-BTTTFDZY.mjs';

// src/dialog/insert-dialog-frame.ts
function insertDialogText(translate, key, fallback) {
  const value = translate?.(key);
  return value && value !== key ? value : fallback;
}
function createInsertDialogFrame(host, body, onInsert, onClose) {
  const doc = host.ownerDocument;
  const registry = doc.defaultView?.customElements;
  defineDialog(registry);
  defineDialogFooter(registry);
  const dialog = doc.createElement("office-ui-dialog");
  const footer = doc.createElement("office-ui-dialog-footer");
  footer.slot = "footer";
  dialog.style.setProperty("z-index", "1201");
  dialog.style.setProperty("--office-dialog-width", "min(780px, calc(100vw - 32px))");
  dialog.style.setProperty("--office-dialog-max-width", "calc(100vw - 32px)");
  dialog.append(body, footer);
  dialog.addEventListener("office-dialog-close", (event) => {
    if (!event.defaultPrevented) queueMicrotask(onClose);
  });
  footer.addEventListener("office-dialog-footer-request", (event) => {
    const id = event.detail.id;
    if (id === "insert") onInsert();
    else dialog.close();
  });
  host.append(dialog);
  return {
    dialog,
    footer,
    sync(heading, closeLabel, cancel, insert, canInsert) {
      dialog.heading = heading;
      dialog.closeLabel = closeLabel;
      footer.state = {
        actions: [
          { id: "cancel", label: cancel },
          { id: "insert", label: insert, variant: "primary", disabled: !canInsert }
        ]
      };
    }
  };
}

export { createInsertDialogFrame, insertDialogText };
