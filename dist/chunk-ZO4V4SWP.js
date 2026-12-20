import { defineDialogFooter } from './chunk-4INH5I6K.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';

// src/dialog/insert-dialog-frame.ts
function createInsertDialogFrame(host, body, onInsert, onClose) {
  let doc = host.ownerDocument, registry = doc.defaultView?.customElements;
  defineDialog(registry), defineDialogFooter(registry);
  let dialog = doc.createElement("office-ui-dialog"), footer = doc.createElement("office-ui-dialog-footer");
  return footer.slot = "footer", dialog.style.setProperty("z-index", "1201"), dialog.style.setProperty("--office-dialog-width", "min(780px, calc(100vw - 32px))"), dialog.style.setProperty("--office-dialog-max-width", "calc(100vw - 32px)"), dialog.append(body, footer), dialog.addEventListener("office-dialog-close", (event) => {
    event.defaultPrevented || queueMicrotask(onClose);
  }), footer.addEventListener("office-dialog-footer-request", (event) => {
    event.detail.id === "insert" ? onInsert() : dialog.close();
  }), host.append(dialog), {
    dialog,
    footer,
    sync(heading, closeLabel, cancel, insert, canInsert) {
      dialog.heading = heading, dialog.closeLabel = closeLabel, footer.state = {
        actions: [
          { id: "cancel", label: cancel },
          { id: "insert", label: insert, variant: "primary", disabled: !canInsert }
        ]
      };
    }
  };
}

export { createInsertDialogFrame };
