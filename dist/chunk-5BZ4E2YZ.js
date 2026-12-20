import { defineDialog } from './chunk-DHWAV7LQ.js';

// src/dialog/office-service-dialog.ts
function showOfficeServiceDialog(host, heading, closeLabel) {
  let doc = host.ownerDocument;
  defineDialog(doc.defaultView?.customElements);
  let dialog = doc.createElement("office-ui-dialog");
  return dialog.heading = heading, dialog.closeLabel = closeLabel, dialog.style.setProperty("z-index", "1201"), dialog.addEventListener("office-dialog-closed", (event) => {
    event.target === dialog && dialog.remove();
  }), host.append(dialog), dialog;
}
function officeServiceLink(doc, label, url) {
  let link = doc.createElement("a");
  return link.textContent = label, link.href = url, link.target = "_blank", link.rel = "noopener noreferrer", link;
}

export { officeServiceLink, showOfficeServiceDialog };
