import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';

// src/docx/signed-document.ts
var bars = /* @__PURE__ */ new WeakMap();
function syncSignedDocumentBar(core, confirm) {
  let t = (key) => translate(core.locale, key), bar = bars.get(core);
  if (!bar) {
    let anchor = core.shell.chrome?.signatures.notice ?? core.shell.toolbar;
    if (!anchor || !core.signatureLocked) return;
    bar = document.createElement("div"), bar.className = "dve-signed-bar", bar.setAttribute("role", "status"), bar.style.cssText = "display:flex;gap:.75em;align-items:center;padding:.25em .75em";
    let text = document.createElement("span"), button = document.createElement("button");
    button.type = "button", button.addEventListener("click", () => {
      editAnyway(core, confirm);
    }), bar.append(text, button), anchor.after(bar), bars.set(core, bar);
  }
  bar.hidden = !core.signatureLocked, bar.firstElementChild.textContent = t(
    "This document has been signed and is read-only so that the signatures stay valid."
  ), bar.lastElementChild.textContent = t("Edit Anyway");
}
async function editAnyway(core, confirm) {
  let root = core.element.shadowRoot ?? core.element;
  if (!await confirm({
    title: translate(core.locale, "Edit Anyway"),
    message: translate(
      core.locale,
      "Editing will remove the signatures from this document. Do you want to edit it?"
    ),
    confirmLabel: translate(core.locale, "Edit Anyway"),
    host: root
  }) || !core.signatureLocked) return;
  core.signatureLocked = false;
  let { signatures: _removed, ...rest } = core.model;
  core.model = rest, core.notifyChange(), core.reportReadOnly(), syncSignedDocumentBar(core, confirm);
}

export { editAnyway, syncSignedDocumentBar };
