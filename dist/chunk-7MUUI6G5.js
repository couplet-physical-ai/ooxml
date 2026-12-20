import { emit } from './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';

// src/docx/signature-signing.ts
var VERIFIED = /* @__PURE__ */ new Set(["verified", "verified-untrusted"]), parseSpec = (json) => {
  try {
    let spec = JSON.parse(json);
    return typeof spec?.id == "string" ? spec : void 0;
  } catch {
    return;
  }
};
function signingOf(core, id) {
  return core.model.signatures?.signatures.find(
    (entry) => VERIFIED.has(entry.state) && entry.signatureLineId === id
  );
}
var commonName = (subject) => (/(?:^|,\s*)CN=([^,]+)/u.exec(subject ?? "")?.[1] ?? subject ?? "").trim();
function signedLineOverlay(core, json) {
  let spec = parseSpec(json), signing = spec && signingOf(core, spec.id);
  if (!spec || !signing) return;
  let overlay = document.createElement("span");
  if (overlay.className = "dve-signed-line", overlay.setAttribute("aria-hidden", "true"), overlay.style.cssText = "position:absolute;inset:0 0 30% 0;display:flex;flex-direction:column;justify-content:flex-end;align-items:flex-start;padding:0 6%;background:#fff;color:#000;line-height:1.2;pointer-events:none", signing.signatureImage?.startsWith("iVBOR")) {
    let image = document.createElement("img");
    image.src = `data:image/png;base64,${signing.signatureImage}`, image.alt = "", image.style.cssText = "max-height:70%;max-width:100%;object-fit:contain", overlay.append(image);
  } else {
    let name = document.createElement("span");
    name.textContent = signing.signatureText || commonName(signing.signer), name.style.cssText = "font:italic 22px 'Segoe Script','Brush Script MT',cursive", overlay.append(name);
  }
  let by = document.createElement("small"), date = spec.showSignDate && signing.signingTime ? ` ${new Date(signing.signingTime).toLocaleDateString(core.locale)}` : "";
  return by.textContent = `${translate(core.locale, "Digitally signed by")} ${commonName(signing.signer)}${date}`, by.style.cssText = "font:10px sans-serif;opacity:.8", overlay.append(by), overlay;
}
async function openSignDialog(core, json) {
  await import('./insert-parts-translations-MJVOSGOM.js');
  let spec = json ? parseSpec(json) : void 0, say = (message) => emit(core.element, "document-warning", translate(core.locale, message));
  if (spec && signingOf(core, spec.id)) {
    say("This signature line has been signed.");
    return;
  }
  if (!core.documentSigner) {
    say("Signing needs a certificate, which the host of this editor has not provided.");
    return;
  }
  if (core.collab.active) {
    say("Stop sharing the document before signing it.");
    return;
  }
  let { createSignDialog } = await import('./signature-sign-dialog-ILRXTYAM.js');
  createSignDialog(core, spec);
}

export { openSignDialog, signedLineOverlay, signingOf };
