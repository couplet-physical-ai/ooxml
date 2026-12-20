import { signingOf } from './chunk-7MUUI6G5.js';
import { createDialogShell, dialogActions, onDialogDismiss, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { textInput, dialogButton, labelled } from './chunk-YWXTCBDD.js';
import './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { signatureLinesOf } from 'ooxml-core/docx';
import { signature } from 'ooxml-core/opc';

var MAX_IMAGE = { width: 600, height: 200 };
async function pictureAsPng(file) {
  if (!/^image\/(png|jpeg|gif|bmp|webp)$/u.test(file.type) || file.size > 8 * 1024 * 1024)
    return;
  let bitmap = await createImageBitmap(file), scale = Math.min(1, MAX_IMAGE.width / bitmap.width, MAX_IMAGE.height / bitmap.height), canvas = document.createElement("canvas");
  return canvas.width = Math.max(1, Math.round(bitmap.width * scale)), canvas.height = Math.max(1, Math.round(bitmap.height * scale)), canvas.getContext("2d")?.drawImage(bitmap, 0, 0, canvas.width, canvas.height), bitmap.close(), canvas.toDataURL("image/png").replace(/^data:image\/png;base64,/u, "");
}
function createSignDialog(core, requested) {
  let root = core.element.shadowRoot, signer = core.documentSigner;
  if (!root || !signer) return;
  let t = (key) => translate(core.locale, key), line = requested ?? signatureLinesOf(core.model.blocks).find((candidate) => !signingOf(core, candidate.id)), name = textInput();
  name.maxLength = 255;
  let comments = textInput();
  comments.maxLength = 255;
  let image, picker = document.createElement("input");
  picker.type = "file", picker.accept = "image/png,image/jpeg,image/gif,image/bmp,image/webp", picker.hidden = true;
  let choose = dialogButton("Select Image\u2026"), chosen = document.createElement("span");
  choose.addEventListener("click", () => picker.click()), picker.addEventListener("change", async () => {
    let file = picker.files?.[0];
    image = file ? await pictureAsPng(file).catch(() => {
    }) : void 0, chosen.textContent = image ? file?.name ?? "" : "", validate();
  });
  let status = document.createElement("p");
  status.setAttribute("role", "status");
  let sign = dialogButton("Sign", true), cancel = dialogButton("Cancel"), validate = () => {
    sign.disabled = !!line && !name.value.trim() && !image;
  };
  name.addEventListener("input", validate);
  let element = createDialogShell("Sign", "dve-format-dialog dve-sign-dialog"), close = () => {
    setDialogOpen(element, false), element.remove(), core.targetView()?.focus();
  }, paragraph = (text) => {
    let p = document.createElement("p");
    return p.textContent = text, p;
  }, content = [];
  line?.instructions && content.push(paragraph(line.instructions)), line ? (content.push(
    paragraph("Type your name below, or select an image to use as a graphical signature:"),
    labelled("Signer name", name),
    choose,
    chosen,
    picker
  ), line.suggestedSigner && content.push(paragraph(`${t("Suggested signer")}: ${line.suggestedSigner}`))) : content.push(paragraph("Sign this document with a digital signature.")), (!line || line.allowComments) && content.push(labelled(line ? "Comments" : "Purpose for signing this document", comments)), content.push(
    paragraph(`${t("Signing as")}: ${signer.label ?? t("the certificate the host provides")}`),
    paragraph("The document is signed as it is now. Editing it afterwards removes the signature."),
    status,
    dialogActions(cancel, sign)
  ), cancel.addEventListener("click", close), onDialogDismiss(element, close), sign.addEventListener("click", async () => {
    sign.disabled = true, status.textContent = t("Signing\u2026");
    try {
      let bytes = await core.element.saveBytes(), signed = await signature.signPackage(bytes, signer, {
        ...line ? { signatureLineId: line.id } : {},
        ...name.value.trim() ? { signatureText: name.value.trim() } : {},
        ...image ? { signatureImage: image } : {},
        ...comments.value.trim() ? { comments: comments.value.trim() } : {},
        ...line?.suggestedSignerTitle ? { signerRole: line.suggestedSignerTitle } : {}
      });
      close(), await core.element.load(signed), core.dirtyState.set(!0), core.shell.chrome?.setSaveState("dirty");
    } catch {
      status.textContent = t("The document could not be signed."), sign.disabled = false;
    }
  }), element.replaceChildren(...content), localizeDialog(element, core.locale), root.append(element), validate(), setDialogOpen(element, true), (line ? name : comments).focus();
}

export { createSignDialog };
