import { formDialog, note } from './chunk-ZAV764CP.js';
import './chunk-3KBFP3ZH.js';
import { textInput, checkbox, dialogButton, labelled, selectOf, fieldset } from './chunk-YWXTCBDD.js';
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
import { glossaryBlocksWritable } from 'ooxml-core/docx';
import { createOfficeGuid } from 'ooxml-core/crypto';

function createSignatureSetupDialog(host) {
  let signer = textInput(), title = textInput(), email = textInput(), instructions = document.createElement("textarea");
  instructions.rows = 3;
  let comments = checkbox("Allow the signer to add comments in the Sign dialog"), date = checkbox("Show sign date in signature line");
  for (let input of [signer, title, email, instructions]) input.maxLength = 500;
  let ok = dialogButton("OK", true), cancel = dialogButton("Cancel");
  return formDialog(host, {
    title: "Signature Setup",
    className: "dve-signature-dialog",
    content: [
      labelled("Suggested signer", signer),
      labelled("Suggested signer's title", title),
      labelled("Suggested signer's e-mail address", email),
      labelled("Instructions to the signer", instructions),
      comments.wrapper,
      date.wrapper
    ],
    ok,
    cancel,
    first: signer,
    inputs: [signer, title, email, instructions],
    reset() {
      for (let input of [signer, title, email, instructions]) input.value = "";
      return comments.input.checked = false, date.input.checked = true, true;
    },
    valid: () => true,
    apply() {
      let optional = (key, value) => value.trim() ? { [key]: value.trim() } : {};
      return host.insertSignatureLine({
        id: createOfficeGuid(),
        ...optional("suggestedSigner", signer.value),
        ...optional("suggestedSignerTitle", title.value),
        ...optional("suggestedSignerEmail", email.value),
        ...optional("instructions", instructions.value),
        allowComments: comments.input.checked,
        showSignDate: date.input.checked
      }), true;
    }
  });
}
function createSaveQuickPartDialog(host) {
  let name = textInput(), gallery = selectOf([
    ["docParts", "Quick Parts"],
    ["autoTxt", "AutoText"]
  ]), category = textInput(), description = textInput(), saveIn = selectOf([
    ["shared", "Building Blocks"],
    ["document", "This document"]
  ]), saveInRow = labelled("Save in", saveIn);
  for (let input of [name, category, description]) input.maxLength = 255;
  let message = note(""), blocks, ok = dialogButton("OK", true), cancel = dialogButton("Cancel");
  return formDialog(host, {
    title: "Create New Building Block",
    className: "dve-save-quick-part-dialog",
    content: [
      fieldset(
        "Building block",
        labelled("Name", name),
        labelled("Gallery", gallery),
        labelled("Category", category),
        labelled("Description", description),
        saveInRow
      ),
      message
    ],
    ok,
    cancel,
    first: name,
    inputs: [name, gallery, category, description, saveIn],
    reset(locale) {
      let shared = host.sharedGlossaryAvailable();
      return saveInRow.hidden = !shared, saveIn.value = shared ? "shared" : "document", saveIn.options[1].disabled = host.glossaryLocked(), !shared && host.glossaryLocked() ? (host.report(
        translate(
          locale,
          "Building blocks cannot be changed while the document is shared."
        )
      ), false) : (blocks = host.selectionBlocks(), blocks ? (name.value = firstWords(blocks), category.value = "General", description.value = "", message.textContent = glossaryBlocksWritable(blocks) ? "" : translate(
        locale,
        "This selection cannot be saved to a gallery yet: pictures, links and notes need parts the gallery does not have."
      ), true) : false);
    },
    valid: () => !!(blocks && glossaryBlocksWritable(blocks) && name.value.trim() && category.value.trim()),
    apply() {
      if (!blocks) return false;
      let entry = {
        name: name.value.trim(),
        gallery: gallery.value,
        category: category.value.trim(),
        ...description.value.trim() ? { description: description.value.trim() } : {},
        blocks
      };
      return saveIn.value === "shared" && host.sharedGlossaryAvailable() ? host.saveSharedEntry(entry) : host.saveGlossaryEntry(entry), true;
    }
  });
}
function firstWords(blocks) {
  let first = blocks.find((block) => block.type === "paragraph");
  return (first?.type === "paragraph" ? first.runs.map((run) => run.text).join("") : "").trim().replace(/\s+/g, " ").slice(0, 32).trim();
}

export { createSaveQuickPartDialog, createSignatureSetupDialog };
