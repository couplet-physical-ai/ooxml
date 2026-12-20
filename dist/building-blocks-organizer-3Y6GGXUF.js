import { createDialogShell, onDialogDismiss, dialogActions, localizeDialog, setDialogOpen, isDialogOpen } from './chunk-3KBFP3ZH.js';
import { dialogButton, labelled } from './chunk-YWXTCBDD.js';
import { localizeElement, translate } from './chunk-Z7YCQDRB.js';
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
import { glossaryEntryKey, glossaryPreview } from 'ooxml-core/docx';

var GALLERY_NAMES = { docParts: "Quick Parts", autoTxt: "AutoText" }, valueOf = ({ entry, source }) => `${source}:${glossaryEntryKey(entry)}`;
function createBuildingBlocksDialog(host) {
  let list = document.createElement("select");
  list.size = 10, list.style.minHeight = "13em";
  let preview = document.createElement("output");
  preview.className = "dve-building-block-preview";
  let insert = dialogButton("Insert", true), remove = dialogButton("Delete"), close = dialogButton("Close"), entries = [], locale = "en", t = (key) => translate(locale, key), fill = (selectValue) => {
    let visible = (entry) => entry.gallery !== "placeholder";
    entries = [
      ...host.glossary().filter(visible).map((entry) => ({ entry, source: "document" })),
      ...host.sharedGlossary().filter(visible).map((entry) => ({ entry, source: "shared" }))
    ], list.replaceChildren(
      ...entries.map((item) => {
        let { entry, source } = item, gallery = entry.gallery in GALLERY_NAMES ? t(GALLERY_NAMES[entry.gallery]) : entry.gallery, where = t(source === "shared" ? "Building Blocks" : "This document");
        return new Option(`${entry.name} (${gallery}, ${entry.category}, ${where})`, valueOf(item));
      })
    ), selectValue && entries.some((item) => valueOf(item) === selectValue) ? list.value = selectValue : entries.length && (list.selectedIndex = 0), sync();
  }, selected = () => entries.find((item) => valueOf(item) === list.value), sync = () => {
    let item = selected();
    preview.textContent = item ? [glossaryPreview(item.entry), item.entry.description].filter(Boolean).join(" - ") : entries.length ? "" : host.sharedGlossaryAvailable() ? "There are no building blocks." : "This document has no building blocks.", insert.disabled = !item, remove.disabled = !item || item.source === "document" && host.glossaryLocked(), localizeElement(preview, locale);
  };
  list.addEventListener("change", sync), list.addEventListener("dblclick", () => insert.click());
  let element = createDialogShell("Building Blocks Organizer", "dve-format-dialog dve-organizer"), hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.focus();
  };
  insert.addEventListener("click", () => {
    let item = selected();
    item && host.editable() && (hide(), host.insertEntry(item.entry));
  }), remove.addEventListener("click", () => {
    let item = selected();
    if (!item || !host.editable()) return;
    let key = glossaryEntryKey(item.entry);
    item.source === "shared" ? host.removeSharedEntry(key) : host.removeGlossaryEntry(key), fill();
  }), close.addEventListener("click", hide), onDialogDismiss(element, hide);
  let actions = dialogActions(remove, close, insert);
  return {
    element,
    close: hide,
    get isOpen() {
      return isDialogOpen(element);
    },
    setLocale(next) {
      locale = next;
    },
    open() {
      element.replaceChildren(labelled("Building blocks", list), preview, actions), fill(), localizeDialog(element, locale), setDialogOpen(element, true), list.focus(), host.sharedGlossaryAvailable() && host.loadSharedGlossary().then(() => {
        isDialogOpen(element) && fill(list.value);
      });
    }
  };
}

export { createBuildingBlocksDialog };
