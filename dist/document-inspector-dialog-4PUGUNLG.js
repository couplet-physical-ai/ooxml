import { createDialogShell, onDialogDismiss, setDialogOpen, isDialogOpen, dialogActions, localizeDialog } from './chunk-3KBFP3ZH.js';
import { dialogButton, checkbox } from './chunk-YWXTCBDD.js';
import './chunk-Z7YCQDRB.js';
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
import { INSPECTION_CATEGORIES, inspectDocument } from 'ooxml-core/docx';

var CATEGORY_TEXT = {
  comments: [
    "Comments, Revisions, and Versions",
    "Inspects the document for comments and revision marks."
  ],
  properties: [
    "Document Properties and Personal Information",
    "Inspects for hidden metadata or personal information saved with the document."
  ],
  customXml: ["Custom XML Data", "Inspects for custom XML data stored with this document."],
  headersFooters: [
    "Headers, Footers, and Watermarks",
    "Inspects the document for information in headers, footers, and watermarks."
  ],
  hiddenText: ["Hidden Text", "Inspects the document for text that has been formatted as hidden."]
}, FINDING_TEXT = {
  comments: "Comments",
  revisions: "Revision marks",
  documentProperties: "Document properties",
  author: "Author",
  reviewers: "Reviewer names",
  company: "Company",
  manager: "Manager",
  hyperlinkBase: "Hyperlink base",
  template: "Template name",
  customProperties: "Custom properties",
  customXml: "Custom XML data",
  headers: "Headers",
  footers: "Footers",
  watermarks: "Watermarks",
  hiddenText: "Hidden text"
}, element = (tag, className, text = "") => {
  let node = document.createElement(tag);
  return className && (node.className = className), text && (node.textContent = text), node;
};
function categoryText(category) {
  let text = element("div", "dve-inspector-text"), title = element("strong", "dve-inspector-title", CATEGORY_TEXT[category][0]);
  return title.id = `dve-inspector-${category}`, text.append(title), text;
}
function createDocumentInspectorDialog(host) {
  let dialog = createDialogShell("Document Inspector", "dve-format-dialog dve-inspector-dialog"), locale = "en", selected = new Set(INSPECTION_CATEGORIES), removed = /* @__PURE__ */ new Set(), results, inspectButton = dialogButton("Inspect", true), reinspect = dialogButton("Reinspect");
  reinspect.classList.add("dve-inspector-reinspect");
  let closeButton = dialogButton("Close"), close = () => {
    setDialogOpen(dialog, false), dialog.replaceChildren(), results = void 0, host.restoreFocus();
  }, choices = () => {
    let list = element("div", "dve-inspector-list");
    for (let category of INSPECTION_CATEGORIES) {
      let { wrapper, input } = checkbox(CATEGORY_TEXT[category][0]);
      wrapper.classList.add("dve-inspector-row"), wrapper.querySelector("span")?.remove(), input.checked = selected.has(category), input.dataset.category = category, input.addEventListener("change", () => {
        input.checked ? selected.add(category) : selected.delete(category), inspectButton.disabled = selected.size === 0;
      });
      let text = categoryText(category);
      text.append(element("span", "dve-inspector-description", CATEGORY_TEXT[category][1])), wrapper.append(text), list.append(wrapper);
    }
    return list;
  }, result = (entry) => {
    let row = element("div", "dve-inspector-row dve-inspector-result");
    row.dataset.category = entry.category;
    let cleared = removed.has(entry.category), found = entry.findings.length > 0 && !cleared;
    row.dataset.state = found ? "found" : "clear";
    let mark = element("span", "dve-inspector-mark", found ? "!" : "\u2713");
    mark.setAttribute("aria-hidden", "true");
    let text = categoryText(entry.category);
    if (row.append(mark, text), !found) {
      let message = cleared ? "All items were removed." : "No items were found.";
      return text.append(element("span", "dve-inspector-description", message)), row;
    }
    text.append(element("span", "dve-inspector-description", "The following items were found:"));
    let items = element("ul", "dve-inspector-findings");
    for (let finding of entry.findings)
      items.append(element("li", "", FINDING_TEXT[finding.kind]));
    text.append(items);
    let blocked = host.blocked(entry.category);
    blocked === "protected" && text.append(
      element(
        "span",
        "dve-inspector-note",
        "Removing these items is not allowed while the document is protected."
      )
    );
    let button = dialogButton("Remove All");
    return button.disabled = !!blocked, button.setAttribute("aria-describedby", `dve-inspector-${entry.category}`), button.addEventListener("click", () => {
      host.remove(entry.category) && (removed.add(entry.category), render(), reinspect.focus());
    }), row.append(button), row;
  };
  function render() {
    let body;
    if (results) {
      body = element("div", "dve-inspector-list");
      for (let entry of results) body.append(result(entry));
    } else body = choices();
    let intro = results ? "Review the inspection results." : "To check the document for the selected content, click Inspect.";
    dialog.replaceChildren(
      element("p", "dve-inspector-intro", intro),
      body,
      dialogActions(results ? reinspect : inspectButton, closeButton)
    ), inspectButton.disabled = selected.size === 0, localizeDialog(dialog, locale);
  }
  return inspectButton.addEventListener("click", () => {
    removed.clear(), results = inspectDocument(host.model(), [...selected]), render(), reinspect.focus();
  }), reinspect.addEventListener("click", () => {
    results = void 0, render(), inspectButton.focus();
  }), closeButton.addEventListener("click", close), onDialogDismiss(dialog, close), {
    element: dialog,
    close,
    get isOpen() {
      return isDialogOpen(dialog);
    },
    setLocale(next) {
      locale = next, isDialogOpen(dialog) && render();
    },
    open() {
      results = void 0, removed.clear(), render(), setDialogOpen(dialog, true), inspectButton.focus();
    }
  };
}

export { CATEGORY_TEXT, FINDING_TEXT, createDocumentInspectorDialog };
