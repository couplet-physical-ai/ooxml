import { createDialogShell, dialogActions, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { numberInput, labelled, selectOf, checkbox, dialogButton, fieldset } from './chunk-YWXTCBDD.js';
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
import { createDialogSession } from './chunk-TETCYCAV.js';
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

// src/docx/pdf/pdf-options-form.ts
function defaultPdfChoice() {
  return {
    range: "all",
    from: "1",
    to: "1",
    markup: false,
    balloons: "commentsAndFormatting",
    createBookmarks: true,
    bookmarkSource: "headings",
    documentProperties: true,
    taggedPdf: true,
    pdfA: false
  };
}
function pageNumber(text) {
  let value = Number(text.trim());
  return text.trim() && Number.isInteger(value) && value >= 1 ? value : null;
}
function pdfOptionsFromChoice(choice, context) {
  let options = {
    markup: choice.markup ? "all" : "none",
    ...choice.markup ? { markupBalloons: choice.balloons } : {},
    bookmarks: choice.createBookmarks ? choice.bookmarkSource : "none",
    documentProperties: choice.documentProperties,
    taggedPdf: choice.taggedPdf,
    pdfA: choice.pdfA
  };
  if (choice.range === "current" && context.pages) options.pages = "current";
  else if (choice.range === "selection" && context.hasSelection) options.pages = "selection";
  else if (choice.range === "pages") {
    let from = pageNumber(choice.from), total = context.pages?.total;
    if (from === null || total !== void 0 && from > total) return { invalid: "from" };
    let to = pageNumber(choice.to);
    if (to === null || to < from) return { invalid: "to" };
    options.pages = { from, to: total === void 0 ? to : Math.min(to, total) };
  } else options.pages = "all";
  return options;
}

// src/docx/pdf/pdf-options-dialog.ts
var groups = 0, BALLOONS = [
  ["commentsAndFormatting", "Show only comments and formatting in balloons"],
  ["all", "Show revisions in balloons"],
  ["comments", "Show all revisions inline"],
  ["none", "Show no balloons"]
];
function radio(name, value, label) {
  let wrapper = document.createElement("label");
  wrapper.className = "dve-dialog-check";
  let input = document.createElement("input");
  input.type = "radio", input.name = name, input.value = value, input.setAttribute("aria-label", label);
  let text = document.createElement("span");
  return text.textContent = label, wrapper.append(input, text), { wrapper, input };
}
function createPdfOptionsDialog() {
  let element = createDialogShell("PDF options", "dve-format-dialog dve-pdf-options-dialog"), group = `dve-pdf-${++groups}`, ranges = /* @__PURE__ */ new Map(), rangeRow = (value, label) => {
    let choice = radio(`${group}-range`, value, label);
    return ranges.set(value, choice.input), choice.wrapper;
  }, from = numberInput(1, 9999, 1), to = numberInput(1, 9999, 1), pagesRow = document.createElement("div");
  pagesRow.className = "dve-dialog-row dve-pdf-pages", pagesRow.append(rangeRow("pages", "Pages"), labelled("From", from), labelled("To", to));
  let documentOnly = radio(`${group}-what`, "document", "Document"), withMarkup = radio(`${group}-what`, "markup", "Document showing markup"), balloons = selectOf(BALLOONS), balloonsField = labelled("Balloons", balloons);
  balloonsField.className = "dve-pdf-balloons";
  let bookmarks = checkbox("Create bookmarks using"), headings = radio(`${group}-bookmarks`, "headings", "Headings"), wordBookmarks = radio(`${group}-bookmarks`, "wordBookmarks", "Word bookmarks"), sources = document.createElement("div");
  sources.className = "dve-pdf-bookmark-sources", sources.append(headings.wrapper, wordBookmarks.wrapper);
  let properties = checkbox("Document properties"), tags = checkbox("Document structure tags for accessibility"), pdfA = checkbox("PDF/A compliant"), cancel = dialogButton("Cancel"), confirm = dialogButton("Export", true), content = [
    fieldset(
      "Page range",
      rangeRow("all", "All"),
      rangeRow("current", "Current page"),
      rangeRow("selection", "Selection"),
      pagesRow
    ),
    fieldset("Publish what", documentOnly.wrapper, withMarkup.wrapper, balloonsField),
    fieldset(
      "Include non-printing information",
      bookmarks.wrapper,
      sources,
      properties.wrapper,
      tags.wrapper
    ),
    fieldset("PDF options", pdfA.wrapper),
    dialogActions(cancel, confirm)
  ], locale = "en", open = false, last = defaultPdfChoice(), read = () => ({
    range: [...ranges].find(([, input]) => input.checked)?.[0] ?? "all",
    from: from.value,
    to: to.value,
    markup: withMarkup.input.checked,
    balloons: balloons.value,
    createBookmarks: bookmarks.input.checked,
    bookmarkSource: wordBookmarks.input.checked ? "wordBookmarks" : "headings",
    documentProperties: properties.input.checked,
    taggedPdf: tags.input.checked,
    pdfA: pdfA.input.checked
  }), syncSources = () => {
    headings.input.disabled = wordBookmarks.input.disabled = !bookmarks.input.checked, balloons.disabled = !withMarkup.input.checked;
  };
  for (let input of [bookmarks.input, documentOnly.input, withMarkup.input])
    input.addEventListener("change", syncSources);
  for (let field of [from, to])
    field.addEventListener("input", () => {
      let pages = ranges.get("pages");
      pages && (pages.checked = true);
    });
  let fill = (choice, context) => {
    let current = ranges.get("current"), selection = ranges.get("selection");
    current.disabled = !context.pages, selection.disabled = !context.hasSelection;
    for (let [value, input] of ranges) input.checked = value === choice.range;
    let page = String(context.pages?.current ?? 1);
    from.value = to.value = page, context.pages ? from.max = to.max = String(context.pages.total) : from.max = to.max = "9999", documentOnly.input.checked = !choice.markup, withMarkup.input.checked = choice.markup, balloons.value = choice.balloons, bookmarks.input.checked = choice.createBookmarks, headings.input.checked = choice.bookmarkSource === "headings", wordBookmarks.input.checked = choice.bookmarkSource === "wordBookmarks", properties.input.checked = choice.documentProperties, tags.input.checked = choice.taggedPdf, pdfA.input.checked = choice.pdfA, syncSources();
  };
  return {
    element,
    choose(context) {
      element.replaceChildren(...content), localizeDialog(element, locale), fill({ ...last, range: "all" }, context);
      let session = createDialogSession({
        element,
        confirm,
        cancel,
        submit: () => {
          let choice = read(), options = pdfOptionsFromChoice(choice, context);
          if ("invalid" in options) {
            let field = options.invalid === "from" ? from : to;
            field.setAttribute("aria-invalid", "true"), field.focus(), field.select();
            return;
          }
          return from.removeAttribute("aria-invalid"), to.removeAttribute("aria-invalid"), last = choice, options;
        },
        finish: () => {
          open = false, setDialogOpen(element, false), from.removeAttribute("aria-invalid"), to.removeAttribute("aria-invalid");
        },
        enter: (event) => event.target?.tagName === "INPUT"
      });
      return open = true, setDialogOpen(element, true), ranges.get("all")?.focus(), session.result;
    },
    setLocale(next) {
      locale = next, open && localizeDialog(element, locale);
    },
    get isOpen() {
      return open;
    }
  };
}

export { createPdfOptionsDialog };
