import { currentModel } from './chunk-463Q2PDG.js';
import { saveEditorModel } from './chunk-P6JCKCV7.js';
import './chunk-K4FGM2B5.js';
import './chunk-FYS4BTHB.js';
import './chunk-PHLBU5RE.js';
import './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import './chunk-ZZUX2FBI.js';
import './chunk-QGWYIPRI.js';
import { openGeneratedDocument } from './chunk-73XQRWYU.js';
import './chunk-LLGB4QNL.js';
import { createDialogShell, dialogActions, localizeDialog, onDialogDismiss, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { selectOf, labelled, textInput, checkbox, row, fieldset, dialogButton } from './chunk-YWXTCBDD.js';
import './chunk-KGFONXPF.js';
import { translate, translateTemplate } from './chunk-Z7YCQDRB.js';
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
import { compareDocuments, revisionSpans } from 'ooxml-core/docx';

// raw-css:src/docx/styles/compare-dialog.css?raw
var compare_dialog_default = `.dve-format-dialog.dve-compare-dialog {
	--office-dialog-width: min(590px, calc(100vw - 32px));
}
.dve-compare-dialog [hidden],
.dve-compare-dialog [role='status']:empty {
	display: none;
}
.dve-compare-options {
	display: grid;
	gap: 12px;
	min-width: 0;
	border: 0;
	padding: 0;
}
.dve-compare-options input[type='file'] {
	box-sizing: border-box;
	width: 100%;
}
.dve-compare-options p {
	margin: 0;
	color: var(--muted);
}
.dve-compare-dialog [role='status'] {
	white-space: pre-wrap;
	font-weight: 600;
}
.dve-compare-preview {
	border: 1px solid var(--line);
	padding: 12px;
	max-height: 40vh;
	white-space: pre-wrap;
	overflow-wrap: anywhere;
	overflow: auto;
	font-size: 14px;
	line-height: 1.55;
}
.dve-compare-preview ins {
	color: var(--blue);
}
.dve-compare-preview del {
	color: light-dark(#b42318, #ffa89d);
}
`;

// src/docx/compare-dialog.ts
var settings = {
  compareMoves: "Moves",
  compareComments: "Comments",
  compareFormatting: "Formatting",
  compareHeaders: "Headers and footers",
  compareFootnotes: "Footnotes and endnotes",
  compareTextBoxes: "Text boxes"
}, parts = {
  headersAndFooters: settings.compareHeaders,
  notes: settings.compareFootnotes,
  comments: settings.compareComments,
  textBoxes: settings.compareTextBoxes,
  moves: settings.compareMoves,
  paragraphFormatting: "Paragraph formatting",
  tableFormatting: "Table formatting",
  sections: "Sections"
};
function preview(result, locale) {
  let text = document.createElement("div");
  text.className = "dve-compare-preview", text.tabIndex = 0, text.setAttribute("role", "region"), text.setAttribute("aria-label", translate(locale, "Body text preview"));
  for (let { kind, text: content } of revisionSpans(result.model)) {
    let span = document.createElement(
      kind === "insert" ? "ins" : kind === "delete" ? "del" : kind === "formatChange" ? "mark" : "span"
    );
    span.textContent = content.replaceAll("\xB6", `\xB6
`), text.append(span);
  }
  let output = document.createElement("div");
  if (output.append(text), result.notCompared.length) {
    let detail = document.createElement("p"), labels = result.notCompared.map((part) => translate(locale, parts[part]));
    detail.textContent = `${translate(locale, "Skipped or partly compared")}: ${labels.join(", ")}`, output.append(detail);
  }
  for (let message of result.warnings) {
    let warning = document.createElement("p");
    warning.textContent = message, output.append(warning);
  }
  return output;
}
function openCompareDialog(core) {
  let frame = core.element.shadowRoot?.querySelector(".dve-frame"), permitted = () => !core.viewOptions.customization.hiddenActions.includes("compare-documents");
  if (!frame || !permitted() || core.loading || frame.querySelector(".dve-compare-dialog")) return;
  let { locale, loadGeneration } = core, dialog = createDialogShell("Compare Documents", "dve-format-dialog dve-compare-dialog"), style = document.createElement("style");
  style.textContent = compare_dialog_default;
  let mode = selectOf([
    ["original", "Original document"],
    ["revised", "Revised document"],
    ["both", "Choose two files"]
  ]);
  core.loaded?.encryptedSource && (mode.value = "both", mode.disabled = true);
  function file() {
    let input = document.createElement("input");
    return input.type = "file", input.accept = ".docx", input;
  }
  let original = file(), revised = file(), originalLabel = labelled("Original document", original), revisedLabel = labelled("Revised document", revised), author = textInput();
  author.value = core.reviewAuthor, author.maxLength = 255;
  let granularity = selectOf([
    ["word", "Word level"],
    ["character", "Character level"]
  ]), checks = Object.entries(settings).map(([key, label]) => {
    let { wrapper, input } = checkbox(label);
    return input.checked = true, { key, wrapper, input };
  }), notice = document.createElement("p");
  notice.textContent = "Existing revisions are accepted in the comparison copy. Both source documents stay unchanged.";
  let form = document.createElement("fieldset");
  form.className = "dve-compare-options", form.append(
    labelled("Use current document as", mode),
    originalLabel,
    revisedLabel,
    row(labelled("Label changes with", author), labelled("Show changes at", granularity)),
    fieldset("Comparison settings", ...checks.map(({ wrapper }) => wrapper)),
    notice
  );
  let status = document.createElement("p");
  status.setAttribute("role", "status");
  let output = document.createElement("div"), compare = dialogButton("Compare", true), download = dialogButton("Download comparison", true), cancel = dialogButton("Close"), back = dialogButton("Back");
  dialog.append(style, form, status, output, dialogActions(back, compare, download, cancel)), localizeDialog(dialog, locale);
  let modeChanged = () => {
    originalLabel.hidden = mode.value === "original", revisedLabel.hidden = mode.value === "revised";
  };
  mode.addEventListener("change", modeChanged), modeChanged();
  let result;
  function showResult(next) {
    if (result = next, form.hidden = compare.hidden = !!next, download.hidden = back.hidden = !next, output.replaceChildren(), status.textContent = "", !next) return;
    let { insertions: i, deletions: d, formatChanges: f } = next.summary;
    status.textContent = translateTemplate(
      locale,
      "Insertions: {i}   Deletions: {d}   Formatting changes: {f}",
      { i, d, f }
    ), output.append(preview(next, locale)), download.focus();
  }
  let close = () => {
    setDialogOpen(dialog, false), dialog.remove();
  }, current = () => dialog.isConnected && core.loadGeneration === loadGeneration && permitted();
  onDialogDismiss(dialog, close), cancel.addEventListener("click", close), back.addEventListener("click", () => {
    showResult(), compare.focus();
  }), download.addEventListener("click", () => {
    if (!current() || !result) return close();
    openGeneratedDocument(core.element, result.bytes, "Comparison.docx", "openComparedDocument"), close();
  }), compare.addEventListener("click", async () => {
    if (!current()) return close();
    let first = mode.value === "original" ? null : original.files?.[0], second = mode.value === "revised" ? null : revised.files?.[0];
    if (![first, second].every((file2) => file2 === null || file2 && /\.docx$/iu.test(file2.name))) {
      status.textContent = translate(locale, "Choose an unencrypted DOCX file for each document.");
      return;
    }
    form.disabled = compare.disabled = true, status.textContent = translate(locale, "Comparing documents\u2026");
    try {
      if ((first === null || second === null) && await core.pendingWordDesign, !current()) return close();
      let bytes = (file2) => file2 ? file2.arrayBuffer() : saveEditorModel(core, currentModel(core), "merged"), [before, after] = await Promise.all([bytes(first), bytes(second)]);
      if (!current()) return close();
      let compared = await compareDocuments(before, after, {
        author: author.value.trim() || core.reviewAuthor,
        granularity: granularity.value === "character" ? "character" : "word",
        ...Object.fromEntries(checks.map(({ key, input }) => [key, input.checked]))
      });
      if (!current()) return close();
      showResult(compared);
    } catch {
      if (!current()) return close();
      status.textContent = translate(
        locale,
        "Unable to compare these documents. Check that both files are valid DOCX documents."
      );
    } finally {
      form.disabled = compare.disabled = false;
    }
  }), showResult(), frame.append(dialog), setDialogOpen(dialog, true);
}

export { openCompareDialog };
