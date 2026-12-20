import { customizationOf } from './chunk-CGNP62JI.js';
import { textInput, listBox, text, field, row, textArea, select } from './chunk-WF4LZ3FD.js';
import { button, showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { spillAnchorOf } from 'ooxml-core/xlsx';
import { replaceWordAt } from 'ooxml-core/text';
import { target } from 'ooxml-core/xlsx/ui';

function plainText(ctx) {
  let t = target(ctx), cell = t?.ws.rows.get(t.active.row)?.get(t.active.col);
  if (!(!cell || typeof cell.value != "string") && !(cell.formula !== void 0 || cell.arrayRange || spillAnchorOf(cell) || cell.richText?.length))
    return cell.value;
}
var NOT_PLAIN = "Formulas, spilled or array results and cells with mixed formatting cannot be replaced.";
function replaceActiveText(ctx, value) {
  let t = target(ctx);
  t && value && plainText(ctx) !== void 0 && t.session.setCellValue(t.sheet, t.active.row, t.active.col, value);
}
async function openThesaurus(ctx) {
  let proofing = customizationOf(ctx).proofing, provider = proofing.thesaurus;
  if (!provider) return;
  let plain = plainText(ctx), original = plain ?? "", first = /\S+/u.exec(original), word = textInput(ctx, first?.[0] ?? ""), results = listBox(ctx, "Synonyms"), status = text(ctx, plain === void 0 ? NOT_PLAIN : "", "xve-note");
  status.setAttribute("role", "status");
  let lookUp = button(ctx, "Look Up"), busy = 0, search = async () => {
    let query = word.value.trim();
    if (!query) return;
    let mine = ++busy;
    status.textContent = ctx.t("Looking up...");
    try {
      let found = await provider.lookup(query, { language: proofing.language ?? ctx.locale() });
      if (mine !== busy) return;
      results.setItems(found.map((value) => [value, value])), status.textContent = found.length ? plain === void 0 ? ctx.t(NOT_PLAIN) : "" : ctx.t("No synonyms found.");
    } catch {
      mine === busy && (status.textContent = ctx.t("The thesaurus provider could not look this up."));
    }
  };
  lookUp.addEventListener("click", () => {
    search();
  }), word.addEventListener("keydown", (event) => {
    event.key === "Enter" && (event.preventDefault(), event.stopPropagation(), search());
  }), await showDialog(ctx, {
    name: "thesaurus",
    heading: "Thesaurus",
    okLabel: "Replace",
    body: [field(ctx, "Look up", word), row(ctx, lookUp), results.element, status],
    opened: () => {
      word.focus(), word.value && search();
    },
    submit: () => {
      let choice = results.value();
      if (choice && !(plain === void 0 || !first))
        return replaceActiveText(ctx, replaceWordAt(original, first.index, first[0], choice)), choice;
    }
  });
}
async function openTranslate(ctx) {
  let provider = customizationOf(ctx).proofing.translation;
  if (!provider?.languages.length) return;
  let source = textArea(ctx, plainText(ctx) ?? "", 3);
  source.readOnly = true;
  let language = select(
    ctx,
    provider.languages.map((l) => [l.code, l.name]),
    void 0,
    true
  ), output = textArea(ctx, "", 3);
  output.readOnly = true;
  let status = text(ctx, source.value ? "" : NOT_PLAIN, "xve-note");
  status.setAttribute("role", "status");
  let run = button(ctx, "Translate");
  run.addEventListener("click", () => {
    source.value.trim() && (status.textContent = ctx.t("Translating..."), provider.translate(source.value, { to: language.value }).then((value) => {
      output.value = value, status.textContent = "";
    }).catch(() => {
      status.textContent = ctx.t("The translation provider could not translate this text.");
    }));
  }), await showDialog(ctx, {
    name: "translate",
    heading: "Translate",
    okLabel: "Replace",
    body: [
      field(ctx, "Cell text", source),
      field(ctx, "Translate to", language),
      row(ctx, run),
      field(ctx, "Translation", output),
      status
    ],
    opened: () => language.focus(),
    submit: () => {
      if (output.value.trim())
        return replaceActiveText(ctx, output.value), output.value;
    }
  });
}

export { openThesaurus, openTranslate };
