import { customizationOf } from './chunk-CGNP62JI.js';
import { textInput, listBox, text, field, row } from './chunk-WF4LZ3FD.js';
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
import { spellingTargets } from 'ooxml-core/xlsx';
import { spellingTokens, replaceWordAt } from 'ooxml-core/text';
import { target } from 'ooxml-core/xlsx/ui';

var CHUNK = 400;
async function misspelled(ctx, targets, signal) {
  let provider = customizationOf(ctx).proofing.spelling, words = [...new Set(targets.flatMap((t) => t.tokens.map((token) => token.word)))], found = /* @__PURE__ */ new Map();
  if (!provider) return found;
  let language = customizationOf(ctx).proofing.language ?? ctx.locale();
  for (let i = 0; i < words.length; i += CHUNK) {
    if (signal.aborted) return found;
    let result = await provider.check(words.slice(i, i + CHUNK), { language, signal });
    for (let [word, suggestions] of Object.entries(result)) found.set(word, suggestions);
  }
  return found;
}
var cellText = (ctx, at) => {
  let cell = target(ctx)?.ws.rows.get(at.row)?.get(at.col);
  return cell && cell.formula === void 0 && typeof cell.value == "string" ? cell.value : void 0;
};
async function openSpelling(ctx) {
  let t = target(ctx), provider = customizationOf(ctx).proofing.spelling;
  if (!t || !provider) return;
  let sheetIndex = t.sheet, { targets: all, skipped } = spellingTargets(t.ws), at = t.active, startIndex = all.findIndex(
    (target) => target.at.row > at.row || target.at.row === at.row && target.at.col >= at.col
  ), targets = startIndex <= 0 ? all : [...all.slice(startIndex), ...all.slice(0, startIndex)], unknown = /* @__PURE__ */ new Map(), abort = new AbortController(), ignored = /* @__PURE__ */ new Set(), cell = 0, offset = 0, context = textInput(ctx, "");
  context.readOnly = true;
  let word = textInput(ctx, "");
  word.readOnly = true;
  let change = textInput(ctx, ""), suggestions = listBox(ctx, "Suggestions", (value) => change.value = value), status = text(ctx, "", "xve-note");
  status.setAttribute("role", "status");
  let ignoreOnce = button(ctx, "Ignore Once"), ignoreAll = button(ctx, "Ignore All"), addWord = button(ctx, "Add to Dictionary"), changeOnce = button(ctx, "Change", true), changeAll = button(ctx, "Change All");
  addWord.disabled = !provider.addWord, provider.addWord || (addWord.title = ctx.t("The spelling provider has no user dictionary."));
  let actions = [ignoreOnce, ignoreAll, addWord, changeOnce, changeAll], next = () => {
    for (; cell < targets.length; cell++, offset = 0) {
      let target = targets[cell], current2 = cellText(ctx, target.at);
      if (current2 !== void 0) {
        for (let token of spellingTokens(current2))
          if (token.start >= offset && unknown.has(token.word) && !ignored.has(token.word))
            return { target, start: token.start, word: token.word };
      }
    }
  }, current, show = () => {
    current = next();
    for (let action of actions) action.disabled = !current;
    if (addWord.disabled = !current || !provider.addWord, !current) {
      context.value = "", word.value = "", change.value = "", suggestions.setItems([]), status.textContent = ctx.t(
        skipped ? "The spelling check is complete. Cells with mixed formatting were not checked." : "The spelling check is complete for the entire sheet."
      );
      return;
    }
    status.textContent = "", context.value = cellText(ctx, current.target.at) ?? "", word.value = current.word;
    let list = unknown.get(current.word) ?? [];
    suggestions.setItems(list.map((value) => [value, value])), change.value = list[0] ?? "", list[0] && suggestions.select(list[0]), ctx.selection.set({
      active: current.target.at,
      anchor: current.target.at,
      ranges: [{ start: current.target.at, end: current.target.at }]
    }), ctx.grid()?.scrollTo(current.target.at);
  }, apply = (all2) => {
    let live = target(ctx);
    if (!current || !live || live.sheet !== sheetIndex || !change.value) return;
    let { word: from } = current, to = change.value;
    live.session.batch("Spelling", () => {
      for (let target of all2 ? targets : [current.target]) {
        let value = cellText(ctx, target.at);
        if (value === void 0) continue;
        let text2 = value, tokens = spellingTokens(value).filter((token) => token.word === from).filter((token) => all2 || target === current.target && token.start === current.start).reverse();
        for (let token of tokens) text2 = replaceWordAt(text2, token.start, from, to);
        text2 !== value && live.session.setCellValue(sheetIndex, target.at.row, target.at.col, text2);
      }
    }), offset = current.start + to.length, show();
  };
  ignoreOnce.addEventListener("click", () => {
    current && (offset = current.start + current.word.length), show();
  }), ignoreAll.addEventListener("click", () => {
    current && ignored.add(current.word), show();
  }), addWord.addEventListener("click", () => {
    if (!current) return;
    let added = current.word;
    Promise.resolve(
      provider.addWord?.(added, customizationOf(ctx).proofing.language ?? ctx.locale())
    ).then(() => ignored.add(added)).catch(() => ctx.toast(ctx.t("The word could not be added to the dictionary."), "error")).finally(show);
  }), changeOnce.addEventListener("click", () => apply(false)), changeAll.addEventListener("click", () => apply(true)), await showDialog(ctx, {
    name: "spelling",
    heading: "Spelling",
    okLabel: null,
    body: [
      field(ctx, "Cell text", context),
      field(ctx, "Not in Dictionary", word),
      field(ctx, "Change to", change),
      suggestions.element,
      status,
      row(ctx, ...actions)
    ],
    opened: () => {
      for (let action of actions) action.disabled = true;
      status.textContent = ctx.t("Checking..."), misspelled(ctx, targets, abort.signal).then((found) => {
        abort.signal.aborted || (unknown = found, show());
      }).catch(() => {
        abort.signal.aborted || (status.textContent = ctx.t("The spelling provider could not check this sheet."));
      });
    }
  }), abort.abort();
}

export { openSpelling };
