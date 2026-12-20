import { modelToDoc, docToModel } from './chunk-K4FGM2B5.js';
import { translate } from './chunk-Z7YCQDRB.js';
import { documentPropertyChoice, documentPropertyControl, documentPropertyValue, glossaryBlocksCopy, glossaryEntryKey } from 'ooxml-core/docx';
import { everyControlSpan, insertBoundControl, limitedSlice } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { Slice, Fragment } from 'prosemirror-model';

var counter = 0;
function insertDocumentProperty(view, model, id, locale) {
  if (!view.editable) return false;
  let used = new Set(everyControlSpan(view.state.doc).map((span) => span.control.id)), label = translate(
    locale,
    documentPropertyChoice(id)?.label ?? id
  ), made = documentPropertyControl(id, used, label), choice = documentPropertyChoice(id);
  if (!made || !choice) return false;
  let tr = insertBoundControl(
    view.state,
    { ...made.control, alias: label, tag: choice.label },
    documentPropertyValue(model, id),
    `[${label}]`
  );
  return tr ? (view.dispatch(closeHistory(tr).scrollIntoView()), true) : false;
}
function insertGlossaryEntry(view, model, entry) {
  if (!view.editable || !entry.blocks.length) return false;
  let blocks = glossaryBlocksCopy(entry.blocks, `qp${Date.now().toString(36)}-${counter++}-`), content;
  try {
    content = modelToDoc({ ...model, blocks }).content;
  } catch {
    return false;
  }
  let depth = content.childCount === 1 && content.firstChild?.type.name === "paragraph" ? 1 : 0, slice = limitedSlice(view.state, new Slice(content, depth, depth));
  return view.dispatch(closeHistory(view.state.tr.replaceSelection(slice)).scrollIntoView()), true;
}
function selectionBlocks(view, model) {
  let { selection } = view.state;
  if (!selection.empty)
    try {
      let slice = selection.content(), doc = view.state.doc.type.create(view.state.doc.attrs, Fragment.from(slice.content)), blocks = docToModel(doc, model).blocks;
      return blocks.length ? blocks : void 0;
    } catch {
      return;
    }
}
async function runQuickPart(view, model, command, locale, shared = []) {
  if (command.kind === "property") insertDocumentProperty(view, model, command.id, locale);
  else {
    let entry = (command.shared ? shared : model.glossary ?? []).find((item) => glossaryEntryKey(item) === command.key);
    entry && insertGlossaryEntry(view, model, entry);
  }
  view.focus();
}

export { insertDocumentProperty, insertGlossaryEntry, runQuickPart, selectionBlocks };
