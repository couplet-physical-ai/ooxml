import { dispatchIsolatedCommand } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { Selection } from 'prosemirror-state';

// src/docx/table-edit-transaction.ts
function dispatchTableEdit(view, transaction) {
  transaction.docChanged && (dispatchIsolatedCommand(view.state, view.dispatch, transaction), view.dispatch(closeHistory(view.state.tr)));
}
function tableCaret(tr, table, tablePos, caret) {
  let position;
  return table.descendants((node, offset) => (node === caret.parent && (position ??= tablePos + offset + 2 + caret.parentOffset), position === void 0)), Selection.near(tr.doc.resolve(position ?? tablePos + 2));
}

export { dispatchTableEdit, tableCaret };
