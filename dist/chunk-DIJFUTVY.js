import { Slice, Fragment } from 'prosemirror-model';

// src/docx/add-in-selection.ts
var PARAGRAPH_IDENTITY_ATTRS = {
  id: "",
  markRevision: null,
  markInsertion: null,
  numberingRevision: null,
  formatRevision: null,
  restoredParagraphPropertiesXml: null,
  sourceParagraphPropertiesXml: null,
  listLabelText: null,
  bookmarks: [],
  bookmarkAnchors: null,
  permissions: null,
  contentControl: null,
  outerContentControls: null
};
function insertedParagraphAttrs(attrs) {
  let next = { ...attrs };
  for (let [name, value] of Object.entries(PARAGRAPH_IDENTITY_ATTRS))
    name in next && (next[name] = value);
  return next;
}
function wordAddInSelection(current) {
  let live = () => {
    let view = current();
    return view && !view.isDestroyed ? view : void 0;
  };
  return {
    readText() {
      let view = live();
      if (!view) return;
      let { from, to } = view.state.selection;
      if (to - from <= 32768) return view.state.doc.textBetween(from, to, `
`);
    },
    writeText(text) {
      let view = live();
      if (!view?.editable) return false;
      let { state } = view, lines = text.split(/\r\n?|\n/), { schema } = state, paragraph = schema.nodes.paragraph, { $from } = state.selection, attrs = insertedParagraphAttrs($from.parent.attrs), marks = state.storedMarks ?? $from.marks(), transaction = lines.length > 1 && paragraph ? state.tr.replaceSelection(
        new Slice(
          Fragment.from(
            lines.map(
              (line) => paragraph.create(attrs, line ? schema.text(line, marks) : void 0)
            )
          ),
          1,
          1
        )
      ) : state.tr.insertText(text);
      return transaction.docChanged ? (view.dispatch(transaction.scrollIntoView()), view.state.doc !== state.doc) : true;
    }
  };
}

export { insertedParagraphAttrs, wordAddInSelection };
