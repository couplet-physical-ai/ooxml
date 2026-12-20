/** The selected body content as its own document, for Word's "Selection" page range of a PDF. */
import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorState } from 'prosemirror-state';
/**
 * `model` with only the blocks the selection covers, cut at the selection's ends (a partly
 * selected paragraph keeps its formatting and only the selected text). Undefined when the
 * selection is empty. Sections, styles, notes, headers and footers stay the document's own.
 */
export declare function selectionModel(state: EditorState, model: DocumentModel): DocumentModel | undefined;
