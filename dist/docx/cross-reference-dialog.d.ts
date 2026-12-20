import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Word's Cross-reference dialog for headings, bookmarks and numbered captions. */
export declare function createCrossReferenceDialog(getView: () => EditorView | undefined, getModel: () => DocumentModel, pageOf: (id: string) => string | undefined): FormatDialog;
