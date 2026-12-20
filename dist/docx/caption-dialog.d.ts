import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Word's Caption dialog: a label, its numbered `SEQ` field and optional text, above or below. */
export declare function createCaptionDialog(getView: () => EditorView | undefined, getModel: () => DocumentModel): FormatDialog;
