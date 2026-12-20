import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Word's Paragraph dialog: alignment, indentation, spacing, line spacing and pagination. */
export declare function createParagraphDialog(getView: () => EditorView | undefined, getModel: () => DocumentModel): FormatDialog;
