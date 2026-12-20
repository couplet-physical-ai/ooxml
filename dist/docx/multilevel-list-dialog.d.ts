import { type DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Creates a fresh definition for the selection; imported definitions remain untouched. */
export declare function createMultilevelListDialog(getView: () => EditorView | undefined, getModel: () => DocumentModel, canEdit?: () => boolean): FormatDialog;
