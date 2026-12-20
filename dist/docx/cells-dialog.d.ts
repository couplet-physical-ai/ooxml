import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** The Delete Cells or Insert Cells dialog for the cells around the selection. */
export declare function createCellsDialog(kind: 'delete' | 'insert', viewOf: () => EditorView | undefined): FormatDialog;
