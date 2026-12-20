import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** The Split Cells dialog; OK splits the cell around the selection into the chosen grid. */
export declare function createSplitCellsDialog(viewOf: () => EditorView | undefined): FormatDialog;
