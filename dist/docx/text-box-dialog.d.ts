import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Insert > Text Box: inserts an inline box at the selection, or edits the selected simple box. */
export declare function createTextBoxDialog(getView: () => EditorView | undefined): FormatDialog;
