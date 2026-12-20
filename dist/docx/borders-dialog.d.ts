import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Word's Borders and Shading dialog for paragraphs: sides, one pen (style, width, colour) and a fill. */
export declare function createBordersDialog(getView: () => EditorView | undefined): FormatDialog;
