import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Shape Format > Add Text: the text inside the selected shape, one paragraph per line. */
export declare function createShapeTextDialog(getView: () => EditorView | undefined): FormatDialog;
