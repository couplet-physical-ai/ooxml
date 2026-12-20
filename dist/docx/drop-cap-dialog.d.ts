import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Word's position, font, height and text-distance controls for the selected initial. */
export declare function createDropCapDialog(getView: () => EditorView | undefined): FormatDialog;
