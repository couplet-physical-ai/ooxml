import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/** Document recording preferences share the ordinary dialog and core history/collaboration path. */
export declare function createReviewOptionsDialog(getView: () => EditorView | undefined): FormatDialog;
