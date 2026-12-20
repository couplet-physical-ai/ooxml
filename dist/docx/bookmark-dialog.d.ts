import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
/**
 * Word's Bookmark dialog: bookmark the selection under a name, or go to or delete a bookmark.
 * The list is sorted by name or by location, and shows Word's hidden bookmarks on request.
 */
export declare function createBookmarkDialog(getView: () => EditorView | undefined): FormatDialog;
