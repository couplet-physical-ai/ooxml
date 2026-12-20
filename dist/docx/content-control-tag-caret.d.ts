import { type EditorState, type Transaction } from 'prosemirror-state';
import type { DecorationSet } from 'prosemirror-view';
import { type TagEdge } from './content-control-tag-widgets.js';
export declare function inlineCaretSide(widgets: DecorationSet, selection: EditorState['selection'], prior?: {
    tr: Transaction;
    state: EditorState;
    inside: TagEdge | undefined;
}, clicked?: TagEdge): TagEdge | undefined;
/** Match inherited marks to the visible side of a tagged inline boundary when typing there. */
export declare function inlineCaretMarks(widgets: DecorationSet, inside: TagEdge | undefined, state: EditorState): Transaction | undefined;
