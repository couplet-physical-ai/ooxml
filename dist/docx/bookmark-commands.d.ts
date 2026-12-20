import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export declare const MAX_BOOKMARK_LENGTH = 40;
export type BookmarkNameProblem = 'empty' | 'start' | 'characters' | 'length';
/**
 * Word's bookmark naming rule: a letter first, then letters, digits and underscores, at most 40
 * characters, no spaces. Returns the first rule the name breaks, or null when it is valid. Names
 * starting with `_` are Word's hidden bookmarks, which only Word itself creates.
 */
export declare function bookmarkNameProblem(name: string): BookmarkNameProblem | null;
/** A bookmark of the body and the document range it covers. */
export interface BookmarkRange {
    name: string;
    from: number;
    to: number;
}
/**
 * The bookmarks of `doc` in document order (by where they start), each from its start to its end.
 * A bookmark whose end is outside the body ends with the paragraph it starts in.
 */
export declare function bookmarkRanges(doc: ProseMirrorNode): BookmarkRange[];
/**
 * Adds the bookmark `name` around `from`..`to` of `tr.doc` (a position for an empty one),
 * replacing a bookmark of the same name compared without regard to case, as Word does.
 */
export declare function setBookmark(tr: Transaction, name: string, from: number, to?: number): Transaction;
export type BookmarkOrder = 'name' | 'location';
/** Bookmark names, by name or in document order; Word's hidden `_` ones only with `hidden`. */
export declare function listBookmarks(view: EditorView, { order, hidden }?: {
    order?: BookmarkOrder;
    hidden?: boolean;
}): string[];
/**
 * Word's Bookmark > Add: bookmarks the selection (an empty bookmark at the caret). A bookmark of
 * the same name (compared without regard to case) moves here, as in Word. Returns `added`,
 * `moved`, or the naming problem.
 */
export declare function addBookmark(view: EditorView, name: string): 'added' | 'moved' | BookmarkNameProblem | 'unavailable';
/** Bookmark > Delete: removes the named bookmark, leaving its text. Returns whether it existed. */
export declare function deleteBookmark(view: EditorView, name: string): boolean;
/** Bookmark > Go To (and Go To on the Find menu): selects the bookmark and scrolls to it. */
export declare function goToBookmark(view: EditorView, name: string): boolean;
