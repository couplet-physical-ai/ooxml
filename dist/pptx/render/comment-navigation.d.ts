/**
 * Review > Comments navigation and bulk delete: Previous / Next across slides in document
 * order, Delete (the current comment), Delete All Comments on This Slide / in This Presentation.
 *
 * Pure functions over the deck's slides, shared by every binding; a binding only supplies its
 * slides, its current slide, a slide navigator and its history-aware slide writer. The
 * "current comment" cursor is DOM-derived (`trackActiveComment`) so each binding's own comments
 * panel needs only to tag its rows with `data-comment-id`.
 *
 * @module render/comment-navigation
 */
import type { PptxComment } from 'ooxml-core/pptx';
/** The slide fields comment navigation reads and rewrites. */
export interface SlideWithComments {
    comments?: PptxComment[] | undefined;
}
export interface CommentLocation {
    slideIndex: number;
    commentId: string;
}
/** Top-level comments (a thread is one stop) in slide order, then comment order. */
export declare function listCommentLocations(slides: readonly SlideWithComments[]): CommentLocation[];
/** The location of comment `id` (a reply resolves to its thread's top-level comment). */
export declare function findCommentLocation(slides: readonly SlideWithComments[], id: string | null | undefined): CommentLocation | null;
/**
 * The comment after (`1`) or before (`-1`) `current`, wrapping around the deck like PowerPoint.
 * With no current comment, Next goes to the first one on or after `currentSlide` and Previous to
 * the last one on or before it. Null when the deck has no comments.
 */
export declare function adjacentComment(slides: readonly SlideWithComments[], current: CommentLocation | null, currentSlide: number, direction: 1 | -1): CommentLocation | null;
/** `slides` without comment `id` (any depth), or null when it is not there. */
export declare function removeCommentFromSlides<T extends SlideWithComments>(slides: readonly T[], id: string): T[] | null;
/** `slides` with every comment on slide `slideIndex` removed, or null when it had none. */
export declare function clearSlideComments<T extends SlideWithComments>(slides: readonly T[], slideIndex: number): T[] | null;
/** `slides` with every comment in the presentation removed, or null when there were none. */
export declare function clearAllComments<T extends SlideWithComments>(slides: readonly T[]): T[] | null;
/** Attribute every binding's comments panel tags a comment row with. */
export declare const COMMENT_ID_ATTR = "data-comment-id";
/** Set on the row of the comment the ribbon cursor is on. */
export declare const COMMENT_ACTIVE_ATTR = "data-comment-active";
/**
 * Scroll the row of comment `id` into view, focus it and mark it active (clearing the mark on
 * every other row). Returns false when no row is rendered (the panel is closed).
 */
export declare function revealComment(root: ParentNode, id: string): boolean;
/**
 * Report the comment a click or focus lands on (any element inside a tagged row), so the ribbon
 * cursor follows the user's own picks in the panel. Returns the disposer.
 */
export declare function trackActiveComment(root: Document | ShadowRoot, onChange: (commentId: string) => void): () => void;
//# sourceMappingURL=comment-navigation.d.ts.map