/**
 * Pure, framework-agnostic comment-array transforms, shared by every binding.
 *
 * Operates on a single slide's comment list (the "active slide" slice). Each
 * mutator returns the NEW full comment array, or `null` when nothing changed
 * (blank text / id-not-found), so the host can write the result back
 * history-aware.
 *
 * No framework imports.
 */
import type { PptxComment, PptxCommentMention } from 'ooxml-core/pptx';
/** Generate a stable, collision-resistant comment id. */
export declare function generateCommentId(): string;
/**
 * Append a new comment to a comment list. `mentions` are offsets into `text` as typed; they move
 * with the trim.
 * @returns the NEW full comment array, or `null` when `text` is blank.
 */
export declare function addCommentToList(comments: PptxComment[], text: string, authorName: string, x?: number, y?: number, elementId?: string, mentions?: readonly PptxCommentMention[]): PptxComment[] | null;
/**
 * Remove a comment (by id) from a comment list. Searches the whole tree, so
 * a nested reply (at any depth) is removed just like a top-level comment.
 * @returns the NEW full comment array, or `null` when nothing changed.
 */
export declare function removeCommentFromList(comments: PptxComment[], id: string): PptxComment[] | null;
/**
 * Update the text of a comment (by id) anywhere in the tree (top-level rows
 * and nested `replies`, at any depth). Given `mentions` (offsets into `text`
 * as typed) replace the comment's; without them, its own mentions follow the
 * edit, and one the edit touches is dropped.
 * @returns the NEW full comment array, or `null` when `text` is blank or the
 *   comment is not found.
 */
export declare function editCommentInList(comments: PptxComment[], id: string, text: string, mentions?: readonly PptxCommentMention[]): PptxComment[] | null;
/**
 * Append a threaded reply under the top-level comment `parentId`.
 *
 * The reply is nested inside the parent's `replies` array and stamped with
 * `threadId`/`parentId` (mirroring React's `handleSubmitReply`), inheriting
 * the parent's `elementId` anchor when it has one. `mentions` are offsets
 * into `text` as typed; they move with the trim.
 * @returns the NEW full comment array, or `null` when `text` is blank or the
 *   parent is not found.
 */
export declare function replyToCommentInList(comments: PptxComment[], parentId: string, text: string, authorName: string, mentions?: readonly PptxCommentMention[]): PptxComment[] | null;
/**
 * Toggle the `resolved` flag of a comment (by id) in a comment list. Searches
 * the whole tree, so a nested reply (at any depth) can be resolved just like
 * a top-level comment.
 * @returns the NEW full comment array, or `null` when nothing changed.
 */
export declare function toggleCommentResolvedInList(comments: PptxComment[], id: string): PptxComment[] | null;
//# sourceMappingURL=comments-list.d.ts.map