/**
 * Pure, framework-agnostic `@`-mention logic for comment bodies.
 *
 * A comment's text is a flat string; its mentions are offset spans into that
 * string (see `PptxCommentMention`). Every binding needs the same two answers:
 *
 * - DISPLAY: "which slices of this string are mentions?" -> `commentTextSegments`
 *   returns a framework-neutral `CommentTextSegment[]` that a template maps
 *   straight onto spans.
 * - AUTHORING: "the user picked an author from the `@` typeahead"
 *   -> `insertCommentMention` returns the new text, the new mention list, and
 *   where the caret should land.
 *
 * The logic is the format-neutral one in `comments/mentions` (which the shared comments pane uses);
 * this module maps PowerPoint's mention records onto it. No framework imports.
 */
import type { PptxCommentMention, PptxModernCommentAuthor } from 'ooxml-core/pptx';
/** DOM attribute every binding stamps on a rendered mention, for e2e. */
export declare const COMMENT_MENTION_ATTRIBUTE = "data-pptx-comment-mention";
/** CSS class every binding puts on a rendered mention span. */
export declare const COMMENT_MENTION_CLASS = "pptx-comment-mention";
/** One run of a comment body: either inert text or an `@`-mention. */
export interface CommentTextSegment {
    kind: 'text' | 'mention';
    text: string;
    /** Display name of the mentioned author, when it resolved. */
    authorName?: string;
    /** `p188:author` id of the mentioned person. */
    personId?: string;
}
/**
 * Split a comment body into plain-text and mention segments.
 *
 * Overlapping, out-of-range and zero-length spans are ignored rather than
 * producing garbled output, because the offsets come from a foreign file and
 * an edit made outside this library can invalidate them.
 */
export declare function commentTextSegments(text: string, mentions?: PptxCommentMention[]): CommentTextSegment[];
/** Whether this body has at least one renderable mention. */
export declare function hasCommentMentions(text: string, mentions?: PptxCommentMention[]): boolean;
/** An in-progress `@` token the author is typing, for the mention typeahead. */
export interface CommentMentionQuery {
    /** Text typed after the `@`, lower-cased for matching. */
    query: string;
    /** Index of the `@` itself. */
    start: number;
}
/**
 * The `@`-token immediately left of `caret`, or `null` when there is none.
 *
 * The `@` must start the body or follow whitespace, and the token must not
 * contain whitespace, so an email address does not open the picker.
 */
export declare function commentMentionQuery(text: string, caret: number): CommentMentionQuery | null;
/** Authors whose name or initials match a typeahead query, best-first. */
export declare function matchCommentMentionAuthors(authors: PptxModernCommentAuthor[], query: string, limit?: number): PptxModernCommentAuthor[];
/**
 * A comment body trimmed as it is stored, with its mention records moved by the whitespace taken off
 * the front (and any outside the trimmed text dropped). Every other field of a record is kept.
 */
export declare function trimCommentMentions(text: string, mentions: readonly PptxCommentMention[] | undefined): {
    text: string;
    mentions: PptxCommentMention[];
};
/**
 * The mention records after a comment body changed from `before` to `after` (any number of edits,
 * as a save sees them): each moves to where its own text is now, and one whose text is gone is
 * dropped. The same rule the save applies to a loaded comment (`rebaseCommentMentions`).
 */
export declare function followCommentEdit(before: string, after: string, mentions: readonly PptxCommentMention[] | undefined): PptxCommentMention[];
/** Result of accepting an author from the mention typeahead. */
export interface CommentMentionInsertion {
    text: string;
    mentions: PptxCommentMention[];
    /** Where the caret belongs after the insertion. */
    caret: number;
}
/** A brace-wrapped GUID, the shape `mentionId` uses. */
export declare function defaultMentionId(): string;
/**
 * Replace the `@`-token at `caret` with `@<author name>` and record the mention.
 *
 * Existing mentions after the insertion point are shifted by the length delta,
 * so a body with several mentions stays consistent while it is being typed.
 * The inserted span INCLUDES the `@`, which is what Office records.
 */
export declare function insertCommentMention(text: string, mentions: PptxCommentMention[] | undefined, caret: number, author: PptxModernCommentAuthor, generateId?: () => string): CommentMentionInsertion;
//# sourceMappingURL=comment-mentions.d.ts.map