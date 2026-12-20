/** One mention: `length` characters of the text from `start`, the `@` included. */
export interface OfficeCommentMention {
    start: number;
    length: number;
    /** The mentioned person's id in the product's people list. */
    id?: string;
    /** The mentioned person's display name. */
    name?: string;
}
/** A person the typeahead offers. */
export interface OfficeMentionCandidate {
    id: string;
    name: string;
    initials?: string;
}
/** One run of a comment's text: plain text or a mention. */
export interface OfficeCommentSegment {
    kind: 'text' | 'mention';
    text: string;
    id?: string;
    name?: string;
}
/**
 * The text split into plain runs and mentions. Spans out of range, empty or overlapping an earlier
 * one are ignored (the offsets can come from a file another program edited).
 */
export declare function commentSegments(text: string, mentions?: readonly OfficeCommentMention[]): OfficeCommentSegment[];
/** The `@` token being typed: the text after the `@`, lower-cased, and where the `@` is. */
export interface OfficeMentionQuery {
    query: string;
    start: number;
}
/**
 * The `@` token just left of `caret`, or `null`. The `@` must start the text or follow whitespace and
 * the token holds no whitespace, so an e-mail address does not open the typeahead.
 */
export declare function mentionQueryAt(text: string, caret: number): OfficeMentionQuery | null;
/** The candidates a query matches, best first: name prefixes, then names or initials containing it. */
export declare function matchMentionCandidates<C extends OfficeMentionCandidate>(candidates: readonly C[], query: string, limit?: number): C[];
/** The text, mentions and caret after a pick from the typeahead. */
export interface OfficeMentionInsertion {
    text: string;
    mentions: OfficeCommentMention[];
    caret: number;
}
/**
 * The `@` token at `caret` (or the caret itself) replaced by `@<name>` and a space, with the new span
 * (the `@` included, as Office records it) and the spans after it shifted. A span the token overlaps
 * (a pick made inside an existing mention) is dropped, so the text is never claimed twice.
 */
export declare function insertMention(text: string, mentions: readonly OfficeCommentMention[] | undefined, caret: number, candidate: OfficeMentionCandidate): OfficeMentionInsertion;
/** What a box posts: its text without the surrounding whitespace, and the spans moved with it. */
export declare function trimMentionText(text: string, mentions: readonly OfficeCommentMention[] | undefined): {
    text: string;
    mentions: OfficeCommentMention[];
};
/**
 * The spans after the text changed from `before` to `after` by one edit (typing, deleting or a
 * paste): spans before the changed part stay, spans after it move by the length change, and a span
 * the edit touches is dropped. The same array when the text did not change.
 */
export declare function followTextEdit(before: string, after: string, mentions: readonly OfficeCommentMention[]): readonly OfficeCommentMention[];
