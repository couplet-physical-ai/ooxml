/**
 * Which characters of a slide's text the Find bar highlights, shared by every binding's text
 * renderer: the matches of the active slide grouped by element and text segment, a segment's text
 * split into plain and highlighted chunks, and the runs of `buildParagraphs` split at match
 * boundaries. DOM-free; a binding only wraps a highlighted piece in
 * `<mark data-pptx-find-match="match|current">` styled with {@link findMatchMarkStyle}.
 *
 * Only a top-level shape's own text is highlighted (as React always did): matches in a table
 * cell, a SmartArt node, a group member, a chart or the speaker notes select their element but
 * draw no mark.
 *
 * @module render/find-text-highlight
 */
import type { FindResult } from './find-replace.js';
import type { RenderParagraph } from './paragraph-types.js';
import type { RunStyle } from './text-run-style.js';
/** The attribute on a highlighted piece of text: `current` for the current match, else `match`. */
export declare const FIND_MATCH_ATTRIBUTE = "data-pptx-find-match";
/** A highlighted piece: one of the matches, or the current match. */
export type FindMatchKind = 'match' | 'current';
/** One match inside a text segment, in characters of the segment's text. */
export interface FindTextHighlight {
    startOffset: number;
    length: number;
    /** The match the Find bar is on. */
    isCurrent: boolean;
}
/** The highlights of one element, by `textSegments` index. */
export type ElementFindHighlights = ReadonlyMap<number, readonly FindTextHighlight[]>;
/** The highlights of a slide, by element id. */
export type SlideFindHighlights = ReadonlyMap<string, ElementFindHighlights>;
/** A piece of text and whether it is highlighted. */
export interface FindTextChunk {
    text: string;
    match?: FindMatchKind;
}
/** The matches of slide `slideIndex`, grouped by element and segment, the current one marked. */
export declare function findTextHighlightsByElement(matches: readonly FindResult[], currentIndex: number, slideIndex: number): Map<string, Map<number, FindTextHighlight[]>>;
/**
 * Split `text` into plain and highlighted chunks. Highlights are clipped to the text, and an
 * overlapping match (the search counts them) only highlights what the previous one did not.
 */
export declare function splitTextByFindHighlights(text: string, highlights: readonly FindTextHighlight[] | undefined): FindTextChunk[];
/** The inline style of a highlighted piece (the current match is orange, the others yellow). */
export declare function findMatchMarkStyle(kind: FindMatchKind): RunStyle;
/**
 * The paragraphs of `buildParagraphs` with each run that holds a match split at the match
 * boundaries, the highlighted pieces carrying `findMatch`. Returns `paragraphs` itself when the
 * element has no highlights.
 */
export declare function highlightFindMatches(paragraphs: RenderParagraph[], highlights: ElementFindHighlights | undefined): RenderParagraph[];
//# sourceMappingURL=find-text-highlight.d.ts.map