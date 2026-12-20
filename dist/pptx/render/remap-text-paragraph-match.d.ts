/**
 * Content-based pairing of the inline editor's paragraphs with the paragraphs
 * they were edited from, for {@link remapTextToSegments}.
 *
 * Mapping paragraph N of the edited text to original paragraph N is wrong as
 * soon as a paragraph is split (Enter in the middle of one), inserted, pasted
 * or deleted anywhere but the end: everything after the edit shifts by one and
 * borrows the level, paragraph properties and run styles of an unrelated
 * neighbour, and the last original falls off the end and loses its metadata.
 *
 * The heuristic, in order:
 *
 * 1. Both sides are normalised: the display-only bullet marker is dropped (the
 *    same `dedicatedBulletMarker` rule the remap uses to strip a rendered
 *    "1. " or "• " the editor echoes back) and the text is trimmed.
 * 2. Each edited/original pair gets an integer score. Identical text scores
 *    1000. When the shorter text survives intact inside the longer one (as a
 *    prefix, a suffix, or a prefix plus suffix around an insertion) the pair
 *    is a containment and scores 500 plus up to 250 by length ratio, which is
 *    what both halves of a split and a paragraph with words added or removed
 *    look like. Otherwise the shared prefix plus shared suffix must cover at
 *    least half of the shorter text (a partially retyped paragraph) and the
 *    pair scores up to 250. Anything else does not match.
 * 3. An order-preserving one-to-one alignment maximising the total score is
 *    chosen (longest-common-subsequence style dynamic programming). On equal
 *    totals the earlier edited paragraph keeps the match, so the first half
 *    of a split stays paired with its origin, and the earlier original wins.
 * 4. Unmatched edited paragraphs facing unmatched originals in the same gap
 *    between two matches pair positionally: a fully retyped paragraph keeps
 *    its slot instead of being treated as new.
 * 5. Every other unmatched edited paragraph is an insert (or the split-off
 *    tail) and inherits from the nearest preceding matched original - never
 *    from an unrelated later one. With no preceding match it inherits from
 *    the original paragraph that follows it (Enter at the very start).
 * 6. Unmatched paragraphs past the last original are appends and keep the
 *    append semantics (`continueAutoNumberedParagraph`, no paragraph
 *    metadata policy imposed).
 */
import type { TextSegment } from 'ooxml-core/pptx';
/** One paragraph of the original segments, with the terminator that ended it. */
export interface OriginalParagraph {
    segments: TextSegment[];
    /** The paragraph-break segment; core carries an empty paragraph's metadata on it. */
    terminator?: TextSegment;
}
/** How one edited paragraph relates to the original paragraphs. */
export type ParagraphMapping = 
/** Edited from `original`: restore its paragraph metadata. */
{
    kind: 'matched';
    original: number;
}
/** New paragraph inside the text, `offset` paragraphs after its `donor`. */
 | {
    kind: 'inserted';
    donor: number;
    offset: number;
}
/** New paragraph past the last original, `offset` paragraphs after it. */
 | {
    kind: 'appended';
    donor: number;
    offset: number;
};
/** Split segments into paragraphs at every paragraph break, keeping the break. */
export declare function splitOriginalParagraphs(segments: readonly TextSegment[]): OriginalParagraph[];
/** The comparable content of an original paragraph (no marker, trimmed). */
export declare function originalParagraphText(paragraph: OriginalParagraph): string;
/** The comparable content of an edited paragraph relative to `paragraph`'s marker. */
export declare function editedParagraphText(text: string, paragraph: OriginalParagraph): string;
/** Integer similarity of two normalised paragraph texts; 0 means no match. */
export declare function paragraphSimilarity(edited: string, original: string): number;
/**
 * Order-preserving one-to-one alignment: for each edited paragraph the index
 * of the original it matches, or `undefined`.
 */
export declare function alignParagraphs(editedTexts: readonly string[], originals: readonly OriginalParagraph[]): Array<number | undefined>;
/** Decide, for every edited paragraph, which original it takes its metadata from. */
export declare function mapEditedParagraphs(editedTexts: readonly string[], originals: readonly OriginalParagraph[]): ParagraphMapping[];
//# sourceMappingURL=remap-text-paragraph-match.d.ts.map