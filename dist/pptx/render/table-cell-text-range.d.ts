/**
 * table-cell-text-range.ts: text-offset edits on rich segments for the table
 * cell editor. Offsets count a paragraph or line break as one character, as
 * `segmentsPlainText` spells them.
 *
 * @module render/table-cell-text-range
 */
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
/**
 * Apply `updates` to the characters in `[start, end)`, splitting the runs at
 * the range's edges. Breaks pass through unchanged.
 */
export declare function styleSegmentsRange(segments: readonly TextSegment[], start: number, end: number, updates: Partial<TextStyle>): TextSegment[];
/** The word around `offset` (non-space characters on either side), as PowerPoint formats it. */
export declare function wordRangeAt(text: string, offset: number): {
    start: number;
    end: number;
};
/**
 * Turn the paragraph break at text offset `offset` into a soft line break
 * (`a:br`): the two paragraphs it separated become one, laid out as the first.
 */
export declare function toLineBreakAt(segments: readonly TextSegment[], offset: number): TextSegment[];
//# sourceMappingURL=table-cell-text-range.d.ts.map