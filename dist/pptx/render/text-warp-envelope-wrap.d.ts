import type { EnvelopeSegmentInput } from './text-warp-envelope-types.js';
/** The `a:bodyPr` properties that decide whether, and how wide, the block wraps. */
export interface EnvelopeTextBody {
    /** Left inset in px (`a:bodyPr/@lIns`); the OOXML default when absent. */
    bodyInsetLeft?: number;
    /** Right inset in px (`a:bodyPr/@rIns`); the OOXML default when absent. */
    bodyInsetRight?: number;
    /** `a:bodyPr/@wrap`: `'none'` keeps each paragraph on one row. */
    textWrap?: string;
}
/** One character of a paragraph with the run it came from and its advance. */
export interface EnvelopeWrapItem {
    seg: EnvelopeSegmentInput;
    char: string;
    advance: number;
}
/**
 * The width a `boxWidth`-wide shape wraps its text at: the box less its left
 * and right insets, or `undefined` (no wrapping) when `body` is absent or
 * says `wrap="none"`.
 */
export declare function envelopeWrapWidth(boxWidth: number, body: EnvelopeTextBody | undefined): number | undefined;
/**
 * Break one paragraph's characters into rows no wider than `maxWidth`
 * (see the module comment). With `maxWidth` `undefined` the paragraph stays
 * one row, unchanged.
 */
export declare function wrapEnvelopeParagraph(items: EnvelopeWrapItem[], maxWidth: number | undefined): EnvelopeWrapItem[][];
//# sourceMappingURL=text-warp-envelope-wrap.d.ts.map