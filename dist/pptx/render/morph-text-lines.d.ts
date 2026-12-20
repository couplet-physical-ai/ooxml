/**
 * Where each WORD of a morphing text box sits once its paragraphs wrap, so a
 * pair whose line breaks differ can be split into the pieces PowerPoint flies
 * on their own (see `morph-text-pieces`).
 *
 * This is a greedy word wrap over the canvas measurement `morph-text-frame`
 * already uses, which is how the browser breaks plain Latin text, followed by
 * the CSS the renderer paints with: `margin-left` and `text-indent` narrow
 * and shift a paragraph's lines, `text-align` places each line (`justify`
 * spreads every line but a paragraph's last over its spaces), a line is as
 * tall as its largest run, paragraph margins open the gaps between them, and
 * the flex column centres or bottom-aligns the whole block for a middle or bottom
 * anchor.
 *
 * A shrink-wrapped (`anchorCtr`) block is as wide as its longest line, centred
 * in the box, as PowerPoint draws it (see `centreBlock`).
 *
 * It refuses anything it cannot reproduce with confidence: mixed font sizes in
 * different faces or under exact line spacing, distributed alignment,
 * transformed or shifted text, a non-breaking space in justified text, a
 * word wider than its column, a break within a pixel of the column edge
 * (where rounding could move it), a shrink-wrapped block that holds a
 * line break, several paragraphs spread over a
 * distributed anchor, and text overflowing a box not anchored at its top
 * (both lay it out alike, but a piece, a copy of the box, loses what spills
 * past its edge, which measured worse than carrying the box).
 *
 * @module render/morph-text-lines
 */
import type { MorphTextMeasure, TextFrame } from './morph-text-frame-read.js';
import type { MorphTextInkMeasure } from './morph-text-ink.js';
import type { MorphTextRect } from './morph-text-spans.js';
export type { MorphTextRect } from './morph-text-spans.js';
/** One word, in px from the element's own top-left corner. */
export interface MorphTextWord {
    /** Paragraph index within the frame. */
    paragraph: number;
    /** Line index within the whole frame. */
    line: number;
    /** Left and right advance extent of the word. */
    x0: number;
    x1: number;
    /** The word's `[start, end)` offsets in its paragraph's text. */
    chars?: [number, number];
    /** Where its glyphs paint, when an ink measurer was given: all of them, and each. */
    ink?: MorphTextRect;
    glyphs?: MorphTextRect[];
}
/** One laid-out line. */
export interface MorphTextLine {
    top: number;
    height: number;
    /** Left edge of the line's first word and right edge of its last. */
    x0: number;
    x1: number;
    /** Whether `justify` spread the line's words apart. */
    justified: boolean;
    /** Where the line's baseline sits below its top, when ink was measured. */
    baseline?: number;
}
/** A frame's words, in reading order, and its lines. */
export interface MorphTextLayout {
    words: MorphTextWord[];
    lines: MorphTextLine[];
    /** Bottom of the last line, plus the space after the last paragraph. */
    bottom: number;
}
/**
 * Lay out `frame` word by word, or `undefined` when its layout cannot be
 * reproduced with confidence.
 *
 * @param ink - Ink measurement; without it the words carry no ink boxes.
 */
export declare function layoutMorphTextWords(frame: TextFrame, measure: MorphTextMeasure, ink?: MorphTextInkMeasure): MorphTextLayout | undefined;
//# sourceMappingURL=morph-text-lines.d.ts.map