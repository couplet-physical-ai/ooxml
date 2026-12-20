/**
 * One half of a carried-text morph: where its text is anchored and how wide
 * each of its lines is. See `morph-text-frame` for what PowerPoint does with it.
 *
 * @module render/morph-text-frame-read
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { RenderParagraph } from './paragraph-types.js';
/**
 * Advance width of `text` painted in the canvas `font` shorthand, or
 * `undefined` when nothing can measure (no DOM).
 */
export type MorphTextMeasure = (text: string, font: string, kerning: boolean) => number | undefined;
/** The default measurer: a 2D canvas, the same one the text renderer uses. */
export declare const measureMorphTextWithCanvas: MorphTextMeasure;
/** What one half contributes: its anchor and its paragraphs' line extents. */
export interface TextFrame {
    anchorX: number;
    anchorY: number;
    align: string;
    vAlign: string;
    /** Column width the paragraphs lay out in. */
    available: number;
    wraps: boolean;
    /** Left and top body insets, in px from the element's own box. */
    insetLeft: number;
    insetTop: number;
    /** Bottom body inset and the element's height, for middle and bottom anchors. */
    insetBottom: number;
    boxHeight: number;
    /** `a:bodyPr/@anchorCtr`: the paragraphs are centred as one shrink-wrapped block. */
    anchorCenter: boolean;
    /**
     * A distributed or justified vertical anchor: the column spreads several
     * paragraphs over the box (`space-between`) rather than centring them.
     */
    anchorSpread?: boolean;
    paragraphs: FrameParagraph[];
}
/** One paragraph of a {@link TextFrame}. */
export interface FrameParagraph {
    text: string;
    fonts: string[];
    /** Largest run font size (px), the paragraph's line extent for alignment. */
    size: number;
    runs: RenderParagraph['runs'];
    /** Font size (px) of the paragraph's own strut: its line boxes are at least this tall. */
    strut: number;
    /** The canvas font of the paragraph's strut (the body's face at its strut size). */
    strutFont: string;
    /** The CSS `line-height` the paragraph lays out with. */
    lineHeight: number | string;
    /**
     * The gap (px) below the paragraph: its own `margin-bottom` plus the next
     * paragraph's `margin-top`, which the flex column adds.
     */
    spaceAfterPx: number;
    /** `margin-top` (px) above the paragraph; only the first one's moves the block. */
    spaceBeforePx?: number;
    /** The relative `top` (px) that puts the paragraph on PowerPoint's baselines. */
    baselineShiftPx?: number;
    /** `margin-left` and `text-indent` (px) the paragraph is laid out with. */
    marginLeftPx: number;
    textIndentPx: number;
    /** Font size (px) of the paragraph element itself, before its runs. */
    ownStrut: number;
    /** The paragraph's own `text-align` and `text-align-last`, as painted. */
    textAlign: string;
    textAlignLast: string | undefined;
    /** Whether a margin, indent or space before moves its lines off the plain column. */
    indented: boolean;
}
/**
 * Whether `element` paints anything besides its text: a picture, a group, a
 * fill or an outline. Such a pair's text can only be carried apart from its
 * body (see `morph-text-body`).
 */
export declare function paintsBody(element: PptxElement): boolean;
/** What {@link readFrame} may accept beyond a plain, upright, body-less text box. */
export interface ReadFrameOptions {
    /**
     * Accept a rotated box. Its frame is read in the box's own, unrotated
     * coordinates, so the caller has to rotate whatever it derives from it.
     */
    rotated?: boolean;
    /** Accept a box that paints a fill or an outline, reading only its text. */
    withBody?: boolean;
    /**
     * Accept a horizontally flipped box. Its text is painted unmirrored (see
     * `text-flip-compensation`), so it reads like an unflipped box's as long
     * as its left and right insets match, at any rotation.
     */
    flippedH?: boolean;
}
export declare function readFrame(element: PptxElement, options?: ReadFrameOptions): TextFrame | undefined;
export declare function paragraphWidth(paragraph: FrameParagraph, measure: MorphTextMeasure): number | undefined;
//# sourceMappingURL=morph-text-frame-read.d.ts.map