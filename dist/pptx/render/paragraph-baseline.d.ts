/**
 * Where PowerPoint puts a line's baseline inside its line pitch, and how far
 * CSS has to move a paragraph to match.
 *
 * CSS centres the line height on the font's own ascent and descent (half the
 * leading above, half below), so changing `line-height` by some amount moves
 * every baseline by half of it. PowerPoint does not. Measured on PowerPoint 16
 * slide exports (one-line paragraphs, 49 font and size pairs at single spacing
 * and four fonts at `a:spcPct` 70% to 200% and `a:spcPts` 30 to 60pt, read at
 * 4px per point), with `p` the line pitch, `s` the font size and `D` the
 * descent PowerPoint keeps below the baseline:
 *
 * - Single spacing is a pitch of exactly `1.2 s` for every font, with the
 *   font's own ascent and descent (the Windows metrics, `winAscent` and
 *   `winDescent`) scaled to fill it: the baseline sits `1.2 s a / (a + d)`
 *   from the top of the line, so `D = 1.2 s d / (a + d)`. Calibri measured
 *   0.940 em, Arial 0.975, Georgia 0.969, Segoe UI 0.975, Verdana 0.994.
 * - A line taller than single spacing (`p > 1.2 s`) sits its baseline at
 *   exactly 75% of the pitch, whatever the font: 102% to 200% and every exact
 *   pitch above single all measured `0.75 p` (plus the glyph overshoot).
 * - At single spacing and below, the descent stays at the bottom of the line
 *   and the space is taken above it, `p - D` (100%, 95% and 90%), until that
 *   falls under `0.75 p` (85% and tighter), which holds again.
 *
 * So `baseline = p > 1.2 s ? 0.75 p : max(0.75 p, p - D)`. The jump at single
 * spacing is real: 102% put the Calibri baseline 0.75pt HIGHER than 100% did.
 *
 * The move is the whole difference between that baseline and the one CSS
 * gives the line (see {@link cssBaseline}), single spacing included: fonts
 * differ in where CSS puts their single line (Arial and Georgia sat 1.5pt
 * high at 40pt, Segoe UI 1.4pt low), so no font is left to the flow.
 *
 * @module render/paragraph-baseline
 */
import type { TextStyle } from 'ooxml-core/pptx';
import { powerPointBaseline, powerPointDescent } from 'ooxml-core/pptx';
import type { ParagraphRun, RenderParagraph } from './paragraph-types.js';
import { type BodyTop } from './text-body-top-snap.js';
export { powerPointBaseline, powerPointDescent };
/** A font's ascent and descent in px, as CSS lays a line box out with them. */
export interface FontBox {
    ascent: number;
    descent: number;
    /**
     * The line gap (same unit as `ascent`) PowerPoint adds above the ascent
     * before scaling the box to its pitch; browsers do not expose it (see
     * `font-line-gap`). Absent means none.
     */
    lineGap?: number;
    /**
     * Set when the box describes a stand-in: the font is a web font that has
     * not loaded yet (or is missing), so the browser measured a fallback face.
     * Such a box is never cached, and a paragraph placed from it is settled
     * again once the fonts have loaded (see `paragraph-baseline-settle`).
     */
    provisional?: boolean;
    /** Of a provisional box: the font is a web font that is still loading, so its own box is about to be known. */
    loading?: boolean;
}
/** Ascent and descent of a CSS `font` shorthand, or `undefined` when they cannot be measured. */
export type FontBoxMeasure = (font: string) => FontBox | undefined;
/** One inline box CSS puts on a line: its `line-height` in px and its font's box. */
export interface CssLineBox {
    lineHeight: number;
    font: FontBox;
}
/**
 * The baseline CSS gives a line holding `boxes`, in px from the line's top.
 * Layout works on whole-pixel ascents and descents and floors the leading it
 * puts above a box (`ascent + floor((lineHeight - ascent - descent) / 2)`),
 * which moves a line by up to half a pixel against the unrounded centring.
 */
export declare function cssBaseline(boxes: readonly CssLineBox[]): number;
/**
 * The first `<n>px` size in a CSS `font` shorthand (`NaN` when there is none),
 * the leftmost match of `\d+(\.\d+)?px`. It scans back from each `px` rather
 * than running that pattern, which backtracks quadratically on long digit runs
 * that never reach a `px`.
 */
export declare function fontSizePx(font: string): number;
/**
 * {@link FontBoxMeasure} on a 2D canvas (`fontBoundingBoxAscent` /
 * `fontBoundingBoxDescent`, the metrics the browser lays a line box out
 * with). Answers `undefined` outside a browser. A font that has not settled
 * (see `isFontSettled`: a web font still loading, or one that is missing)
 * is measured on the stand-in the browser paints it with, flagged
 * `provisional` and left out of the cache, so a stand-in's box is never
 * mistaken for the font's own once it has loaded.
 */
export declare const measureFontBoxWithCanvas: FontBoxMeasure;
/** Forget the measured boxes (and the canvas): the faces of the page changed. */
export declare function resetFontBoxCache(): void;
/** What {@link resolveParagraphBaselineShift} reads from one paragraph. */
export interface BaselineShiftInput {
    runs: readonly ParagraphRun[];
    /** The paragraph's `line-height`: its own, else the text body's. */
    lineHeight: number | string;
    /** The paragraph element's own `font-size` (its strut) and `font-family`. */
    strutSizePx: number;
    strutFamily: string;
    measure?: FontBoxMeasure;
    /** Where the paragraph's text body starts, for the pixel snap of its top (see `text-body-top-snap`). */
    bodyTop?: BodyTop;
}
/**
 * How far (px) to move a paragraph down so its baselines sit where PowerPoint
 * puts them (see the module comment), or `undefined` when it needs no move or
 * its lines cannot be modelled: no text, runs in more than one face or (except
 * at an exact pitch above every run's single spacing) more than one size,
 * shifted (superscript, subscript) runs, equations, tabs, ruby or script
 * fallback pieces. Every line of such a paragraph has the same pitch and the
 * same baseline offset, so one move fixes them all and leaves the flow alone.
 */
export declare function resolveParagraphBaselineShift(input: BaselineShiftInput): number | undefined;
/** What {@link baselineShiftOf} reads: one line's size, pitch and font boxes. */
export interface BaselineGeometry {
    /** Font size (px) of the text and its line pitch (px). */
    size: number;
    pitch: number;
    /** The inline boxes on the line: the paragraph strut, then the text run. */
    boxes: readonly [CssLineBox, CssLineBox];
    /** The text's font box at a large size, whose proportions PowerPoint scales to its pitch. */
    reference: FontBox;
    /** The paragraph strut's font size (px). */
    strutSizePx: number;
    /**
     * The boxes are those of a stand-in for a web font that is still loading.
     * Its own proportions are not known yet, so the move is only what the
     * spacing changes from single spacing, which the renderer leaves where the
     * browser puts it; the paragraph is placed again when the font has loaded.
     */
    loading?: boolean;
}
/** How far (px) to move a line so its baseline is PowerPoint's, or `undefined` for no move. */
export declare function baselineShiftOf(geometry: BaselineGeometry): number | undefined;
/** The font a paragraph's text is measured at for the proportions PowerPoint scales to its pitch. */
export declare function referenceFont(style: ParagraphRun['style'], family: string): string;
/**
 * The box PowerPoint scales to its pitch. A Windows or Office font that is
 * missing here (a legacy East Asian one, an Office cloud font, a styled face
 * name) is laid out by PowerPoint on its own metrics, not on the stand-in the
 * browser measured; a web font still loading keeps its path.
 */
export declare function referenceBox(measured: FontBox | undefined, family: string | undefined): FontBox | undefined;
/** {@link resolveParagraphBaselineShift} that also says whether a stand-in font was measured. */
export declare function resolveParagraphBaseline(input: BaselineShiftInput): {
    shift: number | undefined;
    provisional: boolean;
    extentDelta?: number;
} | undefined;
/**
 * How much taller (px) PowerPoint's last line is than its pitch, or `undefined`
 * when it is as tall. PowerPoint ends a text body at the last line's baseline
 * plus the descent, not at the bottom of the line pitch (measured on table
 * rows of one and two paragraphs, Calibri and Arial at 12 to 40pt: a cell
 * grows to `(lines - 1) p + baseline + D + margins`): a pitch above single
 * spacing is shorter than `p` by the quarter of it under the descent, and one
 * below single spacing is taller, since the 75% baseline floor leaves the
 * descent hanging below the line.
 */
export declare function lastLineExtentDelta(size: number, pitch: number, reference: FontBox): number | undefined;
/**
 * Move `paragraph` onto PowerPoint's baselines (see
 * {@link resolveParagraphBaselineShift}) with a relative `top`, which leaves
 * every other paragraph where it is. Skipped for vertical text, the legacy
 * `compatLnSpc` model and a box the browser shrinks to fit at run time.
 */
export declare function applyParagraphBaselineShift(paragraph: RenderParagraph, body: TextStyle | undefined, block: {
    fontFamily: string;
    fontSizePx: number;
}, measure?: FontBoxMeasure, bodyTop?: BodyTop): void;
/** What {@link baselinePlacementStyle} answers: the inline style and what it was made from. */
export interface BaselinePlacement {
    style: Record<string, string | number>;
    shift: number | undefined;
    provisional: boolean;
    /** See {@link lastLineExtentDelta}: how much taller the last line is than its pitch (px). */
    extentDelta?: number;
}
/**
 * The inline style that puts one paragraph block on PowerPoint's baselines (a
 * relative `top`, and the pending marker while its font is a stand-in), or
 * `undefined` when it needs none. Shared by shape text and table cells.
 */
export declare function baselinePlacementStyle(input: BaselineShiftInput): BaselinePlacement | undefined;
/** The custom property that marks a paragraph placed from a stand-in font's box. */
export declare const BASELINE_PENDING_VAR = "--pptx-baseline-pending";
/**
 * What a placement needs to be redone once its font has loaded, as a value a
 * style declaration can carry in every binding: the first text run's font and
 * the paragraph's line height and strut, URI-encoded JSON.
 */
export declare function encodePendingBaseline(input: BaselineShiftInput): string;
/** The input {@link encodePendingBaseline} recorded, or `undefined` when the value is not one. */
export declare function decodePendingBaseline(value: string): BaselineShiftInput | undefined;
//# sourceMappingURL=paragraph-baseline.d.ts.map