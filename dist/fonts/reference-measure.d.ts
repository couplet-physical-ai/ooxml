/**
 * Text widths at a font's exact size, for the products that break lines themselves (Word's
 * pages, Visio's shapes). Browsers do not measure a font at the size they are asked for: Chromium
 * rounds `14.666666666666666px` (11 pt) down to 14.66 px, 0.045% narrow, enough to keep one more
 * word on a line than Word (#445), and Firefox caps every font at 2000 px. So text is measured
 * once at {@link REFERENCE_FONT_PX}, divided by the size the browser actually drew it at, and
 * scaled: advances are linear in the size, and at this size no rounding shows.
 *
 * It also measures without ligatures, which Word applies only when a run asks for them (#444).
 * A canvas has no ligature selector: `textRendering = 'optimizeSpeed'` turns off the standard,
 * contextual, discretionary and historical ligatures (what `font-variant-ligatures: none` does)
 * in Chromium and WebKit, and Firefox ignores it, so a probe per face checks the canvas against a
 * span before trusting it, and a span measures where it does not hold.
 *
 * @module fonts/reference-measure
 */
/** The size text is measured at: 2048 px is exact for 2048-unit TrueType fonts (#383). */
export declare const REFERENCE_FONT_PX = 2048;
/** The part of a 2D canvas context measuring needs; a worker's OffscreenCanvas has it too. */
export interface ReferenceMeasureContext {
    font: string;
    fontKerning?: string;
    textRendering?: string;
    measureText(text: string): {
        width: number;
    };
}
export interface ReferenceMeasureOptions {
    /** `font-kerning`; the browser's default (`auto`) when omitted. */
    kerning?: 'auto' | 'normal' | 'none';
    /** A `font-variant-ligatures` value; the browser's default ligatures apply when omitted. */
    ligatures?: string;
}
export interface ReferenceTextMeasurer {
    /** The size (px) the browser draws a {@link REFERENCE_FONT_PX} font at: 2000 in Firefox. */
    readonly referencePx: number;
    /**
     * The width of `text` per px of font size (multiply by the size). `fontAt` gives the CSS font
     * shorthand at a size in px.
     */
    widthPerPx(text: string, fontAt: (sizePx: number) => string, options?: ReferenceMeasureOptions): number;
    /**
     * The width of `text` in the CSS font `font` as the browser lays it out at that size, for
     * DOM text the browser draws itself (on Linux Chromium hints small sizes to whole pixels).
     */
    widthAt(text: string, font: string, options?: ReferenceMeasureOptions): number;
}
/**
 * A measurer over `context`. `doc` supplies the span that measures what a canvas cannot (chosen
 * ligatures and every ligature-free width where `optimizeSpeed` does not hold);
 * without it the canvas measures everything.
 */
export declare function createReferenceTextMeasurer(context: ReferenceMeasureContext, doc?: Document): ReferenceTextMeasurer;
