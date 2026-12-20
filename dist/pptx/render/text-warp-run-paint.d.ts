import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
/** The paint of one warped run, as SVG presentation values every binding maps onto its template. */
export interface WarpRunPaint {
    /** SVG `fill`: an SVG `<text>` is painted by `fill`, never by CSS `color`. */
    fill: string;
    fontFamily: string;
    fontSizePx: number;
    /** `bold`, a numeric weight, or undefined for 400. */
    fontWeight: string | undefined;
    fontStyle: 'italic' | undefined;
    textDecoration: string | undefined;
}
/**
 * Resolve a segment's SVG paint, falling back to the element's text style.
 * `fallbackColor` and `defaultFontSizePx` apply only when neither the run nor
 * the element declares one.
 */
export declare function resolveWarpRunPaint(segment: TextSegment | undefined, elementStyle: TextStyle | undefined, fallbackColor?: string, defaultFontSizePx?: number): WarpRunPaint;
//# sourceMappingURL=text-warp-run-paint.d.ts.map