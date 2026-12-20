/**
 * Glyph outlines traced from the browser's own rendering, for WordArt
 * envelope glyphs whose font FILE is not obtainable (a system font with no
 * embedded copy and no catalogue webfont). The glyph is drawn large on an
 * offscreen canvas in exactly the CSS font an SVG `<text>` would use, and its
 * coverage raster is contoured at 50% (marching squares with sub-pixel
 * interpolation), so the result is the outline of the glyph the reader's
 * browser actually renders - the same glyph the `<text>` fallback would show
 * - and can be warped point by point like a parsed font outline.
 *
 * At {@link TRACE_SIZE_PX} the traced edge sits within a small fraction of a
 * raster pixel of the true outline (under 0.1% of the em), far below what is
 * visible after scaling back to slide size.
 */
import type { EnvelopeFontSpec } from './text-warp-envelope-types.js';
import type { GlyphOutlineCommand } from './text-warp-glyph-outline.js';
/** The font size glyphs are rasterised at for tracing. */
export declare const TRACE_SIZE_PX = 512;
/**
 * The traced outline of `char` in `font`, positioned at `(x, y)` (baseline
 * origin) and scaled to the font's size. Returns `undefined` when tracing is
 * unavailable (no DOM canvas), `[]` for a glyph with no ink.
 */
export declare function traceGlyphOutlineCommands(char: string, font: EnvelopeFontSpec, x: number, y: number): GlyphOutlineCommand[] | undefined;
/** Test hook: forget traced glyphs and the tracing canvas. */
export declare function resetGlyphTraceCache(): void;
//# sourceMappingURL=text-warp-glyph-trace.d.ts.map