/**
 * Marching-squares iso-contouring of a coverage raster, for
 * `text-warp-glyph-trace.ts`. Pure (no DOM): takes a `w` x `h` array of
 * coverage values in `[0, 1]` (row-major, sampled at pixel centres) and
 * returns closed rings at `level`, with edge crossings linearly interpolated
 * for sub-pixel accuracy.
 *
 * Rings are oriented for the SVG `nonzero` fill rule: a ring nested inside
 * an even number of other rings (an outer contour) winds one way, one nested
 * inside an odd number (a counter, like the hole of an `o`) the other way.
 */
import type { OutlinePoint } from './text-warp-glyph-outline.js';
/**
 * Contour `values` at `level`. The outermost row/column are treated as
 * below `level`, so every ring closes.
 */
export declare function contourRaster(values: Float32Array, w: number, h: number, level: number): OutlinePoint[][];
//# sourceMappingURL=text-warp-glyph-trace-contour.d.ts.map