import type { RasterizeElementCanvasResult, RasterizeElementOptions } from './rasterize-element.js';
/** Same result as the common (non-tiled) `rasterizeElement()` case, plus whether the scale had to be reduced. */
export interface RasterizeElementClampedResult extends RasterizeElementCanvasResult {
    /** `true` when `options.scale` was reduced to fit the canvas cap. */
    clamped: boolean;
    /** The scale actually used (equals `options.scale` unless `clamped`). */
    effectiveScale: number;
}
/**
 * The largest scale <= `requestedScale` at which a `naturalWidth` x `naturalHeight` raster fits one
 * canvas: no edge over `maxDim` and no more than `maxArea` pixels (iOS caps the area at 4096 x 4096
 * even where a 16384-pixel edge works). Both axes shrink by the same factor, so the aspect ratio holds.
 */
export declare function clampScaleToCanvas(naturalWidth: number, naturalHeight: number, requestedScale: number, maxDim: number, maxArea?: number): number;
/**
 * Rasterise `element`, reducing `options.scale` (preserving aspect ratio) so
 * the full raster never exceeds the browser's canvas-dimension or area cap,
 * and therefore never tiles.
 */
export declare function rasterizeElementClampedToCanvas(element: HTMLElement, naturalWidth: number, naturalHeight: number, doc: Document, options: RasterizeElementOptions): Promise<RasterizeElementClampedResult>;
//# sourceMappingURL=rasterize-element-clamped.d.ts.map