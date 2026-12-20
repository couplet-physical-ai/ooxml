import type { RasterizeElementCanvasResult, RasterizeElementOptions } from './rasterize-element.js';
/** Same shape as the common (non-tiled) `rasterizeElement()` case, plus whether stitching was needed. */
export interface RasterizeElementTiledCanvasResult extends RasterizeElementCanvasResult {
    /** `true` when the full raster needed more than one tile (stitched via `putImageData`, not a resolution cut). */
    tiled: boolean;
}
/**
 * Rasterise `element` (an attached, `naturalWidth` x `naturalHeight` CSS-pixel
 * stage) at `options.scale` into a single full-resolution canvas, tiling and
 * stitching transparently when the requested resolution exceeds the
 * browser's canvas cap - never reducing the scale the way
 * `rasterizeElementClampedToCanvas` does.
 */
export declare function rasterizeElementTiledToCanvas(element: HTMLElement, naturalWidth: number, naturalHeight: number, doc: Document, options: RasterizeElementOptions): Promise<RasterizeElementTiledCanvasResult>;
//# sourceMappingURL=rasterize-element-tiled-canvas.d.ts.map