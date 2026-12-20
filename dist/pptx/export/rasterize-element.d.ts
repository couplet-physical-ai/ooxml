import type { RasterStrategy, RasterStrategyOptions } from './rasterize-element-strategy.js';
/** Options controlling one element's raster export. */
export interface RasterizeElementOptions {
    /** Export scale multiplier on top of the element's natural (1x) size. Default 1. */
    scale?: number;
    /** Solid background painted behind transparent content. */
    backgroundColor?: string;
    /** Override the probed canvas-dimension cap (mainly a test seam). */
    maxCanvasDim?: number;
    /**
     * Override the canvas area cap (width x height). Defaults to `maxCanvasAreaFor(maxCanvasDim)`,
     * which applies iOS WebKit's 4096 x 4096 area limit there.
     */
    maxCanvasArea?: number;
    /** `'html2canvas'` skips straight to the documented legacy fallback. Default `'auto'`. */
    mode?: RasterStrategyOptions['mode'];
    /** Re-windows the existing vector-SVG export pipeline; see `rasterize-element-strategy.ts`. */
    vectorSvgFallback?: RasterStrategyOptions['vectorSvgFallback'];
    /** The per-binding `html2canvas-pro` driver, last resort. */
    html2canvasFallback: RasterStrategyOptions['html2canvasFallback'];
    /** Called whenever a strategy is attempted and fails, for diagnostics/telemetry. */
    onStrategyFailed?: RasterStrategyOptions['onStrategyFailed'];
    /** Called after each tile finishes, for progress UI on large tiled exports. */
    onTileProgress?: (done: number, total: number) => void;
    /**
     * Draw the element without its own transform, at its layout size: for a zoomed slide stage
     * (see `measureExportRoot`). The html2canvas fallback must drop it as well.
     */
    untransformedRoot?: boolean;
}
/** The common case: a normal canvas any `toBlob`/`toDataURL` caller can use directly. */
export interface RasterizeElementCanvasResult {
    kind: 'canvas';
    canvas: HTMLCanvasElement;
    strategy: RasterStrategy;
    width: number;
    height: number;
}
/** The tiled case: pre-encoded PNG bytes, since no single canvas held the full image. */
export interface RasterizeElementPngBytesResult {
    kind: 'png-bytes';
    bytes: Uint8Array;
    width: number;
    height: number;
    /** Strategy used per tile, in row-major order, for diagnostics/tests. */
    strategies: RasterStrategy[];
}
export type RasterizeElementResult = RasterizeElementCanvasResult | RasterizeElementPngBytesResult;
/**
 * Rasterise `element` (an attached, `naturalWidth` x `naturalHeight` CSS-pixel
 * stage) at `options.scale`, tiling transparently if the requested
 * resolution exceeds the browser's canvas cap.
 */
export declare function rasterizeElement(element: HTMLElement, naturalWidth: number, naturalHeight: number, doc: Document, options: RasterizeElementOptions): Promise<RasterizeElementResult>;
//# sourceMappingURL=rasterize-element.d.ts.map