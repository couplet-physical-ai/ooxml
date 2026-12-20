/**
 * Strategy selection for rasterising one export window (the whole slide for
 * a non-tiled export, or one tile's rectangle for a tiled export). Tries, in
 * order: the SVG `foreignObject` path (preserves `backdrop-filter`, custom
 * properties, 3D transforms because the browser's own engine paints it),
 * then the existing vector-SVG export pipeline rasterised the same way
 * (covers the case a resource could not be embedded as `data:`, so
 * `foreignObject` would taint the canvas), then `html2canvas-pro` as the
 * documented last resort. Every binding's `renderToCanvas` wrapper calls
 * this once per window; only the `html2canvasFallback` driver (the
 * `html2canvas-pro` import itself) stays per-binding.
 */
import type { ForeignObjectSvgBody } from '../render/foreign-object-svg-document.js';
/** Which path actually produced the tile, for telemetry/tests. */
export type RasterStrategy = 'foreignObject' | 'vectorSvg' | 'html2canvas';
/** A window into the element's natural (unscaled) coordinate space. */
export interface RasterSourceRect {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** The device-pixel size to rasterise `RasterSourceRect` at. */
export interface RasterOutputSize {
    width: number;
    height: number;
}
/** Escape-hatch + fallback wiring, shared by every window/tile of one export. */
export interface RasterStrategyOptions {
    /**
     * `'html2canvas'` skips straight to the documented legacy fallback (for
     * callers/tests that need html2canvas-pro's exact historical output).
     * Default `'auto'` tries `foreignObject` first.
     */
    mode?: 'auto' | 'html2canvas';
    /**
     * Re-windows the existing vector-SVG export pipeline's output
     * (`ooxml-core/pptx`'s `SvgExporter`, already produced by the caller at
     * the element's natural size) to `sourceRect`/`outputSize`. Omit to skip
     * straight to `html2canvasFallback` when `foreignObject` fails.
     */
    vectorSvgFallback?: (sourceRect: RasterSourceRect, outputSize: RasterOutputSize) => Promise<HTMLCanvasElement>;
    /** The per-binding `html2canvas-pro` driver, last resort. */
    html2canvasFallback: (sourceRect: RasterSourceRect, outputSize: RasterOutputSize) => Promise<HTMLCanvasElement>;
    /** Called whenever a strategy is attempted and fails, for diagnostics/telemetry. */
    onStrategyFailed?: (strategy: RasterStrategy, error: unknown) => void;
}
/** One rasterised window plus which strategy produced it. */
export interface RasterStrategyResult {
    canvas: HTMLCanvasElement;
    strategy: RasterStrategy;
}
/**
 * Rasterise one window using `body` (already built once per element by the
 * caller; see `rasterize-element.ts`) windowed to `sourceRect`, falling back
 * through vector-SVG and html2canvas in order.
 */
export declare function rasterizeWindow(body: ForeignObjectSvgBody | undefined, sourceRect: RasterSourceRect, outputSize: RasterOutputSize, backgroundColor: string | undefined, options: RasterStrategyOptions): Promise<RasterStrategyResult>;
//# sourceMappingURL=rasterize-element-strategy.d.ts.map