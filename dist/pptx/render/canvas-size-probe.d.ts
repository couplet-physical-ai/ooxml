/**
 * Detects the host browser's actual maximum canvas dimension so large raster
 * exports can be tiled (see `export-tile-plan`) instead of silently
 * producing a blank or truncated image.
 *
 * Browsers do not expose their canvas size cap directly, and exceeding it is
 * not guaranteed to throw: some implementations clamp the canvas to a
 * smaller backing size and quietly return blank pixels for anything drawn
 * past it. The only reliable way to find the real cap is to draw a marker
 * pixel near a candidate edge and read it back.
 *
 * Re-exported (cached) from `../export/canvas-size-probe.ts` for callers in
 * that directory; this is the implementation.
 */
/** A minimal canvas-like surface, duck-typed so tests can inject a fake. */
export interface ProbeCanvas {
    width: number;
    height: number;
    getContext(id: '2d'): ProbeCanvasContext | null;
}
/** The subset of `CanvasRenderingContext2D` the probe needs. */
export interface ProbeCanvasContext {
    fillStyle: string | CanvasGradient | CanvasPattern;
    fillRect(x: number, y: number, w: number, h: number): void;
    getImageData(x: number, y: number, w: number, h: number): {
        data: ArrayLike<number>;
    };
}
/** Injectable canvas factory, defaults to `document.createElement('canvas')`. */
export type CanvasFactory = (width: number, height: number) => ProbeCanvas;
/**
 * Candidate maximum dimensions to probe, largest first, drawn from documented
 * real-world caps: Chromium (~65,535 in theory but practically tested up to
 * 16,384 reliably), older WebKit (~4,096-8,192), Firefox (~11,180, the
 * largest square whose area fits a 32-bit index).
 */
export declare const CANVAS_DIMENSION_CANDIDATES: readonly number[];
/**
 * Probe candidate dimensions (largest first) and return the largest one the
 * browser actually honours. Falls back to the smallest candidate if every
 * probe fails outright (e.g. no 2D context available at all, such as in a
 * DOM-less test environment), so callers always get a usable, conservative
 * number rather than `undefined`.
 *
 * @param factory - Canvas constructor, injectable for testing. Defaults to
 *                   `document.createElement('canvas')`.
 */
export declare function probeMaxCanvasDimension(factory?: CanvasFactory): number;
/**
 * Cached wrapper around {@link probeMaxCanvasDimension}: the cap is a
 * property of the browser/GPU, not of any particular export, so probing once
 * per session (a handful of tiny canvas allocations) is enough. Exported
 * separately so tests can reset the cache between runs.
 */
export declare function getMaxCanvasDimension(factory?: CanvasFactory): number;
/** Test-only: clear the memoised probe result. */
export declare function _resetCanvasDimensionCache(): void;
//# sourceMappingURL=canvas-size-probe.d.ts.map