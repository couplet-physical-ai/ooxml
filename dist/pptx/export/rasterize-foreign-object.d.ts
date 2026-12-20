/**
 * Draw one already-assembled `foreignObject` SVG string (see
 * `render/foreign-object-svg-document.ts`) onto a canvas via an `Image`
 * element. This is the actual "browser rasterises the foreignObject" step:
 * loading the self-contained SVG as an image and drawing it lets the
 * browser's real layout/paint engine produce the pixels, which is what
 * preserves `backdrop-filter`, CSS custom properties and 3D transforms that
 * html2canvas's own renderer cannot.
 *
 * Every image reference inside the SVG must already be a `data:` URI
 * ({@link embedImagesOnClone} in the document builder) for this to succeed:
 * an SVG image that itself references a live cross-origin URL taints the
 * canvas, so this module verifies the draw actually produced readable pixels
 * (a 1x1 `getImageData` probe) and throws a typed error the caller can catch
 * to fall back, rather than silently shipping a blank/erroring export.
 *
 * The SVG is handed to the `Image` as a `data:` URL, never a `blob:` object
 * URL: measured in Chromium (`e2e/export-raster-fidelity.spec.ts`'s
 * diagnosis, 2026-09), the very same `foreignObject` markup with zero
 * external references draws CLEAN from a `data:` URL but TAINTS the canvas
 * when loaded through `URL.createObjectURL`, which silently pushed every
 * export onto the html2canvas fallback. This is the same reason
 * `html-to-image`/`dom-to-image` use `data:` URLs.
 */
/** Thrown when the canvas could not be read back after drawing (taint, or a load failure). */
export declare class ForeignObjectRasterError extends Error {
    readonly cause?: unknown;
    constructor(message: string, cause?: unknown);
}
/** Engine hooks for {@link rasterizeForeignObjectSvg}, injectable for tests. */
export interface ForeignObjectRasterOptions {
    /**
     * Draw, wait a frame and draw again. WebKit decodes the `data:` images and fonts inside an SVG
     * image lazily, so its first `drawImage` can miss pictures and fall back fonts; the second draw
     * paints them. Defaults to whether the page runs on WebKit.
     */
    redrawAfterFrame?: boolean;
    /** The frame wait used between the two WebKit draws. */
    nextFrame?: () => Promise<void>;
}
/** The `data:` URL prefix every foreignObject raster image is loaded from. */
export declare const FOREIGN_OBJECT_SVG_DATA_URL_PREFIX = "data:image/svg+xml;charset=utf-8,";
/** Encode one wrapped SVG string as the `data:` URL an `Image` can load. */
export declare function foreignObjectSvgToDataUrl(svg: string): string;
/**
 * Rasterise one wrapped SVG string (a single export tile, or the whole
 * slide for the non-tiled case) onto a new canvas sized `outputWidth` x
 * `outputHeight` (the SVG's own `width`/`height` attributes, set by
 * `wrapForeignObjectSvg`, should already match).
 *
 * @throws {ForeignObjectRasterError} if the image fails to load, no 2D
 *   context is available, or the resulting canvas cannot be read back
 *   (tainted by an un-embeddable cross-origin resource).
 */
export declare function rasterizeForeignObjectSvg(svg: string, outputWidth: number, outputHeight: number, backgroundColor?: string, options?: ForeignObjectRasterOptions): Promise<HTMLCanvasElement>;
//# sourceMappingURL=rasterize-foreign-object.d.ts.map