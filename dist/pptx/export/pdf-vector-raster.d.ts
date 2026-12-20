import type { PdfImageResource } from 'ooxml-core/pdf/write';
import type { ExternalFontFaceCssResult } from '../render/foreign-object-font-embed.js';
import type { RasterSourceRect, RasterStrategyOptions } from './rasterize-element-strategy.js';
/**
 * `subtree` draws the element and its descendants; `self` its own box without its children;
 * `shadow` only the shadow of its own text (glyphs and box made transparent).
 */
export type IsolatedRasterMode = 'subtree' | 'self' | 'shadow';
export interface IsolatedRasterOptions {
    /** Device pixels per CSS px. */
    scale: number;
    html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
    /** The document's external font CSS, when collected once for a whole export. */
    externalFonts?: () => Promise<ExternalFontFaceCssResult>;
}
/**
 * Isolate `target` on the live stage the way a capture of it in `mode` sees it (everything else
 * hidden; for `self` and `shadow` its children too; for `shadow` its glyphs and box transparent).
 * Returns the function that puts the stage back exactly as it was.
 */
export declare function isolateLive(stage: HTMLElement, target: Element, mode: IsolatedRasterMode): () => void;
/** One piece of an isolated capture, placed in `rect`'s stage px relative to its origin. */
export interface IsolatedRasterTile {
    image: PdfImageResource;
    x: number;
    y: number;
    width: number;
    height: number;
}
/**
 * Capture `target` within `rect` (stage px, as painted). `undefined` when no strategy could
 * produce readable pixels.
 */
export declare function rasterizeIsolated(stage: HTMLElement, target: Element, mode: IsolatedRasterMode, rect: RasterSourceRect, naturalWidth: number, naturalHeight: number, options: IsolatedRasterOptions): Promise<PdfImageResource | undefined>;
/**
 * {@link rasterizeIsolated}, split into several pictures when the capture is larger than the
 * browser's canvas cap (`maxCanvasDim`, probed once per session by default), the way the PNG and
 * picture exports tile: a PDF page places each tile where it belongs, so a high-resolution
 * picture of a slide is never clamped or lost to a canvas the browser refuses to allocate.
 * `undefined` when any tile could not be captured.
 */
export declare function rasterizeIsolatedTiles(stage: HTMLElement, target: Element, mode: IsolatedRasterMode, rect: RasterSourceRect, naturalWidth: number, naturalHeight: number, options: IsolatedRasterOptions & {
    maxCanvasDim?: number;
}): Promise<IsolatedRasterTile[] | undefined>;
//# sourceMappingURL=pdf-vector-raster.d.ts.map