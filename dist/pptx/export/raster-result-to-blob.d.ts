import type { RasterizeElementResult } from './rasterize-element.js';
/**
 * Convert a {@link RasterizeElementResult} to a PNG `Blob`. The result is consumed: its canvas is
 * released once encoded, since iOS refuses new canvases once their total memory is spent.
 */
export declare function rasterResultToPngBlob(result: RasterizeElementResult): Promise<Blob>;
/** Convert a {@link RasterizeElementResult} to a PNG `data:` URL (for callers that need a string, not a `Blob`). */
export declare function rasterResultToPngDataUrl(result: RasterizeElementResult): Promise<string>;
//# sourceMappingURL=raster-result-to-blob.d.ts.map