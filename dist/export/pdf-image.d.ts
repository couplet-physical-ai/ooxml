/**
 * Browser pictures (data URLs, canvases, decoded images) as PDF image XObjects: 8-bit RGB
 * samples with an optional alpha plane, both Flate-compressed when the browser has
 * `CompressionStream`. Nothing is fetched: only `data:` and `blob:` sources are decoded.
 */
import type { PdfImageResource } from 'ooxml-core/pdf/write';
/** The longest side a decoded picture keeps (larger pictures are downscaled). */
export declare const PDF_MAX_IMAGE_SIDE = 2048;
/** RGBA pixels as an image resource; the alpha plane is kept only when a pixel is translucent. */
export declare function rgbaToPdfImage(rgba: Uint8ClampedArray, width: number, height: number, view: Window): Promise<PdfImageResource>;
/**
 * Draw `source` (an image, canvas or video frame) onto a canvas of at most `maxSide` pixels a
 * side and read it back. `undefined` when the pixels cannot be read (a tainted canvas).
 */
export declare function drawableToPdfImage(doc: Document, source: CanvasImageSource, naturalWidth: number, naturalHeight: number, maxSide?: number): Promise<PdfImageResource | undefined>;
/** Decode a `data:` or `blob:` picture to RGB (and alpha) samples, downscaled to a bounded size. */
export declare function decodePdfImage(doc: Document, href: string, maxSide?: number): Promise<PdfImageResource | undefined>;
