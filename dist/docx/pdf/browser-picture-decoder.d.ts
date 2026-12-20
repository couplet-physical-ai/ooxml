/**
 * Decodes the picture formats the PDF export does not read itself (GIF, BMP, TIFF, WebP) with the
 * browser's own image decoder, into RGBA. Nothing is fetched: the bytes are decoded in memory.
 * Returns `undefined` where the browser cannot decode the format (EMF, WMF) or has no canvas.
 */
import type { DecodedPicture } from 'ooxml-core/docx/pdf-export';
export declare function decodePictureInBrowser(bytes: Uint8Array, contentType: string): Promise<DecodedPicture | undefined>;
