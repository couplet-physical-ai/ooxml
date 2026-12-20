/**
 * Pure slides-only PDF byte assembly, shared by every binding's PDF export.
 *
 * Given pre-converted JPEG image data (one per slide), build a minimal valid
 * PDF 1.4 byte stream with one slide image per landscape A4 page. No DOM
 * dependency: the binding owns canvas->JPEG conversion and the final
 * `Blob`/object-URL.
 */
import type { PdfImageData } from './pdf-notes-layout.js';
/**
 * Landscape A4 page size, in points, that every page `buildSlidesPdfBytes`/
 * `buildTiledSlidesPdfBytes` writes uses. Exported so a caller computing tile
 * placements (`placeTileOnPage` in `pdf-tile-placement.ts`) passes the exact
 * same page size the PDF bytes are actually built with, rather than
 * re-deriving a slightly different rounding (`pdf-page-size.ts`'s
 * `A4_PT_W`/`A4_PT_H` are unrelated: that module sizes a *fitted, orientation-
 * aware* page for the vue/svelte/vanilla/angular jsPDF path, which this
 * fixed-landscape hand-rolled encoder does not use).
 */
export declare const PDF_SLIDES_PAGE_WIDTH_PT = 842;
export declare const PDF_SLIDES_PAGE_HEIGHT_PT = 595;
/**
 * Build a PDF byte stream from pre-converted JPEG image data.
 *
 * Each image becomes a full page in landscape A4 (842 x 595 pt).
 *
 * @param images - Array of pre-converted JPEG image data.
 * @returns The assembled PDF as a single `Uint8Array`.
 */
export declare function buildSlidesPdfBytes(images: PdfImageData[]): Uint8Array<ArrayBuffer>;
/** One tile image and where it lands on its PDF page (see `pdf-tile-placement.ts`). */
export interface PdfTiledPageImage {
    image: PdfImageData;
    /** Top-down PDF-page-point placement (y grows downward from the page's top edge). */
    placement: {
        x: number;
        y: number;
        width: number;
        height: number;
    };
}
/**
 * Build a PDF byte stream where each page may be composed of several tile
 * images (`placeTileOnPage` in `pdf-tile-placement.ts` computes each tile's
 * placement) instead of exactly one full-page image. This is what lets a PDF
 * export escape the browser canvas cap: every tile is individually small
 * (each came from a capped-size canvas), but a PDF page has no canvas-size
 * limit of its own to bump into.
 *
 * A single-tile page (the overwhelming majority - most exports never need
 * tiling) degrades to exactly the same page {@link buildSlidesPdfBytes}
 * would produce.
 *
 * @param pages - One entry per page; each entry is that page's tile images
 *   and their placements, in any order (the content stream draws them in
 *   list order, which does not matter since tiles never overlap).
 */
export declare function buildTiledSlidesPdfBytes(pages: PdfTiledPageImage[][]): Uint8Array<ArrayBuffer>;
/** Merge a list of string/binary segments into a single `Uint8Array`. */
export declare function mergeSegments(segments: (string | Uint8Array)[]): Uint8Array<ArrayBuffer>;
//# sourceMappingURL=pdf-slides.d.ts.map