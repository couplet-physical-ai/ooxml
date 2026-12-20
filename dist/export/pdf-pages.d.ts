/**
 * A minimal PDF 1.4 writer for raster pages: each page has its own size in points and shows
 * JPEG images at top-down placements. DOM-free; callers rasterize and own the Blob. This is the
 * same object layout as PowerPoint's slide PDF export (`pptx/export/pdf-slides.ts`), with byte
 * offsets counted in bytes (strings are written as Latin-1) and a page size per page.
 */
/** JPEG bytes and pixel size of one image. */
export interface PdfJpegImage {
    bytes: Uint8Array;
    width: number;
    height: number;
}
export interface PdfImagePage {
    /** Page size in points (1/72 in). */
    width: number;
    height: number;
    /** Images with top-down placements in points; drawn in order. */
    images: readonly {
        image: PdfJpegImage;
        placement: {
            x: number;
            y: number;
            width: number;
            height: number;
        };
    }[];
}
/** Assemble the PDF bytes. Pages and images are validated for finite, positive sizes. */
export declare function buildImagePagesPdf(pages: readonly PdfImagePage[]): Uint8Array<ArrayBuffer>;
