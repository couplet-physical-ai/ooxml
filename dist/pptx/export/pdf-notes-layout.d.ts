/**
 * Pure notes-page PDF layout calculation, text wrapping, and content-stream
 * helpers  -  shared by every binding's PDF export path.
 *
 * These functions have no DOM dependency: they compute page geometry (in PDF
 * points), wrap plain-text speaker notes, and emit PDF content-stream fragments.
 * The binding owns canvas→JPEG conversion and the final `Blob`/object-URL.
 */
/** US Letter portrait width in PDF points (8.5 x 72). */
export declare const NOTES_PAGE_W = 612;
/** US Letter portrait height in PDF points (11 x 72). */
export declare const NOTES_PAGE_H = 792;
/** Page margin in points. */
export declare const NOTES_MARGIN = 36;
/** Fraction of the usable height allocated to the slide image area. */
export declare const NOTES_SLIDE_FRACTION: number;
/** Gap between slide image area and notes text in points. */
export declare const NOTES_GAP = 18;
/** Font size for notes text in points. */
export declare const NOTES_FONT_SIZE = 11;
/** Line height multiplier for notes text. */
export declare const NOTES_LINE_HEIGHT = 1.4;
/** Border width around the slide image in points. */
export declare const NOTES_BORDER_WIDTH = 0.5;
/** Font size for the continuation page header in points. */
export declare const NOTES_CONTINUATION_HEADER_SIZE = 9;
/** Pre-converted image data for PDF embedding. */
export interface PdfImageData {
    /** Raw JPEG bytes. */
    bytes: Uint8Array;
    /** Image pixel width. */
    w: number;
    /** Image pixel height. */
    h: number;
}
/** Computed geometry for a single notes page (all values in PDF points). */
export interface NotesPdfPageLayout {
    /** Available content width (page minus margins). */
    contentWidth: number;
    /** Available content height (page minus margins). */
    contentHeight: number;
    /** Height allocated to the slide image area. */
    slideAreaHeight: number;
    /** Height allocated to the notes text area. */
    notesAreaHeight: number;
    /** Rendered slide image width (aspect-ratio preserved). */
    imageWidth: number;
    /** Rendered slide image height (aspect-ratio preserved). */
    imageHeight: number;
    /** X position of the slide image (centered). */
    imageX: number;
    /** Y position of the slide image (PDF coords, origin at bottom-left). */
    imageY: number;
    /** Y position where notes text starts (PDF coords, origin at bottom-left). */
    notesTextY: number;
    /** Maximum number of notes text lines that fit. */
    maxNotesLines: number;
}
/**
 * Calculate the layout geometry for a single notes page.
 *
 * @param slideWidth Pixel width of the captured slide canvas.
 * @param slideHeight Pixel height of the captured slide canvas.
 */
export declare function calculateNotesPageLayout(slideWidth: number, slideHeight: number): NotesPdfPageLayout;
/**
 * Wrap a text string into lines that fit within a given width at a given font
 * size, using approximate Helvetica character widths (acceptable for plain
 * speaker notes). Blank authored paragraphs keep their vertical gap so the
 * printed notes match how the author spaced them.
 */
export declare function wrapNotesText(text: string, maxWidth: number, fontSize: number): string[];
/**
 * Calculate the maximum number of notes text lines that fit on a continuation
 * page (text-only, no slide image).
 */
export declare function calculateContinuationPageMaxLines(): number;
/**
 * Escape special PDF text characters in a string for use in Tj operators.
 */
export declare function escapePdfText(text: string): string;
/**
 * Build a content stream for notes text lines starting at the given Y position.
 */
export declare function buildNotesTextStream(lines: string[], startY: number): string;
//# sourceMappingURL=pdf-notes-layout.d.ts.map