/**
 * Pure notes-page PDF byte assembly, shared by every binding's PDF export.
 *
 * Each page contains the slide image in the upper 2/3 and speaker notes text in
 * the lower 1/3, following PowerPoint's "Notes Pages" print layout. If notes
 * overflow the primary page, continuation pages are emitted with a
 * "Slide N (continued)" header.
 *
 * No DOM dependency: the binding converts canvases to JPEG bytes up front and
 * passes the compact image data plus per-slide notes here.
 */
import type { PdfImageData } from './pdf-notes-layout.js';
/** Per-slide notes metadata paired by index with the slide image data. */
export interface NotesPageMeta {
    /** Plain-text speaker notes for this slide (may be empty/undefined). */
    notes?: string;
    /** One-based slide number for the header. */
    slideNumber: number;
}
/**
 * Build a notes-page PDF byte stream from pre-converted slide JPEG data and the
 * matching per-slide notes metadata.
 *
 * @param images - JPEG image data, one entry per slide (index-aligned to `meta`).
 * @param meta   - Notes + slide-number for each slide (index-aligned to `images`).
 * @returns The assembled PDF as a single `Uint8Array`.
 */
export declare function buildNotesPdfBytes(images: PdfImageData[], meta: NotesPageMeta[]): Uint8Array<ArrayBuffer>;
//# sourceMappingURL=pdf-notes-builder.d.ts.map