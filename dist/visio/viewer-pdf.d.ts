import type { VisioDocument } from 'ooxml-core/visio';
import { type PdfFontFile } from 'ooxml-core/pdf/write';
/** Which pages the PDF holds. Background pages are always drawn behind the pages that use them. */
export interface PdfExportOptions {
    /** `current` exports only `pageIndex` (a foreground page); default `all`. */
    scope?: 'all' | 'current';
    pageIndex?: number;
    /** 1-based inclusive range over the foreground pages. */
    from?: number;
    to?: number;
    /**
     * TrueType fonts to embed (subset) so text outside WinAnsi, or in a typeface the standard
     * fonts do not match, stays real text. The host supplies the bytes; none are bundled.
     */
    fonts?: readonly PdfFontFile[];
}
export interface PdfPageReport {
    /** Index in the document's page list. */
    index: number;
    name: string;
    /** `vector` is real paths and text; `picture` is a raster of the page, with `fallback` saying why. */
    mode: 'vector' | 'picture';
    fallback: string[];
    /** Effects the vector page leaves out or simplifies. */
    degraded: string[];
}
export interface PdfExportResult {
    blob: Blob;
    pages: PdfPageReport[];
    /** Families of the supplied fonts that were embedded as subsets. */
    embeddedFonts: string[];
    /** Supplied fonts that were not embedded (not TrueType, or the licence forbids embedding). */
    refusedFonts: string[];
}
/** The foreground page indexes a PDF export covers. */
export declare function pdfPageIndexes(model: VisioDocument, options?: PdfExportOptions): number[];
/**
 * Pages as a PDF: vector paths, real (selectable) text and embedded pictures. Text uses the
 * 14 standard fonts (not embedded) unless the host passes `fonts`, which are subset and embedded.
 * Gradients are PDF shadings and shadows are offset copies; glow is a hard-edged halo; blur,
 * soft edges and reflections are not drawn. A page the vector path cannot represent (text no
 * supplied font covers, charts, region gradients) becomes a picture page. The report says which and why
 * (`PdfPageReport.degraded` and `fallback`).
 */
export declare function exportDocumentPdfDetailed(doc: Document, model: VisioDocument, options?: PdfExportOptions): Promise<PdfExportResult>;
/** The PDF only; see `exportDocumentPdfDetailed` for the per-page report. */
export declare function exportDocumentPdf(doc: Document, model: VisioDocument, options?: PdfExportOptions): Promise<Blob>;
