import type { VisioDocument } from 'ooxml-core/visio';
import type { PdfExportOptions, PdfExportResult } from './viewer-pdf.js';
/** What the Export page asks of the PDF: Visio's Publish options "Page range". */
export type PdfRangeChoice = {
    scope: 'all';
} | {
    scope: 'current';
} | {
    scope: 'range';
    from: number;
    to: number;
};
type PdfRangeField = 'from' | 'to';
type PdfChoiceResult = {
    choice: PdfRangeChoice;
} | {
    invalid: PdfRangeField;
};
/** The result summary the Export page shows after a PDF is made. */
export type PdfReportSummary = Pick<PdfExportResult, 'pages' | 'embeddedFonts' | 'refusedFonts'>;
/** The "Publish options" panel: a page range, and the report of the last export. */
export declare function pdfOptionsPanel(doc: Document): HTMLElement;
/** Report an invalid range without replacing the values the user entered. */
export declare function showPdfRangeError(root: ParentNode, field?: PdfRangeField): void;
/** Read the exact foreground page range the user requested, or identify the first bad field. */
export declare function readPdfChoice(root: ParentNode, pageCount: number): PdfChoiceResult;
/** Update the range limit without replacing incomplete edits. */
export declare function syncPdfPanel(root: ParentNode, model: VisioDocument | null | undefined): void;
/** The PDF export options for a choice (the current page is `pageIndex`). */
export declare function pdfOptionsFor(choice: PdfRangeChoice, pageIndex: number): PdfExportOptions;
/** Lines of the per-page report: how each page was drawn and what it lost. */
export declare function pdfReportLines(summary: PdfReportSummary): string[];
/** Show the report of the last PDF export on the panel (or hide it with `undefined`). */
export declare function showPdfReport(root: ParentNode, summary: PdfReportSummary | undefined): void;
export {};
