/**
 * The choices of File > Export > Create a PDF's Options step (Word's "Publish as PDF" Options
 * dialog) and the export options they stand for. DOM-free, so the mapping is tested on its own.
 */
import type { EditorPdfOptions } from './editor-pdf.js';
import type { DocxPdfMarkupBalloons } from 'ooxml-core/docx/pdf-export';
export type PdfRangeChoice = 'all' | 'current' | 'selection' | 'pages';
export interface PdfOptionsChoice {
    range: PdfRangeChoice;
    /** The Page(s) From and To fields, as typed. */
    from: string;
    to: string;
    /** Publish what: Document showing markup (else Document). */
    markup: boolean;
    /** Word's Review > Show Markup > Balloons, for the markup shown. */
    balloons: DocxPdfMarkupBalloons;
    /** Create bookmarks using: off writes no outline. */
    createBookmarks: boolean;
    bookmarkSource: 'headings' | 'wordBookmarks';
    documentProperties: boolean;
    taggedPdf: boolean;
    pdfA: boolean;
}
/** What the editor knows when the step opens. */
export interface PdfOptionsContext {
    /** Print Layout's current page and page count; undefined in Draft view. */
    pages?: {
        current: number;
        total: number;
    } | undefined;
    /** Whether body text is selected. */
    hasSelection: boolean;
}
/** The choices that give exactly what `exportPdf()` writes without options. */
export declare function defaultPdfChoice(): PdfOptionsChoice;
/**
 * The export options the choices stand for, or the field to correct: `from` when it is not a page
 * of the document, `to` when it is before `from`. A range the context cannot offer (the current
 * page in Draft view, an empty selection) falls back to the whole document.
 */
export declare function pdfOptionsFromChoice(choice: PdfOptionsChoice, context: PdfOptionsContext): EditorPdfOptions | {
    invalid: 'from' | 'to';
};
