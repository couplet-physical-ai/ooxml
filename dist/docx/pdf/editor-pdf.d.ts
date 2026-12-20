import type { EditorCore } from '../editor-core.js';
import type { DocxPdfOptions, DocxPdfResult } from 'ooxml-core/docx/pdf-export';
/**
 * What a host may set; the editor supplies the pictures and the text measurer. Besides the page
 * range of `exportDocxPdf`, `pages` takes Word's other two ranges: `current` (the page Print
 * Layout shows, as its status bar counts it; only in Print Layout) and `selection` (only the
 * selected body content, laid out on its own pages).
 */
export type EditorPdfOptions = Omit<DocxPdfOptions, 'media' | 'measurer' | 'pages'> & {
    pages?: DocxPdfOptions['pages'] | 'current' | 'selection';
};
export declare function editorPdf(core: EditorCore, options?: EditorPdfOptions): Promise<DocxPdfResult>;
