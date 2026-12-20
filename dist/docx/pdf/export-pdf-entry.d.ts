import type { DocumentModel } from 'ooxml-core/docx';
import type { DocxPdfOptions, DocxPdfResult } from 'ooxml-core/docx/pdf-export';
/**
 * Saves a Word document as a PDF with real text and vector graphics, on the pages Print Layout
 * shows. The writer is `ooxml-core/docx/pdf-export` (DOM-free, also usable in Node without the
 * editor); this wrapper loads it on first use, so importing the editor does not download it, and
 * measures with the canvas Print Layout uses when the page has a DOM and no measurer is given.
 */
export declare function exportDocxPdf(model: DocumentModel, options?: DocxPdfOptions): Promise<DocxPdfResult>;
