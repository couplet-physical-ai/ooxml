/**
 * The Range step of File > Export > PDF, like PowerPoint's Save as PDF options: All slides,
 * the Current slide, or Slides from-to, plus "Include hidden slides". Pure: the dialog
 * (`pptx-ui-pdf-export-dialog`) edits a {@link PdfExportChoice}; the binding turns the confirmed
 * choice into the slide selection the vector export reads.
 */
import { type PdfSlideSelection } from '../export/pdf-vector-select.js';
export type PdfExportRange = 'all' | 'current' | 'slides' | 'selection' | 'customShow';
export interface PdfExportCustomShow {
    id: string;
    name: string;
    slideIndexes: readonly number[];
}
export interface PdfExportSources {
    selected: readonly number[];
}
/** What the PDF options dialog asks. Slide numbers are 1-based. */
export interface PdfExportChoice {
    range: PdfExportRange;
    customShowId?: string;
    from: number;
    to: number;
    includeHiddenSlides: boolean;
    indexes?: readonly number[];
    publication?: PdfSlideSelection['publication'];
    optimizeFor?: PdfSlideSelection['optimizeFor'];
}
/** Why a choice cannot be exported (a dictionary key suffix under `pptx.pdfExport.dialog.`). */
export type PdfExportChoiceError = 'rangeInvalid' | 'rangeEmpty' | 'tooMany' | 'customShowEmpty';
/** The choice the dialog opens with: every slide, hidden ones as Options > Advanced says. */
export declare function initialPdfExportChoice(slideCount: number, includeHiddenSlides: boolean): PdfExportChoice;
/**
 * The selection a confirmed choice exports. The current slide is exported even when it is
 * hidden: choosing it is explicit.
 */
export declare function resolvePdfExportSelection(choice: PdfExportChoice, currentIndex: number, customShows?: readonly PdfExportCustomShow[]): PdfSlideSelection;
/** Whether `choice` can be exported from `slides`; the error explains why not. */
export declare function validatePdfExportChoice(choice: PdfExportChoice, slides: readonly {
    hidden?: boolean;
}[], currentIndex: number, customShows?: readonly PdfExportCustomShow[]): PdfExportChoiceError | undefined;
/** Parse a slide-number field: a whole number, or `NaN`. */
export declare function parsePdfSlideNumber(value: string): number;
/** Both output modes can publish the selected slides through the shared capture stage. */
export declare function pdfExportAsksForRange(settings: {
    mode: 'vector' | 'pictures';
}): boolean;
//# sourceMappingURL=pdf-export-range.d.ts.map