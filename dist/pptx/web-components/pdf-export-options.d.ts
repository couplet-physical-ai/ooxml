/**
 * The options step of File > Export > PDF as every binding runs it: mount
 * `pptx-ui-pdf-export-dialog` in the viewer (so it inherits the viewer theme), wait for Export or
 * Cancel, remove it, and resolve to the slide selection to export (`null` when cancelled). The
 * binding's own UI commands call this; its programmatic `exportPdf()` never does.
 */
import type { PdfSlideSelection } from '../export/pdf-vector-select.js';
import { type ShowOrderCustomShow, type ShowOrderSlide } from '../render/presentation-show-order.js';
import type { PptxCoreProperties, PptxNotesMaster } from 'ooxml-core/pptx';
import type { PdfExportDialogTranslate } from './pdf-export-dialog.js';
export interface PdfExportOptionsInput {
    /** Options > Advanced > Save as PDF. */
    settings: {
        mode: 'vector' | 'pictures';
        includeHiddenSlides: boolean;
    };
    /** The deck's slides, with relationship IDs when custom shows are available. */
    slides: readonly ShowOrderSlide[];
    customShows?: readonly (ShowOrderCustomShow & {
        id: string;
        name: string;
    })[] | undefined;
    selectedIndexes?: Iterable<number> | undefined;
    notesMaster?: PptxNotesMaster | undefined;
    coreProperties?: PptxCoreProperties | undefined;
    notesCanvasSize?: {
        width: number;
        height: number;
    } | undefined;
    /** 0-based index of the current slide. */
    currentSlide: number;
    translate?: PdfExportDialogTranslate | undefined;
}
/** Ask for the PDF range in `container`; see the module comment. */
export declare function choosePdfExportSelection(container: HTMLElement | null | undefined, input: PdfExportOptionsInput): Promise<PdfSlideSelection | null>;
//# sourceMappingURL=pdf-export-options.d.ts.map