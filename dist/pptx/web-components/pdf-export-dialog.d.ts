import type { PdfExportChoice, PdfExportCustomShow, PdfExportSources } from '../render/pdf-export-range.js';
import type { PdfSlideSelection } from '../export/pdf-vector-select.js';
/** Translates a dictionary key with `{{name}}` params; an untranslated key comes back unchanged. */
export type PdfExportDialogTranslate = (key: string, params?: Record<string, string | number>) => string;
/** What Export hands the host: pass `selection` to the vector PDF export. */
export interface PdfExportDialogDetail {
    choice: PdfExportChoice;
    selection: PdfSlideSelection;
}
export type PdfExportDialogConfirmEvent = CustomEvent<PdfExportDialogDetail>;
export interface PptxUiPdfExportDialogElement extends HTMLElement {
    open: boolean;
    sources: PdfExportSources;
    /** The deck's slides (only `hidden` is read), for the range check. */
    slides: readonly {
        hidden?: boolean;
    }[];
    customShows: readonly PdfExportCustomShow[];
    /** 0-based index of the current slide. */
    currentSlide: number;
    /** "Include hidden slides" when the dialog opens (Options > Advanced > Save as PDF). */
    includeHiddenSlides: boolean;
    translateLabel: PdfExportDialogTranslate | undefined;
}
/**
 * `pptx-ui-pdf-export-dialog`: the options step of File > Export > PDF, like PowerPoint's Save as
 * PDF options: Range (All, Current slide, Slides from-to) and "Include hidden slides", in the
 * shared `office-ui-dialog` with Cancel and Export. Controlled: the host sets `open` (with
 * `slides`, `currentSlide`, `includeHiddenSlides` and `translateLabel`); Export emits
 * `pdf-export-confirm` with {@link PdfExportDialogDetail} once the range is valid, and every
 * close (Export, Cancel, Escape, the backdrop) emits `dialog-close` so the host clears its open
 * state. The host runs the export. Range logic: `render/pdf-export-range.ts`.
 */
export declare function definePptxPdfExportDialog(registry: CustomElementRegistry): void;
//# sourceMappingURL=pdf-export-dialog.d.ts.map