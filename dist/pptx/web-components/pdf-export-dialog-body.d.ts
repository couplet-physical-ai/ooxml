/**
 * The body of `pptx-ui-pdf-export-dialog`: the Range radios (All, Current slide, Slides from-to),
 * "Include hidden slides" and the range error, in the dialog's light DOM so its focus trap sees
 * the controls. Built from the shared `pptx-ui-radio` and `pptx-ui-checkbox`.
 */
import type { PdfExportChoice, PdfExportCustomShow, PdfExportSources } from '../render/pdf-export-range.js';
export interface PdfExportDialogText {
    range: string;
    all: string;
    current: string;
    customShow: string;
    selection: string;
    publish: string;
    handouts: string;
    notes: string;
    outline: string;
    properties: string;
    tagged: string;
    minimumSize: string;
    slides: string;
    from: string;
    to: string;
    includeHidden: string;
}
export interface PdfExportDialogBody {
    element: HTMLElement;
    /** Show `choice` in the controls. */
    set(choice: PdfExportChoice, slideCount: number, sources: PdfExportSources): void;
    /** The choice the controls show. */
    read(): PdfExportChoice;
    setCustomShows(shows: readonly PdfExportCustomShow[]): void;
    label(text: PdfExportDialogText): void;
    error(message: string): void;
}
export declare function createPdfExportDialogBody(doc: Document, onChange: () => void, onSubmit: () => void): PdfExportDialogBody;
//# sourceMappingURL=pdf-export-dialog-body.d.ts.map