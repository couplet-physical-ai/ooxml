import type { EditorLocale } from '../localization.js';
import type { EditorPdfOptions } from './editor-pdf.js';
import { type PdfOptionsContext } from './pdf-options-form.js';
export interface PdfOptionsDialog {
    element: HTMLElement;
    /** Shows the step; resolves to the options to export with, or undefined when cancelled. */
    choose(context: PdfOptionsContext): Promise<EditorPdfOptions | undefined>;
    setLocale(locale: EditorLocale): void;
    readonly isOpen: boolean;
}
export declare function createPdfOptionsDialog(): PdfOptionsDialog;
