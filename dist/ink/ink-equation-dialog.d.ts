import { type InkText } from 'ooxml-core/i18n';
import { type EquationDraft } from '../math/equation-fields.js';
import type { InkMathRecognizer } from './math-recognizer.js';
export interface InkEquationDialogOptions {
    /** Where the dialog goes (the editor's element). */
    host: HTMLElement | ShadowRoot;
    recognizer: InkMathRecognizer;
    /** The product's locale: the dialog translates itself. */
    locale: string | undefined;
    heading: Extract<InkText, 'Ink Equation' | 'Ink to Math'>;
    /** Inserts the equation; false keeps the dialog open. */
    insert(draft: EquationDraft): boolean | void;
    /** After the dialog closed, inserted or not. */
    closed?(): void;
}
export declare function openInkEquationDialog(options: InkEquationDialogOptions): {
    close(): void;
};
