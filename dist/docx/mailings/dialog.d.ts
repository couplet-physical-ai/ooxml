import { type EditorLocale, type LocalizationKey } from '../localization.js';
import { type MailingsLabel } from './strings.js';
export interface MailingsDialog {
    element: HTMLElement;
    content: HTMLElement;
    t: (label: MailingsLabel) => string;
    close(): void;
    onClose(callback: () => void): void;
    actions(...buttons: HTMLElement[]): void;
    show(): void;
}
export declare function createMailingsDialog(host: ShadowRoot, title: LocalizationKey, locale: EditorLocale, 
/** A heading already in the display language, in place of `title`. */
heading?: string): MailingsDialog;
export declare function dialogMessage(dialog: MailingsDialog, text: MailingsLabel): HTMLParagraphElement;
export declare function dialogChoice(dialog: MailingsDialog, label: MailingsLabel, run: () => void, reason?: MailingsLabel): HTMLButtonElement;
export declare function dialogSubmit(dialog: MailingsDialog, locale: EditorLocale, run: () => void): HTMLButtonElement;
