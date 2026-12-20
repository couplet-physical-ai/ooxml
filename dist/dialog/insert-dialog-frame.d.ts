import type { OfficeUiDialog } from './dialog.js';
import type { OfficeDialogFooterState } from './dialog-footer.js';
/** Translates a dictionary key; an untranslated key comes back unchanged. */
export type InsertDialogTranslate = (key: string) => string;
/** `translate(key)`, or the English fallback while the key has no entry. */
export declare function insertDialogText(translate: InsertDialogTranslate | undefined, key: string, fallback: string): string;
type Dialog = OfficeUiDialog;
type Footer = HTMLElement & {
    state: OfficeDialogFooterState;
    focusAction(id: string): void;
};
/**
 * The frame of an Office insert dialog: the shared `office-ui-dialog` (heading, Escape,
 * backdrop, focus trap) around a shared picker, with Cancel and Insert in an
 * `office-ui-dialog-footer`. Rendered in the host element's light DOM so the dialog's focus
 * trap sees the picker's controls. `onClose` runs whenever the dialog closes itself.
 */
export interface InsertDialogFrame {
    dialog: Dialog;
    footer: Footer;
    sync(heading: string, closeLabel: string, cancel: string, insert: string, canInsert: boolean): void;
}
export declare function createInsertDialogFrame(host: HTMLElement | ShadowRoot, body: HTMLElement, onInsert: () => void, onClose: () => void): InsertDialogFrame;
export {};
