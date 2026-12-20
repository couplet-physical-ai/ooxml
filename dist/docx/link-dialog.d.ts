import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
export interface LinkDialogOptions {
    getView: () => EditorView | undefined;
    onError: (error: Error) => void;
}
export interface LinkDialog {
    element: HTMLElement;
    open(): void;
    close(): void;
    setLocale(locale: EditorLocale): void;
    readonly isOpen: boolean;
}
/** Word's Insert/Edit Hyperlink dialog: web address or a bookmark in this document, plus a ScreenTip. */
export declare function createLinkDialog(options: LinkDialogOptions): LinkDialog;
