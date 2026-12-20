import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
export interface FormatDialog {
    element: HTMLElement;
    open(opener?: HTMLElement): void;
    close(): void;
    setLocale(locale: EditorLocale): void;
    readonly isOpen: boolean;
}
/** Word's Font dialog: family, style, size, colour, underline, effects and character spacing. */
export declare function createFontDialog(getView: () => EditorView | undefined, getHistoryView?: () => EditorView | undefined, getFamilies?: () => readonly string[] | undefined): FormatDialog;
