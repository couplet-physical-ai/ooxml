import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
export interface PictureDialog {
    element: HTMLElement;
    /** Opens on the picture at `pos`; `focus: 'crop'` starts in the Crop fields (Picture Format > Crop). */
    open(pos: number, focus?: 'crop'): void;
    close(): void;
    setLocale(locale: EditorLocale): void;
    readonly isOpen: boolean;
}
/** Word's Format Picture essentials: alt text, size (px) with an aspect-ratio lock, and crop. */
export declare function createPictureDialog(getView: () => EditorView | undefined): PictureDialog;
