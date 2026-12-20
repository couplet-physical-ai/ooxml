import { type EditorLocale } from './localization.js';
import type { StylesData } from './styles-popover.js';
export interface StylesPane {
    element: HTMLElement;
    readonly isOpen: boolean;
    open(): void;
    close(): void;
    /** Redraws the lists for the current document and selection (a no-op while closed). */
    render(data: StylesData, locale: EditorLocale): void;
}
/**
 * Word's Styles pane: a docked list of every paragraph and character style. Each row previews its
 * style; choosing one applies it to the selection without closing the pane.
 */
export declare function createStylesPane(onClose: () => void): StylesPane;
