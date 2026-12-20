import type { EditorView } from 'prosemirror-view';
import { type SearchStoryHost } from './search-controller.js';
export interface SearchPanelOptions {
    getView: () => EditorView | undefined;
    /** Headers, footers, notes and text boxes; without it Find searches the body only. */
    stories?: SearchStoryHost;
    onClose?: () => void;
}
export interface SearchPanelHandle {
    element: HTMLElement;
    open(focus?: 'find' | 'replace'): void;
    close(): void;
    refresh(): void;
    setLocale(locale: string): void;
    readonly isOpen: boolean;
}
export declare function createSearchPanel(options: SearchPanelOptions, initialLocale?: string): SearchPanelHandle;
