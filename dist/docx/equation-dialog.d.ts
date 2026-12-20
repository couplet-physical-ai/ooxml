import type { EditorView } from 'prosemirror-view';
import type { EditorLocale } from './localization.js';
export declare function createEquationDialog(getView: () => EditorView | undefined, reportError?: (error: Error) => void): {
    element: HTMLElement;
    close: () => void;
    setLocale(next: EditorLocale): void;
    readonly isOpen: boolean;
    open(): Promise<void>;
};
