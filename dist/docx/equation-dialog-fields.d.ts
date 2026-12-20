import type { EditorView } from 'prosemirror-view';
import type { Selection } from 'prosemirror-state';
import { type EditorLocale } from './localization.js';
export interface EquationDialogParts {
    element: HTMLElement;
    ok: HTMLButtonElement;
    actions: HTMLElement;
    locale: EditorLocale;
    view: EditorView;
    selection: Selection;
    getView(): EditorView | undefined;
    hide(): void;
}
/** Fills the dialog for `view`'s selection and opens it; returns what OK runs. */
export declare function showEquationFields(parts: EquationDialogParts): () => void;
