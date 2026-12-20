import type { EditorView } from 'prosemirror-view';
/**
 * Word's Spelling toggle drives the browser's own spell checker on the editing surface. It does not
 * bundle a dictionary, grammar checker or Word's Editor pane.
 */
export declare function syncSpellingButton(toolbar: HTMLElement | undefined, view: EditorView): void;
