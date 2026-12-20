import type { EditorView } from 'prosemirror-view';
/** Runs Font's existing commands against a draft state, then dispatches one atomic change. */
export declare function batchFontFormat(view: EditorView, apply: (draft: EditorView) => void): void;
