import type { EditorView } from 'prosemirror-view';
/** Returns focus to the editor where the platform supports it (jsdom and SSR do not). */
export declare function focusView(view: EditorView | undefined): void;
