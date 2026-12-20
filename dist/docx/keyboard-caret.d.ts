import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** Ends ProseMirror's just-focused window, so the selection change this key causes is kept. */
export declare function keepKeyboardCaret(view: EditorView): boolean;
/** Keeps every editor's keyboard caret moves after focus (see `keepKeyboardCaret`). */
export declare const keyboardCaretPlugin: () => Plugin<any>;
