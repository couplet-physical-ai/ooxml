import type { EditorState } from 'prosemirror-state';
export type Script = 'none' | 'superscript' | 'subscript';
/** Effective script formatting, including paragraph/character styles and typing marks. */
export declare function selectionScript(state: EditorState): Script | null;
