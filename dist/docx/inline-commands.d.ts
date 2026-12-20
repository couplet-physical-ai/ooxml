import type { EditorView } from 'prosemirror-view';
export declare function applyHighlight(view: EditorView, color: string): void;
export declare function toggleVerticalAlign(view: EditorView, value: 'superscript' | 'subscript'): void;
export declare function applyVerticalAlign(view: EditorView, value: 'baseline' | 'superscript' | 'subscript'): void;
