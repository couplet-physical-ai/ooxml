import type { EditorView } from 'prosemirror-view';
/** The next size on Word's ladder above or below `size`; beyond the ends it steps by 2 pt. */
export declare function steppedFontSize(size: number, direction: 'grow' | 'shrink'): number;
/** Grows or shrinks the font size of the selection (or of the next typed text) by one step. */
export declare function stepFontSize(view: EditorView, direction: 'grow' | 'shrink'): void;
/** Adds or subtracts one point from each selected text run or from the caret's typing size. */
export declare function adjustFontSizeOnePoint(view: EditorView, delta: -1 | 1): void;
