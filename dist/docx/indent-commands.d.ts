import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export type IndentSide = 'left' | 'right';
/** Sets the left or right indent of the selected paragraphs, in inches (Word's default unit). */
export declare function setIndent(view: EditorView, side: IndentSide, inches: number): boolean;
/** The common indent of the selected paragraphs in inches, or null when they differ. */
export declare function indentInches(state: EditorState, side: IndentSide): number | null;
/** Shows the selection's indents in the Layout tab's two spinners. */
export declare function syncIndentInputs(toolbar: HTMLElement, state: EditorState): void;
