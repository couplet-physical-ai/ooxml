import { type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export { equationMarkup } from '../math/equation-fields.js';
export interface SelectedEquation {
    pos: number;
    latex: string;
    display: boolean;
}
/** The equation node the selection is on, with its content as LaTeX. */
export declare function selectedEquation(state: EditorState): SelectedEquation | undefined;
export type EquationResult = 'done' | 'invalid' | 'unavailable';
/** Word makes an equation typed on its own line a display equation and one in text inline. */
export declare function aloneOnItsLine(state: EditorState): boolean;
export declare function insertEquation(view: EditorView, latex: string, display?: boolean): EquationResult;
/** Replaces the equation at `pos` with new LaTeX, as one undo step, keeping it selected. */
export declare function updateEquation(view: EditorView, pos: number, latex: string, display: boolean): EquationResult;
/**
 * Inserts an equation from its markup at the selection and selects it, so the equation editor
 * opens on it (Insert New Equation, Alt+=). Returns its position.
 */
export declare function insertEquationXml(view: EditorView, omml: string, display?: boolean): number | undefined;
/**
 * Ink to Math and Ink Equation: a new equation from recognized LaTeX at the caret, or after the
 * selected equation (which is never replaced), selected so its editor opens on it.
 */
export declare function insertEquationAfterSelection(view: EditorView, latex: string): boolean;
/** Sets the markup of the equation at `pos`, keeping it selected; false when none is there. */
export declare function setEquationXml(view: EditorView, pos: number, omml: string): boolean;
/** Every equation in the document, as `[position, markup, display]`. */
export declare function equationsIn(state: EditorState): Array<[number, string, boolean]>;
