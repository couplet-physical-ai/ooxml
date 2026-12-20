import { Plugin, type EditorState } from 'prosemirror-state';
import type { RibbonIcon } from './ribbon-icons.js';
export type EquationCommand = 'new' | 'gallery' | 'builtIn' | 'structure' | 'symbol' | 'convert' | 'normalText' | 'format' | 'ink';
/** Structure galleries in Word's order, with their English labels and icons. */
export declare const STRUCTURE_BUTTONS: ReadonlyArray<[string, string, RibbonIcon]>;
/**
 * Insert > Equation, a split button as in Word: the button inserts a new equation (Alt+=), its
 * arrow opens the built-in equations, Insert New Equation and the LaTeX dialog.
 */
export declare function equationSplit(): HTMLElement;
export declare function buildEquationPanel(panel: HTMLElement): void;
/** The position of the equation the selection is on, if it is on one. */
export declare function selectedEquationPos(state: EditorState): number | undefined;
/**
 * Follows the selected equation through transactions: `same` stays true while the selection
 * remains on one equation, even when edits elsewhere (collaboration) move its position.
 */
export declare const equationTrackPlugin: () => Plugin<{
    pos: number | undefined;
    same: boolean;
}>;
/** Whether the selection is still on the equation it was on (see `equationTrackPlugin`). */
export declare function sameEquation(state: EditorState): boolean;
