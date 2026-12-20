import type { EditorView } from 'prosemirror-view';
import { type EquationInputFormat } from 'ooxml-core/math';
/** Linear text for a structure or built-in equation (LaTeX with `⬚`) in the input format. */
export declare function structureText(latex: string, format: EquationInputFormat): string;
/** The linear text of structure `group/id`, if there is one. */
export declare function structureById(value: string, format: EquationInputFormat): string | undefined;
/** A built-in equation's markup, built up for display or inline. */
export declare function builtInXml(id: string, display: boolean): string | undefined;
/**
 * The Equation gallery: the built-in equation fills the empty equation at `emptyAt`, or is
 * inserted as a new equation after the selected one (or at the caret), and selected.
 */
export declare function placeBuiltIn(view: EditorView, id: string, emptyAt: number | undefined): void;
/** Inserts an empty equation at the selection and selects it (Alt+=). */
export declare function insertNewEquation(view: EditorView): number | undefined;
/**
 * Convert > All: every equation to Professional or to Linear, as one step. An equation whose
 * linear text cannot hold it exactly is left as it is; in a display paragraph with several
 * equations, each one is converted on its own and the others are left as they are.
 */
export declare function convertAllEquations(view: EditorView, linear: boolean): void;
