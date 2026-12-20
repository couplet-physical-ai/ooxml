import { type EditorContext } from 'ooxml-core/xlsx/ui';
import type { InkMathRecognizer } from '../../ink/math-recognizer.js';
export declare function openEquation(ctx: EditorContext, edit: boolean): Promise<void>;
/**
 * Draw > Ink to Math: the shared Ink Equation dialog with the host's recognizer, as Excel opens its
 * Math Input Control; the equation goes in a new equation text box at the active cell.
 */
export declare function openInkEquation(ctx: EditorContext, recognizer: InkMathRecognizer): Promise<void>;
