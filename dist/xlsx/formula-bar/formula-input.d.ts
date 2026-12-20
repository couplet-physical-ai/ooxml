import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type FormulaField } from '../grid/formula-field.js';
import { type FunctionAssist } from '../grid/function-assist.js';
export interface FormulaInput {
    readonly field: FormulaField;
    readonly assist: FunctionAssist;
    /** Shows the active cell's content (when not editing). */
    refresh(): void;
    destroy(): void;
}
export declare function createFormulaInput(ctx: EditorContext, doc: Document, bar: HTMLElement): FormulaInput;
