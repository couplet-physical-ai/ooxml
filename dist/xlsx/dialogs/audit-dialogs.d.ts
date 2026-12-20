import { type EditorContext } from 'ooxml-core/xlsx/ui';
/** Evaluate Formula on the active cell, or on `at` (Error Checking's Show Calculation Steps). */
export declare function openEvaluateFormula(ctx: EditorContext, at?: {
    sheet: number;
    row: number;
    col: number;
}): Promise<undefined>;
/** Error Checking: walks the issues of the active sheet from the active cell. */
export declare function openErrorChecking(ctx: EditorContext): Promise<undefined>;
