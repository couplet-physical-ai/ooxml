import type { TextReplacementOptions } from 'ooxml-core/text';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface ExcelProofingOptions extends TextReplacementOptions {
    spellCheck: boolean;
}
export declare const EXCEL_PROOFING_DEFAULTS: Readonly<ExcelProofingOptions>;
export declare function excelProofing(ctx: EditorContext): Readonly<ExcelProofingOptions>;
export declare function setExcelProofing(ctx: EditorContext, proofing: ExcelProofingOptions): void;
/** Keep native spelling out of formulas and numeric inputs, including in the formula bar. */
export declare function updateCellSpellcheck(input: HTMLInputElement | HTMLTextAreaElement, ctx: EditorContext, editing: boolean): void;
