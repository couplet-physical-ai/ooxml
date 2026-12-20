import { type EditorContext } from 'ooxml-core/xlsx/ui';
/**
 * Field Settings: the subtotals of one row or column field. Automatic shows a Total row or
 * column (or the group's value when subtotals sit above), None shows no subtotal, and Custom
 * shows a row or column for each chosen function.
 */
export declare function openPivotFieldSettings(ctx: EditorContext, initial?: string): Promise<boolean | undefined>;
