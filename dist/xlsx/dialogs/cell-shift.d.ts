import type { EditorContext } from 'ooxml-core/xlsx/ui';
export type ShiftChoice = 'right' | 'down' | 'left' | 'up' | 'row' | 'column';
export declare function openCellShift(ctx: EditorContext, mode: 'insert' | 'delete'): Promise<ShiftChoice | undefined>;
/** Data > Group / Ungroup on a selection that is neither whole rows nor whole columns. */
export declare function openOutlineAxis(ctx: EditorContext, mode: 'group' | 'ungroup'): Promise<'rows' | 'cols' | undefined>;
