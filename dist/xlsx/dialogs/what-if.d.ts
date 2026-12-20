import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Goal Seek: three fields, then a status dialog whose OK keeps the result and Cancel undoes it. */
export declare function openGoalSeek(ctx: EditorContext): Promise<boolean | undefined>;
/** Data Table: the row and column input cells for the selected range. */
export declare function openDataTable(ctx: EditorContext): Promise<boolean | undefined>;
