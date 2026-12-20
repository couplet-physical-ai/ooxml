import { type Worksheet } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface SheetStats {
    cells: number;
    formulas: number;
    tables: number;
    charts: number;
    images: number;
    comments: number;
}
export declare function sheetStats(ws: Worksheet): SheetStats;
export declare function openStatistics(ctx: EditorContext): Promise<undefined>;
