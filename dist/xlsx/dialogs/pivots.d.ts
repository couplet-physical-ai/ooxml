import { type PivotChartButton, type PivotTable, type PivotTableOptions, type CellAddress } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
export type PivotDialogMode = {
    kind: 'table';
} | {
    kind: 'settings';
    binding?: {
        sheet: number;
        pivot: PivotTable;
        role: PivotChartButton;
    };
} | {
    kind: 'chart';
    source: string;
    create(at: CellAddress, options: PivotTableOptions): void;
};
export declare function openPivotTable(ctx: EditorContext, mode?: PivotDialogMode): Promise<boolean | undefined>;
