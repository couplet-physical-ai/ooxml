import { type PivotPageFilter, type PivotTable } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function pivotPageControls(ctx: EditorContext, initial: PivotPageFilter | undefined, data: () => Pick<PivotTable, 'fields' | 'records' | 'dateFields' | 'dateFormats'>, date1904?: boolean): {
    source: HTMLSelectElement;
    item: HTMLSelectElement;
    body: HTMLLabelElement[];
    update: (excluded: string[]) => void;
    read: () => PivotPageFilter | null;
};
