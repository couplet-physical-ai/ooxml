import { type PivotArea, type PivotAreaItem, type PivotTable } from 'ooxml-core/xlsx';
import type { MenuEntry } from 'ooxml-core/xlsx/ui';
export interface PivotItemActions {
    move(item: PivotAreaItem, to: PivotArea, at?: number): void;
    remove(item: PivotAreaItem): void;
    settings(item: PivotAreaItem): void;
    /** Entries of the item's area (the Values entry of Rows or Columns counts as one). */
    count(area: PivotArea): number;
}
/**
 * The menu of one field or area entry (Excel's drop-down on each entry): the same moves the
 * keyboard and drag and drop make, plus Remove Field and the field's settings.
 */
export declare function pivotItemMenu(pivot: PivotTable, item: PivotAreaItem, actions: PivotItemActions, disabled: boolean): MenuEntry[];
