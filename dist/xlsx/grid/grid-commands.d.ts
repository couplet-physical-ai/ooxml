import { type CellRange, type Worksheet } from 'ooxml-core/xlsx';
import type { GridClipboard } from '../clipboard.js';
import type { Command } from 'ooxml-core/xlsx/ui';
import type { Selection } from 'ooxml-core/xlsx/ui';
export interface CommandHost {
    clipboard: GridClipboard;
    cancelEdit(): void;
    isEditing(): boolean;
    selectAll(): void;
    openValidationList(): boolean;
}
/** Ctrl+A: the current region first, everything when the region is already selected. */
export declare function currentRegionOrAll(sheet: Worksheet, selection: Selection): CellRange | undefined;
/** Fill down / right: the first row (column) of each range, or the one before a single row. */
export declare function fillPlan(range: CellRange, axis: 'down' | 'right'): {
    source: CellRange;
    target: CellRange;
} | undefined;
export declare function gridCommands(host: CommandHost): Command[];
