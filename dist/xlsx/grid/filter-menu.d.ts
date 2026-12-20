import { type AutoFilter } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
export interface FilterTarget {
    filter: AutoFilter;
    tableName?: string;
}
export interface FilterMenuHandle {
    close(): void;
}
export declare function openFilterMenu(view: GridView, col: number, anchor: {
    x: number;
    y: number;
    w: number;
    h: number;
}, onClose: () => void, refocus: () => void, target?: FilterTarget): FilterMenuHandle | undefined;
