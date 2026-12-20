import { type FilterTarget } from './filter-menu.js';
import type { GridView } from './grid-view.js';
export declare class FilterButtons {
    #private;
    constructor(view: GridView, refocus: () => void);
    get isOpen(): boolean;
    /** Positions the buttons for the sheet AutoFilter and table headers on screen, removing the rest. */
    position(): void;
    /** Opens the sheet AutoFilter drop-down for `col` (or the first table covering `col`). */
    open(col: number): void;
    openTarget(row: number, col: number, target: FilterTarget): void;
    close(): void;
    destroy(): void;
}
