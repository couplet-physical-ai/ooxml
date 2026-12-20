import type { GridView } from './grid-view.js';
/** Unique texts above and below a cell in its column (contiguous block), for the pick list. */
export declare function columnPickList(view: GridView, row: number, col: number, limit?: number): string[];
export declare class ValidationList {
    #private;
    readonly arrow: HTMLDivElement;
    constructor(view: GridView, onDone: () => void);
    position(): void;
    get isOpen(): boolean;
    /** Opens the list; `pick` falls back to the column's values when there is no list rule. */
    open(pick: boolean): boolean;
    close(refocus?: boolean): void;
}
