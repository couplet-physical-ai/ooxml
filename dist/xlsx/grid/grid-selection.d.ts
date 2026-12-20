import { type CellAddress, type NavigationKey } from 'ooxml-core/xlsx';
import type { Selection } from 'ooxml-core/xlsx/ui';
import type { GridView } from './grid-view.js';
export declare class GridSelection {
    #private;
    constructor(view: GridView);
    get(): Selection;
    /** Replaces the selection; `reveal` scrolls a cell into view. */
    set(next: Selection, reveal?: CellAddress): void;
    /** Visible rows per page in the scrolling pane (PageUp/PageDown). */
    pageRows(): number;
    cellAt(at: CellAddress): void;
    /** Arrow-like movement; with `extend` the moving corner moves and the active cell stays. */
    move(key: NavigationKey, extend: boolean): void;
    /** Enter / Tab: walk the selection when it has several cells, else move one cell. */
    advance(direction: 'down' | 'up' | 'right' | 'left'): void;
    rows(r1: number, r2: number, add?: boolean): void;
    cols(c1: number, c2: number, add?: boolean): void;
    all(): void;
    firstVisibleRow(): number;
    firstVisibleCol(): number;
}
