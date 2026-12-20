import { type CellAddress, type NavigationKey } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
export interface PointEditor {
    readonly bridge: {
        state(): {
            editing: boolean;
            text: string;
            caret: number;
            sheet: number;
            address: CellAddress;
            r1c1?: boolean;
        };
    };
    setText(text: string, caret: number): void;
    setMode(mode: 'enter' | 'edit' | 'point'): void;
}
export declare class PointMode {
    #private;
    constructor(view: GridView, editor: PointEditor);
    reset(): void;
    get active(): boolean;
    /** True when a pointed reference would be inserted (or replace the current one). */
    canPoint(): boolean;
    /** Arrow key in point mode; Shift extends the pointed range. */
    move(key: NavigationKey, extend: boolean): boolean;
    /** Mouse pointing: `anchor` where the press started, `at` where the pointer is. */
    pointRange(anchor: CellAddress, at: CellAddress): boolean;
}
