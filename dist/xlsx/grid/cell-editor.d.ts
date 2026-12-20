import { type BeginOptions, type CommitMove, type EditBridge, type EditDriver } from 'ooxml-core/xlsx/ui';
import { type FormulaField } from './formula-field.js';
import { type FunctionAssist } from './function-assist.js';
import type { GridView } from './grid-view.js';
import { PointMode } from './point-mode.js';
export declare class CellEditor implements EditDriver {
    #private;
    readonly host: HTMLDivElement;
    readonly field: FormulaField;
    readonly assist: FunctionAssist;
    readonly bridge: EditBridge;
    readonly point: PointMode;
    constructor(view: GridView, afterCommit: (move: CommitMove) => void);
    get editing(): boolean;
    focus(): void;
    begin(options: BeginOptions): boolean;
    changed(source: 'cell' | 'bar'): void;
    /** Writes text and caret from the grid side (point mode, F4) and tells the formula bar. */
    setText(text: string, caret: number): void;
    setMode(mode: 'enter' | 'edit' | 'point'): void;
    commit(move: CommitMove, allSelected: boolean): boolean;
    cancel(): void;
    /** Leaves edit mode without writing. */
    end(): void;
    /** Keeps the editor over its cell, growing right and down with its text like Excel. */
    position(): void;
    describe(): string;
    destroy(): void;
}
