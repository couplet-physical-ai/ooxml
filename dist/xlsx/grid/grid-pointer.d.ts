import { type CellAddress, type CellRange } from 'ooxml-core/xlsx';
import type { CellEditor } from './cell-editor.js';
import type { GridSelection } from './grid-selection.js';
import type { GridView } from './grid-view.js';
import { spanRange } from 'ooxml-core/xlsx/ui';
export interface PointerHost {
    view: GridView;
    selection: GridSelection;
    editor: CellEditor;
    followLink(row: number, col: number): boolean;
    fill(source: CellRange, target: CellRange): void;
    /**
     * Whether a Draw tool is on: a press on the cells is then ink, never a selection, even before
     * the drawing surface has loaded over them (the host records that stroke).
     */
    inking?(event: PointerEvent): boolean;
}
/** The range a fill-handle drag to `at` produces (extends the source along one axis). */
export declare function fillTarget(source: CellRange, at: CellAddress): CellRange | undefined;
export declare function wirePointer(host: PointerHost): () => void;
export { spanRange };
