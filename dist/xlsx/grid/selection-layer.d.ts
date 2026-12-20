import type { CellRange, GridMetrics } from 'ooxml-core/xlsx';
import type { Selection } from 'ooxml-core/xlsx/ui';
export interface OverlayState {
    selection: Selection | undefined;
    /** The cell range the active cell covers (merge-sized). */
    activeRange: CellRange | undefined;
    copyRange?: CellRange | undefined;
    references?: {
        range: CellRange;
        color: string;
    }[] | undefined;
    fillPreview?: CellRange | undefined;
    showHandle: boolean;
    /** Last row/column worth painting (whole-column ranges are clipped to it). */
    maxRow: number;
    maxCol: number;
}
interface Rect {
    x: number;
    y: number;
    w: number;
    h: number;
}
export declare class SelectionLayer {
    #private;
    readonly element: HTMLDivElement;
    constructor(doc: Document);
    render(metrics: GridMetrics, state: OverlayState): void;
}
/** clip-path polygon showing `outer` minus `inner` (both in plane pixels). */
export declare function cutout(outer: Rect, inner: Rect): string;
export {};
