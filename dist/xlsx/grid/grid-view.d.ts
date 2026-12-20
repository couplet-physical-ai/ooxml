import { type CellAddress, type CellRange, type SplitPane, type CellView, type GridMetrics, type Workbook, type VisibleCells, type Worksheet } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
import { CellLayer } from './cell-layer.js';
import { GridGeometry, type Hit, type Quadrant } from 'ooxml-core/xlsx/ui';
import { GridlineLayer } from './gridlines.js';
import { type HeaderPane } from './pane-chrome.js';
import { type TextMeasurer } from './measure.js';
import { SelectionLayer, type OverlayState } from './selection-layer.js';
interface QuadrantNodes {
    box: HTMLDivElement;
    plane: HTMLDivElement;
    cells: CellLayer;
    lines: GridlineLayer;
    overlay: SelectionLayer;
    drawings: HTMLDivElement;
}
export type PaintHook = (view: GridView) => void;
export declare class GridView {
    #private;
    readonly ctx: EditorContext;
    readonly doc: Document;
    readonly root: HTMLDivElement;
    readonly scroller: HTMLDivElement;
    readonly space: HTMLDivElement;
    readonly view: HTMLDivElement;
    readonly corner: HTMLDivElement;
    readonly quads: Record<Quadrant, QuadrantNodes>;
    readonly colHeaders: {
        frozen: HeaderPane;
        scroll: HeaderPane;
    };
    readonly rowHeaders: {
        frozen: HeaderPane;
        scroll: HeaderPane;
    };
    readonly measurer: TextMeasurer;
    readonly overlay: Pick<OverlayState, 'copyRange' | 'references' | 'fillPreview'>;
    readonly hooks: Set<PaintHook>;
    metrics: GridMetrics;
    geometry: GridGeometry;
    /** The rows and columns the last paint showed, per pane. */
    visible: VisibleCells;
    extentRow: number;
    extentCol: number;
    /** The horizontal and vertical lines: freeze lines, or the draggable split bars. */
    readonly barH: HTMLDivElement;
    readonly barV: HTMLDivElement;
    /** Bar positions (pixels) while a split bar is being dragged. */
    splitDrag: {
        x?: number;
        y?: number;
    } | undefined;
    constructor(ctx: EditorContext, container: HTMLElement);
    workbook(): Workbook | undefined;
    sheetIndex(): number;
    sheet(): Worksheet | undefined;
    zoom(): number;
    /** Sets the zoom of the view shown (Normal, Page Layout or Page Break Preview), saved with the sheet (no undo step, as in Excel). */
    setZoom(percent: number): void;
    /** Recreates metrics (structure, sizes, zoom or sheet changed) and repaints. */
    rebuild(): void;
    /** Drops cached cell views (after any model change) and schedules a repaint. */
    invalidate(): void;
    clearViews(): void;
    /** Grows the scroll extent so `row`/`col` (and some margin) are reachable. */
    ensureExtent(row: number, col: number): void;
    headerSizes(): {
        w: number;
        h: number;
    };
    /** The split window in pixels with the scroll of its left and top panes, or undefined. */
    splitState(): {
        x: number;
        y: number;
        left: number;
        top: number;
    } | undefined;
    /** The split View > Split makes with `active` selected, from the painted window. */
    splitAt(active: CellAddress): {
        split: SplitPane;
        topLeft: CellAddress;
    } | undefined;
    /** Shows `cell` at the top-left of the scrolling pane (a loaded sheet's saved scroll position). */
    showTopLeft(cell: CellAddress): void;
    schedule(): void;
    /** The cached core view of a cell; null when it paints nothing. */
    cellViewAt(row: number, col: number): CellView | null;
    /** The active cell's range, merge-expanded. */
    activeRange(): CellRange;
    clientToView(clientX: number, clientY: number): {
        x: number;
        y: number;
    };
    hitClient(clientX: number, clientY: number): Hit;
    /** Scrolls so a cell is fully visible in the scrolling pane. */
    reveal(row: number, col: number): void;
    paint(): void;
    destroy(): void;
}
export {};
