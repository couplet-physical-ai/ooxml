export interface DenseGridLayoutPlan {
    /** Pin the first (row-label) column while the rest of the grid scrolls. */
    stickyFirstColumn: boolean;
    /** Minimum column width (px) below which a cell becomes unreadable/unusable. */
    minCellWidthPx: number;
}
/** Decide the chart/table data grid's scroll behaviour at `width`. */
export declare function getDenseGridLayoutPlan(width: number): DenseGridLayoutPlan;
//# sourceMappingURL=dense-grid-layout.d.ts.map