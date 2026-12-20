/**
 * Maps the table-background gradient onto the table as it is laid out.
 *
 * `spanTableBackground` slices the gradient by the rows' declared heights, but
 * a row the text outgrows is taller than declared, so every slice below it
 * starts in the wrong place. The laid-out heights only exist once the table is
 * in the document, so a cell that shows the table gradient carries the
 * `--pptx-tblbg-span` marker and this module, armed once per page like
 * `paragraph-baseline-settle`, rewrites its `background-size` and
 * `background-position` in px from the real cell and table boxes. It works on
 * the rendered DOM, so every binding gets it without wiring of its own.
 *
 * @module render/table-style-bg-settle
 */
/** The custom property that marks a cell whose gradient slice is placed from the laid-out table. */
export declare const TABLE_BG_SPAN_VAR = "--pptx-tblbg-span";
/** A cell's box inside its table (layout px, unaffected by CSS transforms). */
export interface BoxInTable {
    left: number;
    top: number;
    width: number;
    height: number;
}
/**
 * The `background-size` and `background-position` (px) that show the part of
 * a table-sized gradient lying under `cell`. `layers` is how many background
 * layers the cell has: layers above the table gradient keep their own box.
 */
export declare function tableBackgroundSlice(cell: BoxInTable, table: {
    width: number;
    height: number;
}, layers?: number): {
    size: string;
    position: string;
};
/** Re-place every marked cell under `root`; returns how many were placed. */
export declare function settleTableBackgrounds(root?: ParentNode): number;
/**
 * Start watching for new and changed marked cells (once per page). Call it
 * when a cell was marked; it costs nothing before that.
 */
export declare function armTableBackgroundSettle(): void;
//# sourceMappingURL=table-style-bg-settle.d.ts.map