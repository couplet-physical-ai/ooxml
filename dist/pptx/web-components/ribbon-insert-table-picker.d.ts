/** PowerPoint's Table grid: hover (or arrow) to size, click (or Enter) to insert. */
export declare const TABLE_PICKER_COLUMNS = 10;
export declare const TABLE_PICKER_ROWS = 8;
/** The grid's styling; the Insert tab and the phone Insert sheet both draw the picker. */
export declare const TABLE_PICKER_CSS = "\n/* Table grid picker: 10 columns by 8 rows, the hovered block highlighted. */\n.table-picker { padding:6px 10px 8px; }\n.table-picker-label { min-height:18px; margin-bottom:4px; font-size:12px; }\n.table-picker-grid { display:flex; flex-direction:column; gap:2px; width:max-content; outline-offset:2px; }\n.table-picker-grid:focus-visible { outline:2px solid var(--pptx-ring,#6366f1); }\n.table-picker-row { display:flex; gap:2px; }\n.table-picker-cell { box-sizing:border-box; width:18px; height:18px; border:1px solid var(--pptx-border,#374151); border-radius:2px; }\n.table-picker-cell[data-on] { background:var(--pptx-accent,#33334d); border-color:var(--pptx-primary,#6366f1); }\n.table-picker-grid[aria-disabled] { opacity:.35; pointer-events:none; }\n@media (pointer:coarse),(max-width:900px) {\n\t.table-picker-cell { width:26px; height:26px; }\n}\n";
export interface TablePicker {
    el: HTMLElement;
    /** The text labels; `size` formats the hovered dimensions. */
    sync(labels: {
        heading: string;
        size: (columns: number, rows: number) => string;
    }): void;
    /** Clear the highlight, e.g. when the menu opens. */
    reset(): void;
    disabled: boolean;
}
export declare function createTablePicker(doc: Document, pick: (rows: number, columns: number) => void): TablePicker;
//# sourceMappingURL=ribbon-insert-table-picker.d.ts.map