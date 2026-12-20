/**
 * Pure (framework-agnostic) helpers for the table-level inspector panel
 * (header row / banded rows toggles + a uniform default cell padding). Mirrors
 * the reader + patch-builder pattern used by `gradient-picker.ts` /
 * `text-advanced.ts` / `image-adjustments.ts`.
 *
 * Scope note: this binding has no per-cell selection model, so cell-level
 * formatting (background/border for one specific cell) is out of scope here;
 * `applyUniformCellPaddingPatch` instead writes the same margin onto every
 * cell uniformly, which is the closest table-level equivalent.
 */
import type { PptxElement, PptxTableData } from 'ooxml-core/pptx';
/** Table-level flags + a best-effort uniform cell padding reading. */
export interface TableInspectorState {
    firstRowHeader: boolean;
    bandedRows: boolean;
    bandedColumns: boolean;
    /** `a:tblPr/@firstCol`: emphasise the first column (per the table style). */
    firstCol: boolean;
    /** `a:tblPr/@lastCol`: emphasise the last column (per the table style). */
    lastCol: boolean;
    /** `a:tblPr/@lastRow`: emphasise the last (total) row (per the table style). */
    lastRow: boolean;
    /** Uniform cell padding in px, read from the first cell (0 when unset/mixed). */
    cellPadding: number;
}
/** Read table-level flags off a table element (all false/0 for non-table elements). */
export declare function tableInspectorStateOf(el: PptxElement): TableInspectorState;
/** Changes to apply to the table-level flags (header row / banded rows / columns / first-last emphasis). */
export type TableInspectorChanges = Partial<Pick<PptxTableData, 'firstRowHeader' | 'bandedRows' | 'bandedColumns' | 'firstCol' | 'lastCol' | 'lastRow'>>;
/**
 * Build a Partial<PptxElement> that merges the given flag changes into the
 * element's existing `tableData`. No-op (returns `{}`) for non-table elements
 * or a table with no parsed data.
 */
export declare function tableInspectorPatch(el: PptxElement, changes: TableInspectorChanges): Partial<PptxElement>;
/**
 * Build a Partial<PptxElement> that sets the same left/right/top/bottom margin
 * (in px) on every cell of every row, so the table gets uniform default
 * padding. No-op (returns `{}`) for non-table elements or a table with no rows.
 */
export declare function applyUniformCellPaddingPatch(el: PptxElement, padding: number): Partial<PptxElement>;
//# sourceMappingURL=table-inspector.d.ts.map