/**
 * table-resize.ts - framework-agnostic table drag-resize geometry.
 *
 * The pure math behind the column / row drag handles: cumulative column-boundary
 * positions, redistributing two adjacent column proportions by a drag delta
 * (clamped + renormalised to sum to 1), and clamping a dragged row height.
 * Extracted from the React viewer's `utils/table-render-resize.tsx` overlay so
 * every binding drives its own overlay component from one copy of the maths.
 *
 * Also holds the SEPARATE table-properties-inspector maths: setting a single
 * column to an absolute width (`redistributeColumnWidth`, proportionally
 * rescaling every OTHER column to preserve their relative ratios) and the
 * "distribute evenly" one-liners for column widths / row heights
 * (`evenColumnWidths` / `evenRowHeights`). Contrast `redistributeColumnWidth`
 * with `computeResizedColumnWidths` above: the drag handle redistributes width
 * between two ADJACENT columns by a delta, while the inspector slider sets one
 * column's absolute width and rescales every other column around it.
 *
 * No framework imports (the one type import, `PptxTableRow`, is a pure
 * interface with no runtime code).
 */
import type { PptxTableRow } from 'ooxml-core/pptx';
/** Minimum proportion a single column may shrink to during a drag. */
export declare const MIN_COLUMN_PROPORTION = 0.03;
/** Minimum height (px) a row may shrink to during a drag. */
export declare const MIN_ROW_HEIGHT = 16;
/** Default row height (px) assumed when an actual measurement is unavailable. */
export declare const DEFAULT_ROW_HEIGHT = 32;
/** Minimum proportion a column may be set to via the properties-panel width control. */
export declare const MIN_COLUMN_WIDTH_FRACTION = 0.05;
/** Convert authored row offsets to viewport pixels when the slide is scaled. */
export declare function getTableResizeScale(renderedSize: number, layoutSize: number): number;
/**
 * Cumulative left-edge positions (as percentages, 0-100) of the internal column
 * boundaries, i.e. one entry between each adjacent pair of columns. The leading
 * edge (0%) and trailing edge (100%) are omitted since they are not draggable.
 *
 * Boundaries stay in logical column order, including when displayed right to left.
 * @param columnWidths Column widths as proportions summing to ~1.
 * @param rtl Whether the first logical column is on the right.
 */
export declare function computeColumnBoundaries(columnWidths: number[], rtl?: boolean): number[];
/**
 * Redistribute width between the column at `index` and the one after it by
 * `deltaProportion` (a signed fraction of the total table width, typically
 * `dragDeltaPx / tableWidthPx`). Both columns are clamped to
 * {@link MIN_COLUMN_PROPORTION}, then the whole array is renormalised so it
 * sums to 1. Returns the original array unchanged when `index` has no
 * next logical column. For RTL a physical rightward drag shrinks the preceding logical column.
 *
 * @param initialWidths Column widths as proportions summing to ~1.
 */
export declare function computeResizedColumnWidths(initialWidths: number[], index: number, deltaProportion: number, rtl?: boolean): number[];
/**
 * Clamp a dragged row height: `initialRowHeight + deltaY`, floored at
 * {@link MIN_ROW_HEIGHT} and rounded to the nearest whole pixel.
 */
export declare function computeResizedRowHeight(initialRowHeight: number, deltaY: number): number;
/**
 * Redistribute column widths when column `index` is set to `newFraction` (a
 * proportion of the table width, 0-1), scaling every OTHER column
 * proportionally so their relative ratios to each other are preserved and the
 * array still sums to 1. This is the table-properties-inspector "set this
 * column's width" slider/input, shared by every binding so a drag on one
 * behaves identically to a drag on any other.
 *
 * Each non-target column is floored at {@link MIN_COLUMN_WIDTH_FRACTION}
 * before the whole array is renormalised to sum to 1.
 *
 * Returns `widths` unchanged if `index` is out of range.
 */
export declare function redistributeColumnWidth(widths: number[], index: number, newFraction: number): number[];
/** An equal-width column array for `count` columns, each `1 / count` (empty for `count <= 0`). */
export declare function evenColumnWidths(count: number): number[];
/**
 * `rows` with a uniform height applied: every row's height is set to the
 * rounded average of the rows' current heights (falling back to
 * {@link DEFAULT_ROW_HEIGHT} for a row with no explicit height).
 */
export declare function evenRowHeights(rows: PptxTableRow[]): PptxTableRow[];
//# sourceMappingURL=table-resize.d.ts.map