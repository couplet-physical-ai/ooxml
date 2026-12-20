/**
 * Fallback table for regionMap categories that could not be matched to a
 * known world region (rendered as SVG text rows below the map/legend).
 *
 * Split out of `chart-waterfall-map.ts` (which re-exports the regionMap
 * builder that consumes this) to keep that file's two unrelated chart kinds
 * (waterfall, regionMap) each under the repo's per-file line budget.
 *
 * @module chart-region-map-fallback-table
 */
import type { SvgRect, SvgText } from './chart-view-model.js';
/** Row height (px) used both to size the reserved table area and to draw it. */
export declare const FALLBACK_ROW_HEIGHT = 14;
export interface UnmatchedRegionRow {
    label: string;
    value: number;
}
/** Height (px) to reserve for the fallback table, or 0 when there is nothing to show. */
export declare function fallbackTableHeight(unmatchedRows: ReadonlyArray<UnmatchedRegionRow>): number;
/**
 * Build the "Additional regions (not shown on map)" fallback table primitives:
 * a header label, up to 5 alternating-striped rows, and a "+N more" footer
 * when there are more than 5 unmatched rows.
 */
export declare function buildRegionMapFallbackTable(unmatchedRows: ReadonlyArray<UnmatchedRegionRow>, legendY: number, svgWidth: number, svgHeight: number): Array<SvgRect | SvgText>;
//# sourceMappingURL=chart-region-map-fallback-table.d.ts.map