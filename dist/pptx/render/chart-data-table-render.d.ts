/**
 * chart-data-table-render.ts - SVG primitives for a chart's data table
 * (`c:dTable`), rendered as a grid below the plot area.
 *
 * Laid out the way PowerPoint lays it out (COM-verified, charts-com.pptx
 * slide 2; geometry in `chart-data-table-metrics.ts`): directly under the
 * plot, the category header row standing in for the category axis labels,
 * one data column per plot category band, and the series-key column hanging
 * left of the plot. The table used to start 4px below the plot with its own
 * key column INSIDE the plot width, so its columns drifted off the bars and
 * its header collided with the category labels drawn in the same band.
 *
 * Honours every flag `PptxChartDataTable` carries: `showHorzBorder` /
 * `showVertBorder` / `showOutline` / `showKeys`, plus `spPr` (border stroke
 * colour/width, optional background fill) and `txPr` (cell text colour /
 * font-family / size / bold / italic).
 *
 * @module chart-data-table-render
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgPrimitive } from './chart-view-model.js';
/** Minimum row height; the real height scales with the cell font. */
export declare const DATA_TABLE_ROW_H = 14;
/** Minimum header-row height. */
export declare const DATA_TABLE_HEADER_H = 14;
/** Minimum width of the series-key column. */
export declare const DATA_TABLE_KEY_W = 40;
export declare const DATA_TABLE_PADDING = 4;
/**
 * Build `SvgPrimitive[]` for the data table below the plot area. Columns =
 * categories; rows = series, with an optional series-key column.
 *
 * @param chartData  Full parsed chart data (`dataTable` must be present).
 * @param layout     Plot-area bounding box; the table hangs from `plotBottom`.
 * @param colorPalette  Optional resolved colour palette (same as chart).
 */
export declare function computeDataTablePrimitives(chartData: PptxChartData, layout: PlotLayout, colorPalette?: readonly string[]): SvgPrimitive[];
//# sourceMappingURL=chart-data-table-render.d.ts.map