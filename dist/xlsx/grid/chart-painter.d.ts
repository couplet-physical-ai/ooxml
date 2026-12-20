import { type Workbook } from 'ooxml-core/xlsx';
export type ChartPainter = typeof import('./chart-paint.js');
/** The chart painter when it and the chart engine have loaded, else undefined. */
export declare const loadedChartPainter: () => ChartPainter | undefined;
/** Loads the chart painter and the chart engine once; a failed load is retried by the next call. */
export declare function loadChartPainter(): Promise<ChartPainter>;
/** Loads the chart painter when `workbook` has a chart; undefined when there is nothing to wait for. */
export declare function prepareChartPainter(workbook: Workbook): Promise<ChartPainter> | undefined;
