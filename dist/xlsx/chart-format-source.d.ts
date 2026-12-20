import { type ChartObject, type Workbook } from 'ooxml-core/xlsx';
import type { ChartFormatTarget, ChartRangeNumbers, ChartSpace } from 'ooxml-core/chart';
import type { DrawingColorTheme } from 'ooxml-core/drawingml';
import { type ChartFormatSource } from '../chart/format-pane-api.js';
/** The slot Excel's fill controls go into. */
export declare const XLSX_CHART_FILL_SLOT = "fill";
/** The workbook theme as the pane resolves scheme colours (`accent1`, `tx1`...). */
export declare function workbookChartTheme(workbook: Workbook): DrawingColorTheme;
/** Whether Excel's own fill controls format `target`. */
export declare const xlsxFillsTarget: (target: ChartFormatTarget) => boolean;
/** Pattern and picture fills keep the shared pane's own Fill section, with their detail fields. */
export declare const xlsxSlotsFill: (kind: string) => boolean;
/**
 * The Format pane source of `chart` (whose model is `space`) with `target` selected: Excel's fill
 * controls take the Fill section of the elements they edit, and `resolveRange` reads the cells a
 * custom error-bar source names from the workbook.
 */
export declare function xlsxChartFormatSource(chart: ChartObject, space: ChartSpace, theme: DrawingColorTheme, target: ChartFormatTarget | undefined, resolveRange?: ChartRangeNumbers): ChartFormatSource;
