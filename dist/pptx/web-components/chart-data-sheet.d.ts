import type { ChartDataSheetEdit } from 'ooxml-core/chart';
import type { PptxChartData } from 'ooxml-core/pptx';
import type { OfficeChartDataSheetLabels, OfficeUiChartDataSheet } from '../../chart/data-sheet.js';
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** What a binding passes to `pptx-ui-chart-data-sheet` through `state`. */
export interface ChartDataSheetViewState {
    chartData: PptxChartData | undefined;
    canEdit: boolean;
    /**
     * File > Options > Advanced > "Properties follow chart data point for current workbook":
     * whether removing a category re-indexes per-point formatting (default `true`).
     */
    followDataPoint?: boolean;
    /** The chart part picked on the canvas: a value cell, or a series' name cell. */
    highlight?: {
        seriesIndex: number;
        pointIndex?: number;
    } | null;
    /** BCP-47 language the values are read and shown in (default: the browser's). */
    locale?: string;
    translate?: Translate;
}
/** Detail of `pptx-chart-data-change`: the chart data after the edits, ready to commit. */
export interface ChartDataSheetChange {
    chartData: PptxChartData;
    edits: ChartDataSheetEdit[];
}
export type ChartDataSheetChangeEvent = CustomEvent<ChartDataSheetChange>;
export interface PptxUiChartDataSheetElement extends OfficeUiChartDataSheet {
    state: ChartDataSheetViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-chart-data-sheet': PptxUiChartDataSheetElement;
    }
}
/** The sheet's text from the pptx dictionary (the keys every binding's grid used). */
export declare function chartDataSheetLabels(t: Translate): OfficeChartDataSheetLabels;
/**
 * `pptx-ui-chart-data-sheet`: the shared chart data sheet fed a pptx chart. A binding sets
 * `state` and commits the `pptx-chart-data-change` detail's `chartData` through its own update
 * path; the edits go through the pptx chart grid policy (`chartDataApplySheetEdits`), so series
 * and point formatting survive every edit.
 */
export declare function definePptxChartDataSheet(registry: CustomElementRegistry): void;
export {};
//# sourceMappingURL=chart-data-sheet.d.ts.map