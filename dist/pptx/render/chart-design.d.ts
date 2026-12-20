import type { PptxChartData } from 'ooxml-core/pptx';
/** The type picker distinguishes vertical columns and horizontal bars, as Insert does. */
export declare const DESIGN_CHART_TYPES: (import("./insert-chart.js").InsertChartTypeOption | {
    id: import("./chart-editor-options.js").ChartTypeSelectValue;
    label: string;
    labelKey: string;
})[];
export declare function designChartType(data: PptxChartData): string;
/** Only classic charts have c15 filtered series. Converting to ChartEx would discard them. */
export declare function canFilterChartData(data: PptxChartData): boolean;
export declare function designChartChoices(data: PptxChartData): (import("./insert-chart.js").InsertChartTypeOption | {
    id: import("./chart-editor-options.js").ChartTypeSelectValue;
    label: string;
    labelKey: string;
})[];
/** Keep the existing chart, its data, and any format the selected family can still use. */
export declare function changeDesignChartType(data: PptxChartData, choice: {
    type: string;
    grouping: string;
}): PptxChartData;
//# sourceMappingURL=chart-design.d.ts.map