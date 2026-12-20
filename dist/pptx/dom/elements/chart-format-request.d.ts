/**
 * Bubbling event a selected chart dispatches with the chart element a press
 * (or double-click, `open: true`) landed on, for the host's chart Format pane
 * and Chart Format > Current Selection.
 */
export declare const CHART_FORMAT_REQUEST_EVENT = "pptx-chart-format-request";
export type ChartFormatRequestEvent = CustomEvent<{
    elementId: string;
    target: string;
    open: boolean;
}>;
//# sourceMappingURL=chart-format-request.d.ts.map