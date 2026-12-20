export type ChartUiKit = typeof import('./chart-ui-kit.js');
/** The chart UI when it and the chart engine have loaded, else undefined. */
export declare const loadedChartUiKit: () => ChartUiKit | undefined;
/** Loads the chart UI and the chart engine once; a failed load is retried by the next call. */
export declare function loadChartUiKit(): Promise<ChartUiKit>;
