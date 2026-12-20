import type { PptxChartDataPoint, PptxChartSeries } from 'ooxml-core/pptx';
type SeriesPoints = ReadonlyMap<number, PptxChartDataPoint>;
/** Scoped to one clustered-bar render so a later chart edit always uses its current overrides. */
export declare function indexChartBarPoints(series: readonly PptxChartSeries[]): (SeriesPoints | undefined)[] | undefined;
export {};
//# sourceMappingURL=chart-bar-point-lookups.d.ts.map