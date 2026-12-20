import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model-types.js';
/**
 * A slice's fill: the point's own `c:dPt` fill, else the series fill (Office
 * paints every other point of a `varyColors` pie in it), else the palette's.
 */
export declare function pie3DSliceFill(chartData: PptxChartData, pointIndex: number): string;
/** The view model of a `pie3D` chart, in the chart frame's own pixels. */
export declare function buildPie3DViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-view-model-pie3d.d.ts.map