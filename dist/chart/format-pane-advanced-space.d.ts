import { type ChartSpace, type ChartFormatTarget, type ChartSeriesEntry, type ChartPlotGroup, type ChartRangeNumbers } from 'ooxml-core/chart';
import type { DrawingColor, DrawingEffectList, DrawingFill, DrawingLine } from 'ooxml-core/drawingml';
import type { ChartFormatElementView, ChartFormatEffectsView, ChartFormatFillView, ChartFormatLineView, ChartFormatThreeDView, ChartFormatSeriesOptionsView } from './format-pane-view.js';
type Resolve = (color: DrawingColor) => {
    hex: string;
    alpha: number;
} | undefined;
export declare const chartGroupFormatType: (group: ChartPlotGroup) => string;
export declare function chartSeriesOptionsView(space: ChartSpace, entry: ChartSeriesEntry | undefined, seriesIndex: number, advanced: boolean, 
/** Reads custom error ranges from the host's workbook; the chart's own caches otherwise. */
workbookRanges?: ChartRangeNumbers): ChartFormatSeriesOptionsView | undefined;
export declare function chartEffectsView(list: DrawingEffectList | undefined, resolve: Resolve): ChartFormatEffectsView;
export declare function chartThreeDView(space: ChartSpace, target: ChartFormatTarget, resolve: Resolve): ChartFormatThreeDView;
export declare function chartAdvancedElementView(space: ChartSpace, target: ChartFormatTarget, resolve: Resolve, fillView: (fill: DrawingFill | undefined) => ChartFormatFillView, lineView: (line: DrawingLine | undefined) => ChartFormatLineView, threeD: boolean): Pick<ChartFormatElementView, 'effects' | 'text' | 'threeD'>;
export {};
