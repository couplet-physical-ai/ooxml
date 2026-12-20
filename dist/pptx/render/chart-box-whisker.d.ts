import type { PptxChartBoxWhiskerOptions, PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { BoxStats } from './chart-box-whisker-stats.js';
import type { ChartViewModel, PlotLayout, ValueRange } from './chart-view-model.js';
interface BoxPoint {
    x: number;
    y: number;
    seriesIndex: number;
    /** The raw source row this observation came from, its stable point identity. */
    rowIndex: number;
    outlier: boolean;
}
export interface BoxWhiskerGeometry {
    stats: BoxStats;
    boxX: number;
    boxW: number;
    xMid: number;
    yMin: number;
    yMax: number;
    yQ1: number;
    yQ3: number;
    yMed: number;
    yMean: number;
    fill: string;
    seriesIndex: number;
    categoryIndex: number;
    options: PptxChartBoxWhiskerOptions | undefined;
    points: BoxPoint[];
}
/**
 * Build one box per (series, category) pair, the way PowerPoint's
 * `cx:boxWhisker` chart actually groups data: a series' raw rows repeat their
 * category label once per underlying observation (see
 * `groupRowsByCategory`'s doc comment), and each series draws its OWN box in
 * every category it has observations for, side by side with the other
 * series' boxes in that same category (COM-verified: `charts-com.pptx` slide
 * 32 draws 3 colour-coded boxes per category, not one box mixing all series).
 */
export declare function computeBoxWhiskerGeometry(chartData: PptxChartData, rawCategories: ReadonlyArray<string>, layout: PlotLayout, range: ValueRange, colorPalette: readonly string[] | undefined): BoxWhiskerGeometry[];
export declare function buildBoxWhiskerViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
export {};
//# sourceMappingURL=chart-box-whisker.d.ts.map