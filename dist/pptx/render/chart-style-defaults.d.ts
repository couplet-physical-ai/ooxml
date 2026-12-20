/** The subset of `PptxChartStylePartEntry` (core) this module reads. */
interface ChartStylePartEntryLike {
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    color?: string;
    lineColor?: string;
    lineWidth?: number;
    fillColor?: string;
}
/** The subset of `PptxChartStyleDefinition` (core) this module reads. */
interface ChartStyleDefinitionLike {
    title?: ChartStylePartEntryLike;
    axisTitle?: ChartStylePartEntryLike;
    categoryAxis?: ChartStylePartEntryLike;
    valueAxis?: ChartStylePartEntryLike;
    legend?: ChartStylePartEntryLike;
    dataLabel?: ChartStylePartEntryLike;
    dataPoint?: ChartStylePartEntryLike;
    dataPointLine?: ChartStylePartEntryLike;
    gridlineMajor?: ChartStylePartEntryLike;
    gridlineMinor?: ChartStylePartEntryLike;
    chartArea?: ChartStylePartEntryLike;
    plotArea?: ChartStylePartEntryLike;
}
/** The subset of `PptxChartData` this module reads. */
interface ChartDataLike {
    chartStyleDefinition?: ChartStyleDefinitionLike;
}
/** Resolved font sizes/colours a chart renderer should use, in slide-px. */
export interface ChartStyleDefaults {
    /** Axis tick labels, category labels, axis titles (10 pt PowerPoint default). */
    bodyTextPx: number;
    /** Value/category/percent data labels (9 pt PowerPoint default). */
    dataLabelTextPx: number;
    /** Legend entry text. */
    legendTextPx: number;
    /** The chart's own title text. */
    titleTextPx: number;
    axisTextColor: string;
    dataLabelTextColor: string;
    legendTextColor: string;
    titleTextColor: string;
    /** Major gridline stroke colour, when the style part names one. */
    gridlineColor: string | undefined;
    /** Chart-area (outer frame) fill, when the style part names one. */
    chartAreaFillColor: string | undefined;
    /** Plot-area (inner panel) fill, when the style part names one. */
    plotAreaFillColor: string | undefined;
    /**
     * Default series line/marker stroke width (points), when the active chart
     * style's `cs:dataPointLine`/`cs:dataPoint` names a directly-authored
     * `cs:spPr/a:ln/@w` (C2 wave-1 skip: the built-in style number driving
     * default series line widths). Most built-in styles reference a theme
     * line-style matrix index instead of authoring a literal width, which this
     * resolver does not follow (see `PptxChartStylePartEntry.lineWidth`'s doc
     * comment); `undefined` means "use the renderer's own fixed default".
     */
    seriesLineWidthPt: number | undefined;
}
/**
 * Resolve the font sizes/colours a chart renderer should use for `chartData`,
 * preferring the parsed chart-style part and falling back to this viewer's
 * fixed chart defaults when the part is absent (the common case for charts
 * authored via automation) or leaves a given element unstyled.
 */
export declare function resolveChartStyleDefaults(chartData: ChartDataLike | undefined): ChartStyleDefaults;
export {};
//# sourceMappingURL=chart-style-defaults.d.ts.map