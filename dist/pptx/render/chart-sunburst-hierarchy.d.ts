import type { SunburstArc as CoreSunburstArc } from 'ooxml-core/chart';
import type { PptxChartData } from 'ooxml-core/pptx';
/**
 * One sunburst ring arc segment: the shared geometry (`ooxml-core/chart`, `sunburst-arcs`) with
 * its palette index resolved to this chart's fill colour.
 */
export interface SunburstArc extends Omit<CoreSunburstArc, 'colorIndex'> {
    /** Fill colour. */
    fill: string;
}
/** Compute the legacy one-ring-per-series sunburst geometry. */
export declare function computeSunburstArcs(series: PptxChartData['series'], cx: number, cy: number, maxR: number, colorPalette: readonly string[] | undefined): SunburstArc[];
/**
 * Compute one aligned ring per ChartEx category level. Levels are stored leaf first, so the
 * highest parent level becomes the innermost ring.
 */
export declare function computeHierarchicalSunburstArcs(categoryLevels: ReadonlyArray<ReadonlyArray<string>>, values: ReadonlyArray<number>, cx: number, cy: number, maxR: number, colorPalette: readonly string[] | undefined): SunburstArc[];
//# sourceMappingURL=chart-sunburst-hierarchy.d.ts.map