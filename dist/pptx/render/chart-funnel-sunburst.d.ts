/**
 * View-model builder for the funnel chart kind, plus the barrel that
 * re-exports its sunburst sibling (`chart-sunburst-view.ts`) so every
 * existing `./chart-funnel-sunburst` import keeps working after the two
 * were split into their own files to stay under the repo's per-file line
 * budget.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-sunburst-funnel.tsx (renderFunnelChart,
 *     renderSunburstChart)
 *   packages/vue/src/viewer/components/chart/FunnelChart.vue
 *   packages/vue/src/viewer/components/chart/SunburstChart.vue
 *
 * Both bindings carried identical geometry; this module reconciles them into one
 * pure builder per kind that returns the engine's standard `ChartViewModel`
 * (SVG primitives only, zero framework / DOM dependencies).
 *
 * Funnel:   one descending centred bar per value of series[0], width
 *           proportional to abs(value), all one colour; value label inline,
 *           category name on a left-side axis.
 * Sunburst: concentric arc rings, one ring per series, each ring split into arc
 *           segments proportional to abs(value); outer rings fade in opacity.
 *
 * @module chart-funnel-sunburst
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
export type { SunburstArc } from './chart-sunburst-hierarchy.js';
export { computeHierarchicalSunburstArcs, computeSunburstArcs } from './chart-sunburst-hierarchy.js';
export { buildSunburstViewModel } from './chart-sunburst-view.js';
/** One funnel bar plus its centred label descriptor. */
export interface FunnelSegment {
    /** SVG path `d` of the bar (a plain centred rectangle). */
    d: string;
    /** Fill colour: the series' own colour, the same for every bar. */
    fill: string;
    /** Bar width in px. */
    topW: number;
    /** Same as `topW`: a funnel bar has no taper. Kept for API stability. */
    botW: number;
    /** Centred label X. */
    labelX: number;
    /** Centred label Y. */
    labelY: number;
    /** Label text: the point's formatted value. */
    labelText: string;
    /** Label font size. */
    fontSize: number;
    /** Category-axis label X (left of the plot area). */
    categoryLabelX: number;
    /** Category-axis label Y (vertically centred on the bar). */
    categoryLabelY: number;
    /** Category-axis label text. */
    categoryText: string;
}
/**
 * Compute the descending funnel bars for series[0].
 *
 * Each bar is a plain rectangle centred on the plot's horizontal midline,
 * its width proportional to `abs(value) / max(abs(values))`. COM-verified
 * against charts-com.pptx slide 27 (chartEx2.xml): PowerPoint draws flat
 * centred bars, not tapering trapezoids, all painted the series' one colour
 * (never a colour cycling per bar), with the point's VALUE as its inline
 * label and the category name on a left-side axis instead.
 */
export declare function computeFunnelSegments(values: ReadonlyArray<number>, plotLeft: number, plotTop: number, plotWidth: number, plotHeight: number, categories: ReadonlyArray<string>, colorPalette: readonly string[] | undefined, seriesColorOverride?: string, gapWidth?: number): FunnelSegment[];
/**
 * Build the view-model for a funnel chart: descending centred bars from
 * series[0], with value labels only when requested; category names form a
 * left-side axis instead of the inline label (COM-verified: charts-com.pptx
 * slide 27). Mirrors `renderFunnelChart` (React) / `FunnelChart.vue`.
 */
export declare function buildFunnelViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-funnel-sunburst.d.ts.map