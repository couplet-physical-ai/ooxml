/**
 * chart-legend-build.ts: builds the base `LegendEntry[]` (colour + label +
 * optional line-style swatch) and the legend's anchor position for a chart
 * view-model. Split out of `chart-view-model-layout.ts` to keep it within the
 * repo's ~300-LOC limit.
 *
 * @module chart-legend-build
 */
import type { PptxChartSeries } from 'ooxml-core/pptx';
import type { LegendSwatchKind } from './chart-legend-swatch.js';
import type { LegendEntry } from './chart-view-model-types.js';
/**
 * Resolve a legend's anchor position from its declared side, independent of
 * what entries it holds. Split out of `buildLegend` so a non-series legend
 * (the surface chart's value-band legend, `chart-surface-legend.ts`) can
 * reuse the exact same placement rules instead of re-deriving them.
 */
export declare function resolveLegendAnchorPosition(svgWidth: number, svgHeight: number, plotTop: number, legendPos: string): {
    legendX: number;
    legendY: number;
    legendAnchor: 'start' | 'middle' | 'end';
};
/**
 * Build the base legend entries + anchor position for a chart view model.
 *
 * @param swatchKind Which legend entries draw a line + marker sample instead
 *   of the default filled rect (see `chart-legend-swatch.ts`). A single value
 *   applies to every entry (the whole-chart line/scatter case); an array
 *   resolves per series index (a bar+line combo, where only the line series
 *   get the line sample). Defaults to `'rect'` for every existing caller that
 *   predates line-aware legends.
 */
export declare function buildLegend(series: ReadonlyArray<PptxChartSeries>, colorPalette: readonly string[] | undefined, svgWidth: number, legendPos: string, svgHeight: number, plotTop: number, swatchKind?: LegendSwatchKind | ReadonlyArray<LegendSwatchKind>): {
    legend: LegendEntry[];
    legendX: number;
    legendY: number;
    legendAnchor: 'start' | 'middle' | 'end';
};
//# sourceMappingURL=chart-legend-build.d.ts.map