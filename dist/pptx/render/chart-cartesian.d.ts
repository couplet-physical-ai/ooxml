/**
 * chart-cartesian.ts: enriched cartesian (bar / line / area / scatter / bubble)
 * chart view-model builder.
 *
 * Shared cartesian rendering covers value axes, category axes, secondary axes,
 * stacking, interaction metadata, and overlays.
 *
 * @module chart-cartesian
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel, SupportedChartKind } from './chart-view-model.js';
/**
 * Build the enriched cartesian view-model for bar / line / area / scatter /
 * bubble charts. Honours log axes, display units, secondary value axes,
 * percentStacked normalisation, and overlay/data-table depth, while staying
 * byte-identical to the original builder when none of those features is present.
 */
export declare function buildCartesianViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>, kind: SupportedChartKind): ChartViewModel;
//# sourceMappingURL=chart-cartesian.d.ts.map