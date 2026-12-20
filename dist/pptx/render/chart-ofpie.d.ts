/**
 * chart-ofpie.ts: framework-agnostic view-model builder for the OOXML
 * "Pie of Pie" / "Bar of Pie" chart (`c:ofPieChart`, CT_OfPieChart).
 *
 * A single data series is split into a PRIMARY pie plus a SECONDARY plot (a
 * smaller pie for `ofPieType === 'pie'`, or a vertical stacked bar for
 * `ofPieType === 'bar'`). The primary pie shows the points kept in the first
 * plot plus one aggregated "Other" slice standing in for every point moved to
 * the secondary plot; the secondary plot expands that "Other" slice into its
 * constituent points. `c:serLines` draws the two connector lines linking the
 * "Other" slice to the secondary plot.
 *
 * Split membership + layout live in `chart-ofpie-split`; the secondary plot and
 * connector geometry in `chart-ofpie-secondary`. Geometry reuses the shared pie
 * primitives so every binding renders identical `ofPie` output.
 *
 * @module chart-ofpie
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Build the full pie-of-pie / bar-of-pie view-model. Splits the first series
 * into a primary pie (kept points + one aggregated "Other" slice) and a
 * secondary pie/bar expanding the moved points, with serLines connectors.
 */
export declare function buildOfPieViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-ofpie.d.ts.map