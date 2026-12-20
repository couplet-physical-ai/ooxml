/**
 * chart-view-model-build.ts: `buildChartViewModel` and the post-passes every
 * chart kind's view-model goes through (legend entries, area fills, user-shape
 * overlay, manual layouts). Split out of `chart-view-model.ts`, which
 * re-exports everything here.
 *
 * @module chart-view-model-build
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model-types.js';
export declare function buildChartViewModel(element: PptxElement): ChartViewModel;
//# sourceMappingURL=chart-view-model-build.d.ts.map