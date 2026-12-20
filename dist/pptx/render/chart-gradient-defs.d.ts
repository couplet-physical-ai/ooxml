/**
 * Chart gradient fills (`c:spPr/a:gradFill` on the chart area, plot area and
 * series) as `<linearGradient>` / `<radialGradient>` defs every binding
 * renders from the view model.
 *
 * COM-verified against charts-com.pptx slide 23 (chart style 209): the chart
 * area is a radial dark wash and every bar a top-lit vertical gradient;
 * both used to render flat (no chart area at all, bars in plain palette
 * colours) because only `a:solidFill` was ever read.
 *
 * Gradients use `objectBoundingBox` units, so one def per series paints each
 * of its bars across that bar's own box, as PowerPoint does
 * (`rotWithShape="1"`).
 *
 * @module chart-gradient-defs
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import { buildChartGradientDef as buildGradientDef } from 'ooxml-core/chart';
export { buildGradientDef };
import type { ChartViewModel } from './chart-view-model-types.js';
/**
 * Point the chart area, plot area and series marks of a finished view model
 * at gradient defs when the chart authors gradient fills.
 */
export declare function withGradientFills(vm: ChartViewModel, chartData: PptxChartData, elementId: string): ChartViewModel;
//# sourceMappingURL=chart-gradient-defs.d.ts.map