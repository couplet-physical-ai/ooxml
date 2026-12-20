/**
 * Bars of a `bar3D` chart WITHOUT right-angle axes (`c:view3D/@rAngAx=0`):
 * columns, or horizontal bars for `c:barDir="bar"`, on the perspective box (`chart-3d-persp-layout.ts`),
 * as box-space prisms. The bar sizing follows the right-angle-axes layout
 * (`chart-3d-oblique-bars.ts`), whose conventions PowerPoint shares: a bar's
 * depth equals its width, `clustered` series sit side by side in one row,
 * `stacked` ones share a bar, and `standard` gives each series its own row.
 *
 * @module chart-3d-persp-bars
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
import type { PerspPrism } from './chart-3d-persp-marks.js';
type LayoutCore = Pick<PerspChartLayout, 'grouping' | 'range' | 'valueScale' | 'categoryX' | 'rowDepth' | 'colors' | 'horizontal' | 'view'>;
/** One prism per bar; `override` replaces one point's value (a drag preview). */
export declare function buildPerspBarPrisms(chartData: PptxChartData, layout: LayoutCore, override?: {
    seriesIndex: number;
    pointIndex: number;
    value: number;
}): PerspPrism[];
export {};
//# sourceMappingURL=chart-3d-persp-bars.d.ts.map