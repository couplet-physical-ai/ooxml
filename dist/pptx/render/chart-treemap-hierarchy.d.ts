import type { TreemapBox } from 'ooxml-core/chart';
import type { PptxChartData } from 'ooxml-core/pptx';
import type { SvgRect, SvgText } from './chart-view-model.js';
export type TreemapPrimitive = SvgRect | SvgText;
/**
 * The top-level branch labels a treemap's legend should show, in the same order colour indexes
 * are assigned to its roots (the rule lives in `ooxml-core/chart`, `hierarchy`).
 */
export declare function treemapBranchLabels(chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): string[];
/**
 * Build nested treemap rectangles from ChartEx leaf-first category levels. The tree and the
 * squarified layout are the shared core's; this maps its cells onto SVG primitives.
 */
export declare function buildHierarchicalTreemapPrimitives(chartData: PptxChartData, categoryLabels: ReadonlyArray<string>, box: TreemapBox): TreemapPrimitive[];
//# sourceMappingURL=chart-treemap-hierarchy.d.ts.map