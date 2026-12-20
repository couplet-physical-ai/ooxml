/**
 * The chart half of `view-spec.ts`: the spec a chart element's `<pptx-three-view>` gets. Apart
 * from the SmartArt half so drawing a SmartArt graphic does not load the chart renderer.
 *
 * @module three-view/view-spec-chart
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ThreeViewSpec } from './types.js';
import type { Chart3DFlags } from './view-spec.js';
/** The (memoised) chart spec for an element, ignoring flags; `null` when it is not a 3D chart. */
export declare function chartThreeViewSpec(element: PptxElement): ThreeViewSpec | null;
/**
 * The spec a chart element's `<pptx-three-view>` gets, or `null` for the
 * plain 2D path (flag off for this chart type, or no 3D spec).
 */
export declare function resolveChartThreeViewSpec(element: PptxElement, flags: Partial<Chart3DFlags> | null | undefined): ThreeViewSpec | null;
//# sourceMappingURL=view-spec-chart.d.ts.map