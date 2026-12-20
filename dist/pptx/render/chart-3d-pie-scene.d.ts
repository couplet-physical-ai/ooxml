/**
 * `<pptx-three-view>` scene for the 3-D Pie (`chart-3d-pie-layout.ts`): the
 * slices in WebGL through the fitted perspective camera, title and legend in
 * the SVG overlay, and hover / select / drag on the shared mark interaction.
 *
 * A slice drag sweeps its trailing edge around the pie like the flat pie
 * (`resolvePieSliceShareValue`): the pointer is unprojected onto the pie's top
 * plane and its angle there sets the slice's share.
 *
 * @module chart-3d-pie-scene
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ThreeViewContext, ThreeViewScene } from '../three-view/types.js';
import type { PieChartLayout } from './chart-3d-pie-layout.js';
import type { ChartViewModel } from './chart-view-model-types.js';
export interface PieSceneInput {
    element: PptxElement;
    vm: ChartViewModel;
    layout: PieChartLayout;
    chartData: PptxChartData;
    categoryLabels: ReadonlyArray<string>;
}
export declare function mountPieChartView(input: PieSceneInput, ctx: ThreeViewContext): ThreeViewScene;
//# sourceMappingURL=chart-3d-pie-scene.d.ts.map