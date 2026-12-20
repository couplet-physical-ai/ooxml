/**
 * `<pptx-three-view>` scene for the perspective 3D line / area / surface
 * charts (`chart-3d-persp-layout.ts`): the box's gridlines and marks in WebGL
 * through PowerPoint's fitted camera, its labels, title and legend in the SVG
 * overlay, and hover / select / drag on the shared mark interaction.
 *
 * A pick resolves to the nearest data point on the hit mark; a vertical drag
 * moves that point's value (not a stacked area's, as in the 2D chart), at the
 * screen scale of the value axis at that point. A surface's legend lists its
 * value bands, as PowerPoint's does.
 *
 * @module chart-3d-persp-scene
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ThreeViewContext, ThreeViewScene } from '../three-view/types.js';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
import type { ChartViewModel } from './chart-view-model-types.js';
export interface PerspSceneInput {
    vm: ChartViewModel;
    layout: PerspChartLayout;
    chartData: PptxChartData;
    categoryLabels: ReadonlyArray<string>;
}
export declare function mountPerspChartView(input: PerspSceneInput, ctx: ThreeViewContext): ThreeViewScene;
//# sourceMappingURL=chart-3d-persp-scene.d.ts.map