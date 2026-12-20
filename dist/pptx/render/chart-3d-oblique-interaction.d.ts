/**
 * Pointer interaction for the oblique `bar3D` scene (`chart-3d-view-scene.ts`):
 * the {@link Chart3DMarkAdapter} for its boxes, on the shared hover/select/
 * drag handling of `chart-3d-mark-interaction.ts`.
 *
 * Bars come from the right-angle-axes layout (`chart-3d-oblique-layout.ts`);
 * a value drag moves along that layout's value axis with its own scale
 * (`chart-3d-oblique-drag.ts`), vertically for columns and horizontally for
 * a `c:barDir="bar"` chart. As in the 2D chart, stacked segments select but
 * never drag.
 *
 * @module chart-3d-oblique-interaction
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type * as THREE from 'three';
import type { ThreeViewContext } from '../three-view/types.js';
import type { Chart3DMarkInteraction } from './chart-3d-mark-interaction.js';
import type { ObliqueChartLayout } from './chart-3d-oblique-layout.js';
export interface ObliqueBarInteractionOptions {
    ctx: ThreeViewContext;
    camera: THREE.Camera;
    meshes: ReadonlyArray<THREE.Mesh>;
    layout: ObliqueChartLayout;
    /** Chart px size of the view-box the scene frame is centred on. */
    svgWidth: number;
    svgHeight: number;
    chartData: PptxChartData;
    categoryLabels: ReadonlyArray<string>;
    seriesNames: ReadonlyArray<string>;
    /** Scene the selection outline is added to. */
    scene: THREE.Object3D;
}
export type ObliqueBarInteraction = Chart3DMarkInteraction;
/** Attach hover/select/drag to an oblique bar scene's boxes. */
export declare function attachObliqueBarInteraction(options: ObliqueBarInteractionOptions): ObliqueBarInteraction;
//# sourceMappingURL=chart-3d-oblique-interaction.d.ts.map