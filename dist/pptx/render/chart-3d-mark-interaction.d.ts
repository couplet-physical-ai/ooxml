/**
 * Pointer interaction shared by the 3D chart scenes (`chart-3d-view-scene.ts`):
 * hover tooltip, click-to-select and drag-to-value on WebGL marks.
 *
 * A scene describes its marks through a {@link Chart3DMarkAdapter} (which data
 * point a ray hit, its value, how a drag previews, how a selection is drawn);
 * everything about pointer handling lives here once. As in the 2D chart, the
 * scene only claims a press while the chart is armed for editing
 * (`isChartInteractionArmed`), and a drag commits one value on release.
 *
 * Picking casts its own ray from the camera's inverse projection instead of
 * `Raycaster.setFromCamera`: the oblique camera carries a hand-inserted
 * shear and the perspective camera an off-centre projection, neither of which
 * `setFromCamera` models. Unprojecting the near and far NDC points through the
 * full inverse projection is exact for both.
 *
 * @module chart-3d-mark-interaction
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type * as THREE from 'three';
import type { ThreeViewContext } from '../three-view/types.js';
import type { ChartPartRef } from './chart-view-model.js';
/** A data point, as the chart's series / category indices. */
export interface Chart3DPoint {
    seriesIndex: number;
    pointIndex: number;
}
/** A live value drag on one mark. */
export interface Chart3DMarkDrag {
    /**
     * Preview the value for a pointer delta in chart px (`dx` right, `dy`
     * down), `at` being the pointer's chart px position; returns the value.
     */
    preview: (dx: number, dy: number, at: {
        x: number;
        y: number;
    }) => number;
}
export interface Chart3DMarkAdapter {
    /** The objects rays are cast against. */
    targets: ReadonlyArray<THREE.Object3D>;
    /** The data point under a hit, or `null` for none. */
    pointAt: (hit: THREE.Intersection) => Chart3DPoint | null;
    /** A data point's authored value, or `undefined` when it has none. */
    valueOf: (point: Chart3DPoint) => number | undefined;
    /** Start a value drag on a point, or `null` when it is not draggable. */
    beginDrag: (point: Chart3DPoint) => Chart3DMarkDrag | null;
    /** Draw (or clear) the selection. */
    highlight: (point: Chart3DPoint | null) => void;
    dispose?: () => void;
}
export interface Chart3DMarkInteractionOptions {
    ctx: ThreeViewContext;
    camera: THREE.Camera;
    /** Root refreshed before picking (world matrices only update on render otherwise). */
    scene: THREE.Object3D;
    /** Chart px height of the view (client px convert to chart px through it). */
    svgHeight: number;
    chartData: PptxChartData;
    categoryLabels: ReadonlyArray<string>;
    seriesNames: ReadonlyArray<string>;
    adapter: Chart3DMarkAdapter;
}
export interface Chart3DMarkInteraction {
    setInteractive: (on: boolean) => void;
    setSelectedPart: (part: ChartPartRef | null) => void;
    dispose: () => void;
}
/** Attach hover/select/drag to a 3D chart scene's marks. */
export declare function attachChart3DMarkInteraction(options: Chart3DMarkInteractionOptions): Chart3DMarkInteraction;
//# sourceMappingURL=chart-3d-mark-interaction.d.ts.map