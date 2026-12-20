/**
 * The marks of a perspective 3D chart scene (`chart-3d-persp-scene.ts`)
 * behind one interface, so the scene, its picking and its drag preview do
 * not care whether they draw line / area prisms or a banded surface.
 *
 * @module chart-3d-persp-mark-set
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type * as THREE from 'three';
import type { Chart3DPoint } from './chart-3d-mark-interaction.js';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
type ThreeModule = typeof THREE;
export interface PerspMarkSet {
    /** Box-space root (its matrix is the box placement). */
    group: THREE.Group;
    /** Objects rays are cast against. */
    targets: THREE.Object3D[];
    /** The data point at a box-space hit on `object`. */
    pointAt: (object: THREE.Object3D, local: THREE.Vector3) => Chart3DPoint | null;
    /** Box-space anchor of a point drawn at `value` (selection marker, drag scale). */
    anchor: (point: Chart3DPoint, value: number) => [number, number, number];
    /** Whether a point's value can be dragged. */
    draggable: boolean;
    /** Redraw with one point at `value` (a drag preview). */
    preview: (point: Chart3DPoint, value: number) => void;
    dispose: () => void;
}
/** Build the mark set for a laid-out perspective chart. */
export declare function buildPerspMarkSet(three: ThreeModule, chartData: PptxChartData, layout: PerspChartLayout, palette: readonly string[]): PerspMarkSet;
export {};
//# sourceMappingURL=chart-3d-persp-mark-set.d.ts.map