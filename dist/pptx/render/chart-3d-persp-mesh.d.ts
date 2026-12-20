/**
 * WebGL geometry for the perspective 3D chart layout
 * (`chart-3d-persp-layout.ts`): the wall gridlines and one extruded, flat-
 * shaded mesh per mark prism (`chart-3d-persp-marks.ts`), in a group whose
 * matrix maps box space onto `buildPerspCamera`'s view space.
 *
 * Faces are shaded per vertex from their box-space normal with the same
 * quadratic form as the bar chart (`chart3DNormalShade`), the box's front
 * (-z, toward the viewer) as the lit face. Box space (x right, y up, z away)
 * is left-handed, so the box matrix mirrors; materials are two-sided.
 *
 * @module chart-3d-persp-mesh
 */
import type * as THREE from 'three';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
import type { PerspPrism } from './chart-3d-persp-marks.js';
type ThreeModule = typeof THREE;
export interface PerspMeshResult {
    /** Box-space root (its matrix is the box placement). */
    group: THREE.Group;
    /** One mesh per prism, same order; `userData` names its series (and a bar's point). */
    meshes: THREE.Mesh[];
    /** Replace mesh `i`'s geometry with `prism` (a drag preview). */
    setPrism: (i: number, prism: PerspPrism) => void;
    dispose: () => void;
}
/** Bake face shading into a geometry's vertex colours. */
export declare function shadePerspGeometry(three: ThreeModule, geometry: THREE.BufferGeometry, color: string): void;
/** An extruded, shaded prism geometry in box space. */
export declare function buildPrismGeometry(three: ThreeModule, prism: PerspPrism): THREE.BufferGeometry;
/** The wall gridlines and floor edges of a perspective layout, in box space. */
export declare function buildPerspGridlines(three: ThreeModule, layout: Pick<PerspChartLayout, 'gridlines'>): THREE.LineSegments;
/** Build the gridlines and prism meshes of a perspective layout. */
export declare function buildPerspMeshes(three: ThreeModule, layout: Pick<PerspChartLayout, 'view' | 'gridlines'>, prisms: ReadonlyArray<PerspPrism>): PerspMeshResult;
export {};
//# sourceMappingURL=chart-3d-persp-mesh.d.ts.map