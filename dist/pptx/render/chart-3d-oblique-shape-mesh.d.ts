/**
 * Round and pointed bars (`c:shape` cylinder / cone / pyramid and the
 * `coneToMax` / `pyramidToMax` frustums) for the right-angle-axes 3D bar chart
 * (`chart-3d-oblique-layout.ts`).
 *
 * Measured on `gt/chart-07..09.webp`: every shape sits in the SAME footprint
 * as a box bar (a round shape is inscribed in the `w x d` base, a pyramid
 * fills it), so the layout is unchanged and only the mesh differs.
 *
 * Geometry is unit-sized (-0.5..0.5 on every axis, like `BoxGeometry(1,1,1)`)
 * so the caller places it with `position` + `scale` exactly as it does a box.
 * Shading is baked into vertex colours from each vertex's WORLD normal (the
 * unit normal corrected for the mesh's non-uniform scale), with
 * `chart-3d-shading.ts`'s per-shape quadratic form, so the drag preview
 * re-shades a bar whose proportions change. A round surface is shaded
 * relative to the oblique VIEW direction (yawed `atan(sin rotY)` off the
 * front normal), which is why PowerPoint's highlight sits at the middle of
 * the silhouette rather than left of it; flat facets keep the box table.
 *
 * @module chart-3d-oblique-shape-mesh
 */
import type * as THREE from 'three';
import type { ObliqueBar } from './chart-3d-oblique-layout.js';
type ThreeModule = typeof THREE;
/** Whether a bar is drawn with this module rather than as a box. */
export declare function isShapedObliqueBar(bar: Pick<ObliqueBar, 'shape'>): boolean;
/** Cache key of a bar's unit geometry (shape, taper and orientation). */
export declare function obliqueShapeKey(bar: ObliqueBar, horizontal: boolean): string;
/**
 * The unit geometry of a shaped bar, its axis along +Y (or +X for a
 * horizontal chart, the base at the value-axis baseline end).
 */
export declare function buildObliqueShapeGeometry(three: ThreeModule, bar: ObliqueBar, horizontal: boolean): THREE.BufferGeometry;
/**
 * (Re)write a shaped bar's vertex colours for its current world `scale`, so
 * each vertex gets the shade of its world-space normal.
 */
export declare function shadeObliqueShapeGeometry(three: ThreeModule, geometry: THREE.BufferGeometry, bar: Pick<ObliqueBar, 'shape' | 'color'>, scale: {
    x: number;
    y: number;
    z: number;
}, viewYaw: number): void;
export {};
//# sourceMappingURL=chart-3d-oblique-shape-mesh.d.ts.map