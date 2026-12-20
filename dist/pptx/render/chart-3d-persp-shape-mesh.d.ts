/**
 * Round and pointed bars (`c:shape` cylinder / cone / pyramid and the
 * `...ToMax` slices) on the perspective box (`chart-3d-persp-layout.ts`), for
 * a `bar3D` chart without right-angle axes.
 *
 * The right-angle-axes chart already builds these solids
 * (`chart-3d-oblique-shape-mesh.ts`): a unit shape inscribed in the bar's
 * footprint. Here the same unit geometry is scaled into the prism's box-space
 * bounding box and shaded from its box-space normals with the shape's own
 * form (`chart-3d-shading.ts`); box-space `-z` faces the viewer. Without
 * right-angle axes PowerPoint has no export of this setting in the parity
 * deck, so the shading follows the box convention unverified.
 *
 * @module chart-3d-persp-shape-mesh
 */
import type * as THREE from 'three';
import type { PerspPrism } from './chart-3d-persp-marks.js';
type ThreeModule = typeof THREE;
/** Whether a prism is drawn as a shaped solid rather than an extrusion. */
export declare function isShapedPerspPrism(prism: PerspPrism): boolean;
/** A shaped bar's geometry in box space, with shading baked into vertex colours. */
export declare function buildShapedPrismGeometry(three: ThreeModule, prism: PerspPrism): THREE.BufferGeometry;
export {};
//# sourceMappingURL=chart-3d-persp-shape-mesh.d.ts.map