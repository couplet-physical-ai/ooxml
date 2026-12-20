/**
 * Resolve a SmartArt cached shape's `a:sp3d` into the pixel-space
 * {@link SmartArt3DSolid} the lit 3D scene builds (framework-agnostic, pure).
 *
 * @module render/smartart-3d-solid
 */
import type { Pptx3DShape } from 'ooxml-core/pptx';
import type { SmartArt3DSolid } from './smartart-3d-solid-types.js';
/**
 * The lit solid for one shape, or `undefined` when its `a:sp3d` changes
 * nothing (the shape then renders as a flat face).
 *
 * @param halfExtent - half of the shape's smaller side, in layout px (bounds
 *   the bevel width).
 */
export declare function resolveSmartArt3DSolid(shape3d: Pptx3DShape | undefined, halfExtent: number): SmartArt3DSolid | undefined;
//# sourceMappingURL=smartart-3d-solid.d.ts.map