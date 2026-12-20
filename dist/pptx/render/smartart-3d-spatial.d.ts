/**
 * Three.js SmartArt renderer - spatial (phase 2) layout transforms.
 *
 * Post-processes the flat extruded {@link SmartArt3DModel} (every node at z = 0,
 * facing +z) into a genuine 3D arrangement per layout family, reusing all of the
 * phase-1 styling, text, and footprint work:
 *
 * - `cycle` / `radial`  -> a horizontal carousel ring (nodes on a ring in the XZ
 *   plane, each rotated to face radially outward).
 * - `hierarchy`         -> a layered tree that recedes into -Z by depth, so
 *   levels read as receding planes when the camera tilts/orbits.
 *
 * Families without a spatial form are returned unchanged (flat extruded), so the
 * transform degrades gracefully. Pure; no `three` import.
 */
import type { SmartArt3DModel } from './smartart-3d-types.js';
/**
 * Apply the spatial arrangement for the model's layout family. Returns the model
 * unchanged when the family has no spatial form.
 */
export declare function applySpatialLayout(model: SmartArt3DModel): SmartArt3DModel;
//# sourceMappingURL=smartart-3d-spatial.d.ts.map