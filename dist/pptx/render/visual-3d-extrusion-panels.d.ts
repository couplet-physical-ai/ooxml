/**
 * Extrusion side-panel array construction, split out of `visual-3d-extrusion`
 * to keep that file under the repo's LOC guideline.
 *
 * Panels share the front face's transform (`matrix3d` when a homography
 * camera is active) so they don't visibly separate from its projected edges.
 * That composition is exact for the legacy `rotateX`/`rotateY` + CSS
 * `perspective` camera, but is DEGENERATE for a homography-resolved camera
 * (see `visual-3d-panel-quad`'s module doc comment: a homography's
 * `matrix3d` never feeds z into the projective divide, so a purely local
 * rotate + `translateZ` fold collapses the front and back edges onto the
 * same screen line). When a preset has COM-measured ground truth (see
 * `PANEL_DEPTH_SKEW_MAP`), `computeHomographyPanelQuad` replaces the whole
 * rotate/translateZ/transform composition with an explicit projected
 * quadrilateral instead; presets without ground truth keep the legacy
 * (still-approximate) composition rather than guessing an unmeasured skew.
 *
 * @module render/visual-3d-extrusion-panels
 */
import type { ExtrusionPanel } from './visual-3d-extrusion.js';
import type { PanelVisibility } from './visual-3d-panel-sides.js';
/** Inputs needed to build the extrusion side-panel array. */
export interface BuildExtrusionPanelsParams {
    panelVisibility: PanelVisibility;
    elementWidth: number;
    elementHeight: number;
    clampedDepth: number;
    halfDepth: number;
    rotateX: number;
    rotateY: number;
    rotateZ: number;
    matrix3d: string | undefined;
    homographyResolved: boolean;
    cameraPreset: string | undefined;
    sideColorLit: string;
    sideColor: string;
    sideColorDeep: string;
}
/** Build the extrusion side-panel array (bottom/top/right/left, whichever are visible). */
export declare function buildExtrusionPanels(params: BuildExtrusionPanelsParams): ExtrusionPanel[];
//# sourceMappingURL=visual-3d-extrusion-panels.d.ts.map