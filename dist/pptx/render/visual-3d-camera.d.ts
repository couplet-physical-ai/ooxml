/**
 * Camera-preset → CSS perspective/rotation mapping (framework-agnostic).
 *
 * Resolves OOXML camera presets and explicit rotation angles into CSS
 * `perspective` + `rotateX/Y/Z`. Shared by every binding's 3D layer.
 *
 * The perspective DISTANCE is derived geometrically from a camera field of
 * view rather than an arbitrary pixel constant: for a FOV `f` projected onto
 * an element of on-screen `size` pixels, the CSS `perspective` distance that
 * reproduces that FOV is `d = (size / 2) / tan(f / 2)` (see
 * {@link fovToPerspectivePx}). Each preset in
 * {@link CAMERA_PRESET_MAP} instead stores the EQUIVALENT reference distance
 * at `visual-3d-camera-fov`'s `REFERENCE_SIZE_PX` (the pre-existing hand-tuned pixel constants,
 * kept as-is so behaviour at that reference size is unchanged); a per-preset
 * FOV is derived from it once and then re-projected onto the actual element
 * size, so a large shape gets proportionally less foreshortening than a small
 * one for the "same" camera, matching how a real lens behaves. An explicit
 * `a:camera/@fov` overrides the derived default outright, and `@zoom` narrows
 * the effective FOV the way a telephoto lens flattens perspective when
 * zooming in from a fixed position (see `visual-3d-camera-fov`'s
 * `applyZoomToFov`). The FOV <-> perspective-distance math itself lives in
 * that sibling module, split out to keep this file under the repo's LOC
 * guideline.
 *
 * Ground-truthed against real PowerPoint (COM `Slide.Export` at 192dpi,
 * 2026-09): a flat, unextruded square under `isometricLeftDown` /
 * `isometricTopUp` renders as a true parallelogram, with opposite edges equal
 * in length to within measurement noise (~0.7%): PARALLEL projection,
 * no perspective divide at all. `orthographicFront` is unrotated and
 * trivially parallel too. Only the `perspective*`/`oblique*`/`legacy*`
 * families showed real keystoning (near/far edge length differing by several
 * percent). {@link CAMERA_PRESET_MAP} reflects that: isometric/orthographic
 * presets carry no `perspectiveRefPx`, so {@link getCameraTransform} never
 * emits a `perspective` for them, regardless of element size or explicit fov.
 *
 * A second COM measurement (2026-09, a 4in/144dpi square, `SetPresetCamera` +
 * `Depth = 0`, pixel-scanned bounding box + centroid) found every rotated
 * `perspective*` preset projected OPPOSITE the direction the old
 * `rotateX`/`rotateY` signs + a centred `perspective` predicted
 * (`perspectiveLeft` measured screen-RIGHT). Negating both for the whole
 * family (below) brings the single-axis presets within ~0.5% of measured
 * (effectively exact) and roughly halves the error for the two-axis presets.
 * A centred `perspective` alone cannot fully reproduce the two-axis presets'
 * off-axis camera even with corrected signs (a `rotateX`/`rotateY`/distance
 * grid search could not zero the residual for `perspectiveHeroicLeftFacing`
 * or `perspectiveContrastingLeftFacing`: a genuine off-axis vanishing point,
 * not a wrong angle). A COM-calibrated `perspective-origin`
 * (`perspectiveOriginXPct`/`YPct` below) closes most of that gap for the
 * `Contrasting*` and `HeroicExtreme*` presets; `Heroic(Left/Right)Facing`,
 * `AboveLeftFacing`/`RightFacing` and `Relaxed*` found no stable
 * non-boundary-hugging origin fit and keep the default centred origin.
 *
 * @module render/visual-3d-camera
 */
import type { ElementSizePx } from './visual-3d-camera-fov.js';
import type { PanelVisibility } from './visual-3d-panel-sides.js';
export type { ElementSizePx } from './visual-3d-camera-fov.js';
export { getCameraHomography, homographyToMatrix3d, isIdentityHomography, IDENTITY_HOMOGRAPHY_PRESETS, CAMERA_HOMOGRAPHY_MAP, } from './visual-3d-camera-homography.js';
export type { Homography3 } from './visual-3d-camera-homography.js';
export { panelSidesFromHomography, resolvePanelSides, resolveExtrusionPanelVisibility, MEASURED_ISOMETRIC_PANEL_SIDES, OBLIQUE_DIRECTION_PANEL_SIDES, } from './visual-3d-panel-sides.js';
export type { PanelVisibility } from './visual-3d-panel-sides.js';
export { computeParametricCameraHomography, sixtyThousandthsDegToRad, } from './visual-3d-camera-parametric.js';
export type { ParametricCameraParams } from './visual-3d-camera-parametric.js';
/**
 * Structural subset of `Pptx3DScene` consumed by the camera mapping. Declared
 * locally (rather than importing `Pptx3DScene`) so the named React-compatible
 * helpers accept the same shape; `Pptx3DScene` structurally satisfies it.
 */
export interface Scene3dParams {
    cameraPreset?: string | undefined;
    cameraRotX?: number | undefined;
    cameraRotY?: number | undefined;
    cameraRotZ?: number | undefined;
    /** `a:camera/@fov`, in 1/60000 degrees. Overrides the preset's default FOV. */
    cameraFieldOfView?: number | undefined;
    /** `a:camera/@zoom`, a fraction where 1 = 100%. Narrows the effective FOV. */
    cameraZoom?: number | undefined;
    lightRigType?: string | undefined;
    lightRigDirection?: string | undefined;
    hasBackdrop?: boolean | undefined;
    /** Backdrop plane normal vector (`a:backdrop/a:norm`), default (0, 1, 0): a flat floor. */
    backdropNormalX?: number | undefined;
    backdropNormalY?: number | undefined;
    backdropNormalZ?: number | undefined;
}
/** Resolved camera transform produced by {@link getCameraTransform}. */
export interface CameraTransform {
    perspective?: string | undefined;
    /** CSS `perspective-origin` (e.g. `"93% 0%"`); `undefined` means the default centred `50% 50%`. */
    perspectiveOrigin?: string | undefined;
    /**
     * A COM-measured exact `matrix3d(...)` CSS transform (see
     * `visual-3d-camera-homography`), when the preset has ground truth and no
     * explicit `a:camera/a:rot` override is present. When set, this REPLACES
     * `perspective`/`perspectiveOrigin`/`rotateX`/`rotateY`/`rotateZ` for the
     * actual rendered transform (both are always 0 in that case) and MUST be
     * paired with `transformOrigin: '0 0'`. `rotateX`/`rotateY` are still
     * populated (from the legacy preset table) for callers that only need
     * "which side is the camera on" (extrusion panel visibility/shading), not
     * the exact transform; see {@link cameraFlatFace}.
     */
    matrix3d?: string | undefined;
    /** `'0 0'` when {@link matrix3d} is set; `undefined` (default `50% 50%`) otherwise. */
    transformOrigin?: string | undefined;
    /**
     * `true` when a COM-measured homography resolved the preset to an
     * IDENTITY transform (the front face is flat; see
     * `visual-3d-camera-homography`'s module doc comment for the
     * `oblique*`/`legacyOblique*`/`legacyPerspective*`/`orthographicFront`
     * families). `rotateX`/`rotateY` are still populated from the legacy
     * hand-tuned table in this case, but ONLY as an extrusion
     * panel-visibility/shading direction hint (which side of the box the
     * camera implies you'd see) -- callers building the actual CSS transform
     * MUST skip `rotateX`/`rotateY`/`rotateZ`/`perspective` entirely when this
     * is `true`, the same way they already skip them when {@link matrix3d} is
     * set.
     */
    cameraFlatFace?: boolean | undefined;
    rotateX: number;
    rotateY: number;
    rotateZ: number;
    /**
     * COM-measured extruded-box panel visibility for this camera preset (see
     * `visual-3d-panel-sides`), when one could be resolved. `undefined` means
     * "no preset-specific ground truth" (an explicit `a:camera/a:rot`
     * override, or an unrecognised preset): callers fall back to their own
     * `rotateX`/`rotateY` threshold heuristic in that case, unchanged.
     */
    panelSides?: PanelVisibility | undefined;
}
/**
 * The generic (no camera preset, no explicit rotation) default perspective
 * distance, re-projected onto `elementSize` instead of the flat `800px`
 * constant this used to be everywhere it appeared (`visual-3d-extrusion`'s
 * wrapper style in particular, which falls back to it independently of
 * {@link getCameraTransform} whenever `scene3d` itself is absent rather than
 * merely lacking a preset). Exported so every such call site derives the same
 * size-aware default instead of hand-rolling its own `'800px'` literal.
 */
export declare function getDefaultPerspectivePx(elementSize?: ElementSizePx): number;
/**
 * Resolve a camera preset name + explicit rotation overrides into final CSS
 * perspective and rotation (degrees). Explicit `cameraRot*` (1/60000 deg)
 * override preset defaults; the X axis is negated to match CSS conventions.
 *
 * `elementSize`, when provided, re-projects the preset's (or an explicit
 * `@fov`'s) field of view onto the element's actual rendered size rather than
 * the `visual-3d-camera-fov`'s `REFERENCE_SIZE_PX` the preset table was tuned at, so a large
 * shape is not warped as aggressively, in absolute terms, as a small one
 * under the "same" camera. Omitting it (every call site that predates this
 * parameter) reproduces the exact legacy `perspectiveRefPx` strings.
 */
export declare function getCameraTransform(scene3d: Scene3dParams | undefined, elementSize?: ElementSizePx): CameraTransform;
