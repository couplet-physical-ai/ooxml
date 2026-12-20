/**
 * CSS-based 3D approximation for PPTX shapes (framework-agnostic).
 *
 * Translates OOXML scene3d/shape3d properties (camera/perspective, extrusion
 * depth, contour, bevel, material, light rig) into the CSS pieces a renderer
 * can apply. This is the single source of truth consumed by every binding  -
 * React, Vue, and Angular re-export it (the React layer used to reimplement
 * the whole engine; it now shims onto this module).
 *
 * Two complementary output shapes are provided:
 *
 * 1. **Neutral pieces**  -  {@link getComputed3dStyle} returns plain
 *    string/number CSS pieces (no framework `CSSProperties` type) so each
 *    binding can merge them into its own style object. The extrusion box-shadow
 *    is returned SEPARATELY as `extrusionBoxShadow` so callers can comma-join it
 *    with any pre-existing effect shadow rather than clobbering it.
 * 2. **Mutator helpers**  -  {@link apply3dEffects} folds the same effects into a
 *    caller-supplied mutable style object (the legacy React integration point).
 *    React/Vue/Angular pass their own `CSSProperties`-typed object in.
 *
 * Sibling modules keep this file small and reusable:
 * `visual-3d-camera` (camera presets), `visual-3d-materials` (material presets
 * + camera-aware overlay), `visual-3d-extrusion` (CSS 3D side panels),
 * `visual-3d-color` / `visual-3d-constants` (shared helpers).
 *
 * @module render/visual-3d
 */
import type { PptxElement, Pptx3DScene, Pptx3DShape } from 'ooxml-core/pptx';
import type { ElementSizePx, Scene3dParams } from './visual-3d-camera.js';
import type { SvgFilterDefinition } from './visual-effects.js';
export { getCameraTransform } from './visual-3d-camera.js';
export type { ElementSizePx, Scene3dParams, CameraTransform } from './visual-3d-camera.js';
export { getBevelLightingFilterMarkup, getBevelLightingFilterId } from './visual-3d-bevel-lighting.js';
export type { BevelLightingShapeParams, BevelLightingSceneParams, } from './visual-3d-bevel-lighting.js';
export { isRoutedToLegacyBevelShadow } from './visual-3d-bevel-lighting-routing.js';
export { getMaterialCssOverrides, getMaterialGradientOverlay, getLightAngleFromCamera, } from './visual-3d-materials.js';
export type { MaterialCssOverrides } from './visual-3d-materials.js';
export { build3DExtrusionData } from './visual-3d-extrusion.js';
export type { Extrusion3DData, ExtrusionPanel, Extrusion3dCss, Shape3dExtrusionParams, } from './visual-3d-extrusion.js';
/**
 * Convenience wrapper: resolve a bevel lighting filter straight from a
 * `PptxElement`, mirroring `getSoftEdgeSvgFilter`'s call shape. Returns
 * `undefined` for a non-shape element or one with no bevel. (Kept here, not in
 * `visual-3d-bevel-lighting`, so that module stays free of the PowerPoint model.)
 */
export declare function getBevelLightingSvgFilter(el: PptxElement): SvgFilterDefinition | undefined;
/** Structural subset of `Pptx3DShape` consumed by the 3D helpers. */
export interface Shape3dParams {
    /** Position along the Z axis in EMU (`a:sp3d/@z`); independent of extrusion depth. */
    positionZ?: number;
    extrusionHeight?: number;
    extrusionColor?: string;
    contourWidth?: number;
    contourColor?: string;
    bevelTopType?: string;
    bevelTopWidth?: number;
    bevelTopHeight?: number;
    bevelBottomType?: string;
    bevelBottomWidth?: number;
    bevelBottomHeight?: number;
    presetMaterial?: string;
}
interface LightRigCssConfig {
    backgroundImage?: string;
    filter?: string;
}
/** Resolve light rig CSS overrides for a given rig type + direction. */
export declare function getLightRigCss(lightRigType: string | undefined, lightRigDirection: string | undefined): LightRigCssConfig;
/** The CSS pieces produced by {@link get3dTransformCss}. */
export interface Transform3dCss {
    transform?: string;
    transformStyle?: string;
    perspective?: string;
    /** COM-calibrated off-axis correction for a handful of camera presets; see `visual-3d-camera`. */
    perspectiveOrigin?: string;
    /** `'0 0'` when the camera transform is a COM-measured exact `matrix3d(...)`; see `visual-3d-camera`. */
    transformOrigin?: string;
}
/**
 * Camera/perspective → CSS transform. Maps OOXML camera presets and explicit
 * rotation angles to `perspective(...)` + `rotateX/Y/Z(...)`. When extrusion is
 * present a `translateZ` is appended so the front face sits above the stacked
 * box-shadow depth (mirrors React's `apply3dEffects`).
 *
 * `elementSize`, when passed, re-projects the camera's field of view onto the
 * element's actual rendered size instead of `visual-3d-camera`'s fixed
 * reference size (see {@link getCameraTransform}).
 *
 * Returns `undefined` when there is nothing 3D to apply.
 */
export declare function get3dTransformCss(scene3d: Pptx3DScene | undefined, shape3d: Pptx3DShape | undefined, elementSize?: ElementSizePx): Transform3dCss | undefined;
/**
 * Extrusion depth → layered `box-shadow`. Stacks up to {@link MAX_EXTRUSION_LAYERS}
 * offset shadows (radiating per camera angle) with a final soft shadow for
 * depth perception. Returns `undefined` when there is no extrusion.
 *
 * Exported under two names: {@link getExtrusionBoxShadow} (neutral pieces API)
 * and the React-compatible alias {@link getExtrusionShadow}.
 *
 * `fillColorFallback` supplies the shape's resolved fill colour, which is what
 * PowerPoint uses for the extrusion side faces when `a:sp3d/@extrusionClr` is
 * omitted; only when neither is a valid hex do we fall back to a neutral grey.
 */
export declare function getExtrusionBoxShadow(shape3d: Shape3dParams | undefined, cameraRotX?: number, cameraRotY?: number, fillColorFallback?: string): string | undefined;
/** React-compatible alias for {@link getExtrusionBoxShadow}. */
export declare const getExtrusionShadow: typeof getExtrusionBoxShadow;
/**
 * Contour (outline ring) → box-shadow. Returns `undefined` when no contour.
 *
 * The ring width mirrors `a:sp3d/@contourW` faithfully (EMU → px, min 1px).
 * `lineColorFallback` supplies the shape's stroke/line colour, which PowerPoint
 * uses for the contour when `a:sp3d/a:contourClr` is omitted; the previous
 * `contourColor || '#000000'` fallback also emitted an invalid CSS colour when
 * the parsed contour colour lacked a leading `#`, which {@link safeHexColor}
 * now normalises.
 */
export declare function getContourBoxShadow(shape3d: Shape3dParams | undefined, lineColorFallback?: string): string | undefined;
/**
 * `a:backdrop` ground-plane: intentionally renders NO synthetic CSS shadow of
 * its own. This used to add a hardcoded/normal-tilt-responsive directional
 * `box-shadow` (`getBackdropShadow`) whenever `hasBackdrop` was set,
 * regardless of whether the shape carried a real shadow effect
 * (`a:effectLst/a:outerShdw`).
 *
 * COM-measured 2026-09 (real PowerPoint, `Slide.Export`): with NO shadow
 * effect on the shape, `a:backdrop` produces ZERO visible difference for any
 * `a:norm` tested (default level floor, and two tilted values) - PowerPoint
 * does not synthesize a shadow purely from the presence of a backdrop plane.
 * A second check added the shape's own `a:outerShdw`: a level (default, or
 * near-level) backdrop then renders indistinguishably from having no backdrop
 * at all (the shape's ordinary small drop shadow, already rendered by every
 * binding's normal effect pipeline, independent of this module). A STRONGLY
 * TILTED backdrop, however, does change the shadow dramatically: PowerPoint
 * projects the shadow onto the tilted plane, producing a large, sheared,
 * non-convex shape utterly unlike a soft offset/blur rectangle - a true 3D
 * plane projection of the shadow silhouette, which a single CSS `box-shadow`
 * cannot represent at any parameter setting. Reproducing it correctly would
 * need a real projected-geometry renderer (well beyond this module's
 * box-shadow/filter model), so rather than keep an approximation that is
 * wrong in the common case (no shadow, or a level backdrop: adds a fake
 * shadow PowerPoint never shows) AND unable to represent the one case where
 * backdrop genuinely matters, the synthetic layer was removed entirely. The
 * shape's own authored shadow (rendered elsewhere, unconditionally) is left
 * as the fidelity floor; `docs/guide/limitations.md` documents the gap.
 */
/** The CSS produced by {@link getBevelStyle}. */
export interface BevelCss {
    boxShadow: string;
    background?: string;
}
/**
 * Bevel preset → inset `box-shadow` (top + bottom bevels combined), plus an
 * optional background gradient for presets that benefit from one
 * (convex/divot/softRound). Returns `undefined` when no bevel is present.
 *
 * `lightRigDirection` (`a:lightRig/@dir`) COM-measured (see
 * `visual-3d-bevel-light`'s module doc comment) to snap the TOP bevel's
 * highlight to one of the 4 cardinal edges rather than a fixed top-left
 * diagonal; omitted (or unrecognised) keeps that pre-existing default. The
 * bottom bevel was not independently measured but shares the same resolved
 * direction (negated, as it already was before this parameter existed).
 */
export declare function getBevelStyle(shape3d: Shape3dParams | undefined, lightRigDirection?: string): BevelCss | undefined;
/**
 * Bevel preset → inset `box-shadow` string only (top + bottom combined). The
 * React-compatible counterpart to {@link getBevelStyle} that returns just the
 * shadow (no background gradient). Returns `undefined` when no bevel is present.
 * See {@link getBevelStyle} for `lightRigDirection`.
 */
export declare function get3DBevelShadow(shape3d: Shape3dParams | undefined, lightRigDirection?: string): string | undefined;
/** Material preset → CSS `filter`. Returns `undefined` when none/flat. */
export declare function getMaterialFilter(shape3d: Shape3dParams | undefined): string | undefined;
/** React-compatible alias for {@link getMaterialFilter}. */
export declare const get3DMaterialFilter: typeof getMaterialFilter;
/**
 * Camera/perspective → mutable CSS transform fields. React-compatible helper:
 * returns a plain object with `perspective`/`transform`/`willChange`. Unlike
 * {@link get3dTransformCss} this does NOT append an extrusion `translateZ`
 * (that is handled by {@link apply3dEffects}).
 */
export declare function get3DTransformStyle(scene3d: Scene3dParams | undefined, shape3d?: Shape3dParams | undefined): Record<string, string>;
/**
 * A mutable CSS style object the {@link apply3dEffects} mutator folds effects
 * into. Framework-neutral (string/number map); bindings pass their own
 * `CSSProperties`-typed object, which structurally satisfies this.
 */
export type MutableCss = {
    transform?: string;
    transformStyle?: string;
    perspective?: string | number;
    perspectiveOrigin?: string;
    transformOrigin?: string;
    willChange?: string;
    boxShadow?: string;
    background?: string;
    backgroundImage?: string;
    filter?: string;
    opacity?: number;
};
/**
 * Apply 3D effects (perspective, rotation, extrusion, bevel, material, light
 * rig, contour, backdrop) to a mutable CSS properties object. The legacy React
 * integration point: each binding passes its own `CSSProperties` object (which
 * structurally satisfies {@link MutableCss}) and the fields are folded in,
 * preserving any pre-existing `transform`/`boxShadow`/`filter`/`backgroundImage`.
 *
 * `fillColorFallback` (the shape's resolved fill colour) is used as the
 * extrusion side-face and contour colour when `extrusionClr`/`contourClr` are
 * omitted, matching PowerPoint; callers that have the resolved fill should pass
 * it for higher fidelity.
 *
 * `elementSize`, when passed, re-projects the camera's field of view onto the
 * element's actual rendered size (see {@link getCameraTransform}).
 *
 * `elementId`, when passed, switches a bevel from the legacy `box-shadow`
 * approximation to the real SVG lighting filter (see
 * `visual-3d-bevel-lighting`): `base.filter` gains a `url(#bevel-light-<id>)`
 * reference and the old bevel `box-shadow` layers (and the material's flat
 * `filter`, now superseded by the SAME light driving the bevel) are skipped.
 * The caller MUST separately fetch the matching markup via
 * {@link getBevelLightingSvgFilter} (or `getBevelLightingFilterMarkup` with
 * the same `elementId`/`shape3d`/`scene3d`) and inject it into a `<defs>`,
 * the same two-step pattern `getSoftEdgeSvgFilter` already uses. Omitting
 * `elementId` (every pre-existing caller) keeps the legacy box-shadow bevel
 * exactly as before.
 */
export declare function apply3dEffects(base: MutableCss, scene3d: Scene3dParams | undefined, shape3d: Shape3dParams | undefined, fillColorFallback?: string, elementSize?: ElementSizePx, elementId?: string): void;
/**
 * Aggregate 3D CSS for a shape style's `scene3d`/`shape3d`.
 *
 * NOTE: the extrusion box-shadow is returned SEPARATELY as `extrusionBoxShadow`
 * (and contour/bevel/material/backdrop shadows folded into `boxShadow`). The
 * caller is expected to comma-join `extrusionBoxShadow` AND `boxShadow` with
 * any pre-existing effect shadow rather than overwrite it. `filter`,
 * `backgroundImage` and `opacity` should likewise be merged, not clobbered.
 */
export interface Computed3dStyle {
    transform?: string;
    transformStyle?: string;
    perspective?: string;
    /** COM-calibrated off-axis correction for a handful of camera presets; see `visual-3d-camera`. */
    perspectiveOrigin?: string;
    /** `'0 0'` when the camera transform is a COM-measured exact `matrix3d(...)`; see `visual-3d-camera`. */
    transformOrigin?: string;
    willChange?: string;
    /** Stacked extrusion depth shadow  -  combine separately from `boxShadow`. */
    extrusionBoxShadow?: string;
    /** Contour + bevel + backdrop + material specular shadows (comma-joined). */
    boxShadow?: string;
    background?: string;
    backgroundImage?: string;
    filter?: string;
    opacity?: number;
    /**
     * The real SVG lighting `<filter>` for this element's bevel (see
     * `visual-3d-bevel-lighting`), when it carries one. `filter` above already
     * includes its `url(#id)` reference; the caller must separately inject
     * `bevelLightingFilter.filterMarkup` into a `<defs>` (mirroring how a soft
     * edge's `getSoftEdgeSvgFilter` markup is injected) for that reference to
     * resolve to anything.
     */
    bevelLightingFilter?: SvgFilterDefinition;
}
/**
 * Compute the complete set of 3D CSS for an element's shape style. Reads
 * `scene3d`/`shape3d` off the element's `shapeStyle`. Returns `undefined`
 * when the element carries no 3D data so callers can skip merging entirely.
 */
export declare function getComputed3dStyle(el: PptxElement): Computed3dStyle | undefined;
//# sourceMappingURL=visual-3d.d.ts.map