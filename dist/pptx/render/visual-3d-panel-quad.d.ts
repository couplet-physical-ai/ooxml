/**
 * Extruded-box side-panel QUADRILATERAL for a homography-resolved camera
 * (framework-agnostic).
 *
 * `visual-3d-extrusion`'s panels used to share the front face's own
 * `matrix3d` and fold themselves into position with a local `rotateX`/
 * `rotateY(+/-90deg)` plus `translateZ`. That composition is exact for a real
 * CSS 3D `perspective` camera (see `visual-3d-camera`'s non-homography
 * branch), but is DEGENERATE for a homography-resolved camera: a COM-measured
 * unit-square homography (`visual-3d-camera-homography`) is a flat 2D
 * projective map whose CSS `matrix3d` embedding has an IDENTITY z-row (see
 * that module's doc comment), so it never feeds a point's z-coordinate into
 * the projective divide. A rigid local rotation moves the panel's "front" and
 * "back" edges apart only in z (their x/y stay identical before the
 * homography is applied), so both edges land on the exact SAME screen line
 * after the homography runs: the panel collapses to a zero-width sliver.
 * Verified 2026-09 by rendering the actual `build3DExtrusionData` output in a
 * real browser (Playwright, corner-marker `getBoundingClientRect`) for every
 * `isometric*`/`perspective*`/`oblique*` preset tested: the panel's front-edge
 * and back-edge markers landed on IDENTICAL pixels every time.
 *
 * This module replaces that composition with an EXPLICIT quadrilateral: the
 * front edge is the exact image of the shape's own unit-square edge under the
 * SAME homography the front face already uses (so it is pixel-identical to
 * the front face's boundary by construction, never "close"), and the back
 * edge is that same edge offset by a COM-measured 2D screen-space direction
 * vector, scaled by the actual rendered extrusion depth. The panel is then a
 * flat, untransformed `clip-path: polygon(...)` cut from a div sized to the
 * quad's own bounding box: exact, and framework-agnostic (every binding
 * already passes `ExtrusionPanel.style` through generically, so a new
 * `clipPath`/`left`/`top` reaches all five with no per-binding change).
 *
 * Ground-truthed 2026-09 (COM `Slide.Export`, 300dpi, a 2in square extruded
 * 36pt, front face red / `extrusionClr` green, convex-hull corner fit of the
 * green ink): the measured back-edge offset, expressed as a fraction of the
 * rendered extrusion depth (dimensionless: screen px moved per px of depth,
 * so the same ratio applies at any element size or DPI), for the families
 * this module covers. Presets with no ground truth here fall back to the
 * pre-existing (degenerate) composition in `visual-3d-extrusion` rather than
 * guessing an unmeasured skew: see that module's call site.
 *
 * @module render/visual-3d-panel-quad
 */
import type { Homography3 } from './visual-3d-camera-homography.js';
import type { PanelDepthSkew } from './visual-3d-panel-depth-skew-map.js';
export { PANEL_DEPTH_SKEW_MAP, getMeasuredPanelDepthSkew, type PanelDepthSkewEntry, type PanelDepthSkew, } from './visual-3d-panel-depth-skew-map.js';
/** A single 2D point, in element-local CSS px (0,0 = the shape's own un-rotated top-left). */
export interface Point2D {
    x: number;
    y: number;
}
/**
 * Apply a unit-square homography to a single point `(u, v)` (both typically
 * in `[0, 1]`, the shape's own local fraction), returning its projected
 * position in the element's actual `width x height` CSS-px box. Pure
 * evaluation (no CSS string involved), so it can be reused for both the
 * front-face corners AND, offset by a depth skew, the back-face corners.
 */
export declare function projectHomographyPoint(h: Homography3, u: number, v: number, width: number, height: number): Point2D;
/** An explicit, flat quadrilateral for one extrusion side panel. */
export interface PanelQuadGeometry {
    left: number;
    top: number;
    width: number;
    height: number;
    /** CSS `clip-path` polygon, in px relative to `(left, top)`. */
    clipPath: string;
}
/**
 * Compute a homography-resolved panel's exact projected quadrilateral: the
 * front edge (the image of the shape's own shared edge under `h`, identical
 * to the front face's own boundary) joined to that same edge offset by
 * `skew * depthPx` (see the module doc comment). Returns a flat bounding box
 * + `clip-path` polygon; the caller applies NO further transform.
 */
export declare function computeHomographyPanelQuad(h: Homography3, side: 'top' | 'bottom' | 'left' | 'right', width: number, height: number, depthPx: number, skew: PanelDepthSkew): PanelQuadGeometry;
//# sourceMappingURL=visual-3d-panel-quad.d.ts.map