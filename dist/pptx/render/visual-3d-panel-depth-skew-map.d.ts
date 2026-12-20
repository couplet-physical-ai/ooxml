/**
 * COM-measured extrusion panel depth-skew data, split out of
 * `visual-3d-panel-quad` to keep that file under the repo's LOC guideline.
 * See that module's doc comment for how the measurement itself works
 * (edge-band ink fit against a `Slide.Export` render); this file only holds
 * the resulting table and its lookup.
 *
 * @module render/visual-3d-panel-depth-skew-map
 */
/**
 * A panel's measured "depth direction": the screen-space vector (in
 * fractions of a px, per px of rendered extrusion depth) that the BACK edge
 * of a panel is offset from the front edge it shares with the front face.
 * Multiply both components by the actual rendered depth (px) to get the
 * real per-corner screen offset.
 */
export interface PanelDepthSkew {
    dx: number;
    dy: number;
}
/**
 * A `PANEL_DEPTH_SKEW_MAP` entry: a default vector (used when the caller
 * doesn't ask for a specific side, or when the requested side has no
 * dedicated measurement) plus optional per-side overrides. Single-panel
 * presets carry only the default; two-panel presets (the `oblique*` family
 * and a handful of `isometric*`/`perspective*` siblings) carry a `top`/
 * `bottom`/`left`/`right` override for each side that was independently
 * measured, because the two panels of one preset are not always skewed by
 * the same vector (see the module doc comment).
 */
export interface PanelDepthSkewEntry extends PanelDepthSkew {
    top?: PanelDepthSkew;
    bottom?: PanelDepthSkew;
    left?: PanelDepthSkew;
    right?: PanelDepthSkew;
}
/**
 * COM-measured panel depth-skew vectors, keyed by camera preset. Only
 * presets with real ground truth are listed; see `visual-3d-panel-quad`'s
 * module doc comment for the measurement method. Extend this table (rather
 * than guessing a formula) when a new preset is COM-verified, matching
 * `CAMERA_HOMOGRAPHY_MAP`'s own "measured, not derived" convention.
 *
 * Extended 2026-09 from an initial 8-preset pass to full coverage of every
 * preset with visible extrusion ink (37 of the 44 camera configurations
 * tested: the 35 `CAMERA_HOMOGRAPHY_MAP` keys plus the 9 `oblique*`
 * compass-direction representatives standing in for `oblique*`/
 * `legacyOblique*`/`legacyPerspective*` alike). Measurement moved from a
 * global convex-hull fit of the whole green blob (which produces a garbage
 * quadrilateral whenever two adjacent panels merge into one non-convex
 * connected component at a shared corner, e.g. `obliqueTopLeft`'s top and
 * left panels touch pixel-wise at the shape's own top-left corner) to an
 * EDGE-BAND fit: green ink is isolated by its position along each candidate
 * side's OWN front edge (keeping only the middle 30% of the edge, far enough
 * from both corners that an adjacent side's panel - which only ever touches
 * this edge's line near a corner - cannot reach in), then the farthest ink
 * from that edge's line (no radius cap) gives an exact per-side skew sample
 * with no risk of grabbing the wrong side's geometry. Three sub-bands are
 * cross-checked per side; every entry below measured under 1px disagreement
 * between them unless the preset also shows a second side (see below).
 *
 * Two presets have no entry despite showing ink at this depth:
 * `perspectiveHeroicExtremeLeftFacing`/`obliqueRight`/`obliqueLeft`/
 * `perspectiveLeft`/`perspectiveRight`/`perspectiveFront`/`orthographicFront`
 * measured ZERO visible ink (no panel to correct); every OTHER tested preset
 * that showed ink has an entry.
 *
 * A preset with 2 simultaneously-visible panels (e.g. `obliqueTopLeft`'s
 * top+left, `isometricRightUp`'s top+left) was measured with each side's OWN
 * independent skew. Each such entry's `top`/`bottom`/`left`/`right` fields
 * carry that per-side vector; `getMeasuredPanelDepthSkew` returns the
 * side-specific vector when one exists, falling back to the entry's default
 * `dx`/`dy` (the average of the sides that WERE measured, for a shape that
 * somehow shows a side the ground truth never observed). This matters most
 * for the `oblique*` family, whose two panels turned out to be
 * independently, axis-aligned skewed: `obliqueTopLeft`'s own top-panel ink
 * measured a purely VERTICAL offset and its left-panel ink a purely
 * HORIZONTAL one, not one shared diagonal vector, so a single averaged
 * vector put both panels' back edges tens of screen px off at a typical
 * extrusion depth (see `visual-3d-panel-quad.test.ts`'s residual-error
 * assertions). For the `isometric*`/`perspective*` families (real, if
 * orthographic, 3D rotations) a single shared vector is also the physically
 * correct model, and the two sides' independent measurements typically
 * agreed closely (e.g. `isometricBottomDown`'s left-panel reading matched
 * its `isometricBottomUp` sibling's independently-measured left-panel skew
 * to within 0.1%); those entries still carry the per-side overrides for
 * exactness, they just barely move the result.
 *
 * `isometricTopUp` previously had no entry: COM measurement found its real
 * extrusion ink matches the box's `right` (local u=1) edge corners, not the
 * `bottom` edge the SHIPPED `MEASURED_ISOMETRIC_PANEL_SIDES.isometricTopUp`
 * used to resolve it to (a coarser "count green pixels in the band below/
 * right of the front bbox" classifier mislabelled this steeply-rotated
 * diagonal panel). That visibility table has been corrected alongside this
 * one (now resolves `isometricTopUp` to `right`), so its measured skew is
 * listed here too.
 */
export declare const PANEL_DEPTH_SKEW_MAP: Record<string, PanelDepthSkewEntry>;
/**
 * Look up the measured depth skew for a preset, or `undefined` when
 * unmeasured. Pass `side` to get that side's own measured vector when the
 * preset has one (see `PanelDepthSkewEntry`); omitted, or when the requested
 * side has no dedicated measurement, falls back to the entry's default
 * `dx`/`dy`.
 */
export declare function getMeasuredPanelDepthSkew(preset: string | undefined, side?: 'top' | 'bottom' | 'left' | 'right'): PanelDepthSkew | undefined;
//# sourceMappingURL=visual-3d-panel-depth-skew-map.d.ts.map