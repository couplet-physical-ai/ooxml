/**
 * Shape geometry helpers  -  Vue port of the React package's
 * `viewer/utils/resolved-shape-clip-path.ts` cascade.
 *
 * All the heavy lifting (the ECMA-376 preset evaluator, the adjustment-aware
 * table, the cubic-Bezier cloud paths, and the static preset clip-path table)
 * already lives in `ooxml-core/pptx` and is framework-agnostic, so  -  unlike
 * the React package, which keeps a local polygon fallback  -  the Vue binding
 * imports those entry points directly. No `pptx-viewer-shared` extraction is
 * required here.
 *
 * The resolution priority mirrors React exactly:
 *
 *   1. **Adjustment-aware**  -  when `shapeAdjustments` exist, consult
 *      {@link getAdjustmentAwareClipPath} so `pie`, `arc`, `donut`,
 *      `blockArc`, and wedge callouts respond to their adjustment values.
 *   2. **Spec-correct preset evaluator**  -  {@link getShapeClipPathFromPreset}
 *      produces a `path('…')` clip-path for any shape in the preset table.
 *   3. **Cloud Bezier path**  -  {@link getCloudPathForRendering} for
 *      `cloud` / `cloudCallout`.
 *   4. **Static preset table**  -  {@link getShapeClipPath} as the final
 *      fallback (core's comprehensive `PRESET_SHAPE_CLIP_PATHS`).
 *
 * Step 1 deliberately calls the DYNAMIC-only entry point
 * ({@link getAdjustmentAwareClipPath}) rather than core's
 * `getAdjustmentAwareShapeClipPath` wrapper. That wrapper falls back to the
 * static, adjustment-BLIND polygon table whenever a shape is outside its
 * 14-shape dynamic set, and returning that at step 1 swallowed the whole rest
 * of the cascade: every preset carrying an authored `a:avLst` adjustment
 * (parallelogram, trapezoid, teardrop, notchedRightArrow, round2SameRect, the
 * arrows…) was clipped with its DEFAULT adjustment instead of its own. A
 * parallelogram authored at `adj="84929"`  -  a thin diagonal band  -  rendered as
 * the 25000-default polygon covering ~80% of its box and occluded the text
 * behind it (issue #132).
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * Resolve the best available CSS `clip-path` value for a shape type at a given
 * pixel size. Implements the priority cascade described in the module
 * docstring. Returns `undefined` when the shape needs no clipping.
 *
 * @param shapeType   The OOXML preset geometry name (case-insensitive).
 * @param width       Element width in pixels (must be > 0 for path output).
 * @param height      Element height in pixels (must be > 0 for path output).
 * @param adjustments Optional `shapeAdjustments` record from the element.
 */
export declare function getResolvedShapeClipPathFor(shapeType: string | undefined, width: number, height: number, adjustments?: Record<string, number>): string | undefined;
/**
 * Build a CSS `clip-path: path('…')` value from a custom-geometry (`a:custGeom`)
 * SVG path string, rescaling its path-space coordinates (`pathWidth` x
 * `pathHeight`) into the element's pixel box.
 *
 * CSS `path()` coordinates live in the element's own border-box pixel space
 * (there is no viewBox), so freeform coordinates authored against the OOXML path
 * extent must be scaled by `elemW / pathWidth` and `elemH / pathHeight`. Every
 * binding already clips its shape container's background fill with the resolved
 * clip-path, so returning one here lets a themed freeform (e.g. the "Balloons"
 * background) render as its true outline instead of flooding its bounding box.
 *
 * Supports the absolute command set produced by the core geometry engine
 * (M/L/C/Q/Z) plus elliptical arcs (A); unknown commands are passed through
 * unscaled rather than dropped.
 */
export declare function buildCustomGeometryClipPath(pathData: string, pathWidth: number, pathHeight: number, elemWidth: number, elemHeight: number): string | undefined;
/**
 * Element-level convenience wrapper. Pulls `shapeType`, `width`, `height`, and
 * `shapeAdjustments` off a {@link PptxElement} and delegates to
 * {@link getResolvedShapeClipPathFor}.
 *
 * Custom-geometry freeforms (which carry `pathData`/`pathWidth`/`pathHeight`
 * rather than a preset `shapeType`) take priority: their outline is rescaled
 * into the element box via {@link buildCustomGeometryClipPath} so the fill clips
 * to the real shape instead of its bounding rectangle.
 *
 * @param element The PPTX element to resolve a clip-path for.
 * @param width   Optional width override (pixels). Defaults to `element.width`.
 * @param height  Optional height override (pixels). Defaults to `element.height`.
 */
export declare function getResolvedShapeClipPath(element: PptxElement, width?: number, height?: number): string | undefined;
/**
 * Whether `element`'s resolved clip-path would be its own bounding rectangle,
 * i.e. a clip that paints identically but suppresses overflow. Custom-geometry
 * freeforms are never identity clips: their `pathData` outline is the point.
 *
 * @param element The element whose clip-path is being resolved.
 * @returns `true` when the clip can be skipped so overflow stays visible.
 */
export declare function isIdentityRectClip(element: PptxElement): boolean;
//# sourceMappingURL=shape-geometry.d.ts.map