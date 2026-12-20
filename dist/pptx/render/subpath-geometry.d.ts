/**
 * The per-sub-path geometry of a shape: custom geometry with structured paths,
 * or a preset's evaluated sub-paths. Shared by the per-sub-path fill overlay
 * (`subpath-fill-overlay`) and the silhouette effects (`silhouette-effects`),
 * which paint a shape's fill as SVG paths when a CSS `clip-path` cannot.
 *
 * @module render/subpath-geometry
 */
import type { CustomGeometrySubpathSvg, PptxElement } from 'ooxml-core/pptx';
/**
 * The box a preset is evaluated at: the element's authored extent, floored at
 * zero. Matches `getContainerStyle`'s `paintedElementSize` (not imported
 * directly, to avoid a `fill-style.ts` <-> `element-style.ts` <->
 * `subpath-fill-overlay.ts` import cycle: `fill-style.ts` consumes
 * {@link suppressesCssFill} and `element-style.ts` consumes `fill-style.ts`).
 * This used to pad out to `MIN_ELEMENT_SIZE`, which stretched a degenerate
 * shape's per-sub-path fill overlay past its authored extent in read-only
 * rendering (issue #285); any interaction-only padding now lives solely in
 * `elementHitTargetStyle`, which never touches paint.
 */
export declare function paintedSize(element: PptxElement): {
    width: number;
    height: number;
};
/** Resolved per-sub-path geometry needing individual paint, or `undefined`. */
export interface SubpathGeometry {
    subpaths: CustomGeometrySubpathSvg[];
    width: number;
    height: number;
}
/**
 * Resolve an element's per-sub-path geometry when, and only when, it genuinely
 * needs individual paint handling - custom geometry with structured sub-paths,
 * or a preset whose evaluated sub-paths vary. Returns `undefined` for every
 * ordinary shape so callers keep their existing single merged fill/clip.
 */
export declare function getSubpathGeometry(element: PptxElement, force?: boolean): SubpathGeometry | undefined;
//# sourceMappingURL=subpath-geometry.d.ts.map