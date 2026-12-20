/**
 * Shape-geometry morphing for morph transitions.
 *
 * When a matched element changes shape type (or adjustment-driven outline)
 * between two slides, a plain crossfade looks abrupt. This module resolves both
 * shapes' outlines to polygons, normalises their point counts so they can be
 * interpolated vertex-by-vertex, and produces intermediate SVG path strings
 * across the transition parameter `t` in [0, 1]. Bindings inject the resulting
 * keyframes and animate the element's `clip-path`.
 *
 * Outline resolution reuses the framework-agnostic geometry already in
 * `pptx-viewer-shared`/`ooxml-core/pptx`:
 *   - `getResolvedShapeClipPathFor` resolves a CSS `clip-path` for a shape.
 *   - `svgPathToPolygons` / `polygonsToSvgPath` convert `path(...)` outlines.
 * CSS `polygon(...)` / `ellipse(...)` / `circle(...)` / `inset(...)` forms are
 * sampled into polygons locally since the core path parser only handles `path`.
 *
 * @module render/morph-geometry
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** A 2D point in element-local pixel space. */
export interface MorphPoint {
    x: number;
    y: number;
}
/** Number of sample points each outline is resampled to before interpolating. */
export declare const OUTLINE_SAMPLE_COUNT = 64;
/**
 * Convert a CSS `clip-path` value into a single pixel-space polygon. Supports
 * `polygon`, `inset`, `ellipse`, `circle`, and `path('...')` forms. For `path`
 * outlines the largest sub-path (by point count) is used.
 *
 * @param value  The CSS clip-path string.
 * @param width  Element width in pixels.
 * @param height Element height in pixels.
 * @returns The outline polygon, or an empty array if it cannot be parsed.
 */
export declare function clipPathToPolygon(value: string, width: number, height: number): MorphPoint[];
/**
 * Resolve an element's outline polygon in its own pixel box. Falls back to the
 * element's bounding rectangle when no preset clip-path is available (e.g. a
 * plain `rect`, an image, or an unknown shape).
 *
 * @param element The element to resolve an outline for.
 * @returns A pixel-space polygon describing the element's outline.
 */
export declare function resolveElementOutline(element: PptxElement): MorphPoint[];
//# sourceMappingURL=morph-geometry.d.ts.map