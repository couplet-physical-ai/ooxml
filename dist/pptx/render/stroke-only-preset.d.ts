import type { PptxElement, PresetSubpathResult } from 'ooxml-core/pptx';
/**
 * Return a preset shape's evaluated sub-paths when, and only when, the geometry
 * is stroke-only: `evaluatePresetShape` reports `fillNone`, i.e. every sub-path
 * declares `fill="none"`.
 *
 * Custom geometry (which paints via `pathData`), non-`shape` elements and
 * ordinary filled presets return `undefined` so callers keep their existing
 * rendering. The element type is restricted to `shape` on purpose: a picture
 * paints its own bitmap and must never be reinterpreted as an outline.
 */
export declare function getStrokeOnlyPresetPaths(element: PptxElement): PresetSubpathResult[] | undefined;
/**
 * Whether this element is a stroke-only preset, i.e. it must be painted as a
 * stroked path with no container fill, no CSS border and no shape clip-path.
 * The predicate every binding gates its container cascade on.
 */
export declare function isStrokeOnlyPresetElement(element: PptxElement): boolean;
/**
 * SVG path data for a stroke-only preset, in the element's own pixel space.
 *
 * Sub-paths that opt out of the stroke (`a:path/@stroke="0"`) are dropped; the
 * rest are concatenated, which is exactly how one `<path>` paints several open
 * strands. Returns `undefined` for anything that is not a stroke-only preset.
 */
export declare function strokeOnlyPresetPathData(element: PptxElement): string | undefined;
/**
 * Evaluate a preset's sub-paths when it uses the split layout: at least one
 * sub-path opts out of the stroke (`a:path/@stroke="0"`), the way the ECMA-376
 * definitions separate an unstroked FILL path from a separate STROKE path
 * (`arc` is a wedge plus an open arc, `smileyFace` a face plus eyes and mouth,
 * `can`, `cube`, `bevel`, brackets, braces, callouts, fold-over corners and
 * action buttons likewise).
 *
 * PowerPoint fills only along the fill paths and strokes only along the stroked
 * ones. The merged clip outline a binding would otherwise stroke includes the
 * edges of the unstroked fill paths (an arc's radial edges, a bracket's chord),
 * which PowerPoint never draws. Fully open presets are not part of this set:
 * {@link getStrokeOnlyPresetPaths} owns them.
 */
export declare function getSplitStrokePresetPaths(element: PptxElement): PresetSubpathResult[] | undefined;
/**
 * SVG path data of only the stroked sub-paths of a split-layout preset (see
 * {@link getSplitStrokePresetPaths}), or `undefined` when the preset is not one
 * or has no stroked geometry. Every outline of such a preset (flat, gradient or
 * pattern line) is drawn along this path.
 */
export declare function splitStrokePresetPathData(element: PptxElement): string | undefined;
//# sourceMappingURL=stroke-only-preset.d.ts.map