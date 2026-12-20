import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `contentPart` elements (embedded XML drawing parts wrapped in
 * `mc:AlternateContent`), vanilla port of React's `renderContentPart` in
 * `InkGroupRenderers.tsx` (viewer subset):
 *
 * - Ink strokes (`inkStrokes`) render as inline SVG `<path>`s inside the
 *   element's bounding box, with per-stroke colour / width / opacity.
 * - Pressure-sensitive variable-width strokes render when a stroke carries
 *   varying per-point `pressures`: each sampled point becomes a `<circle>`
 *   whose radius follows the interpolated width (shared
 *   `generatePressureCircles` maths, same config as React).
 * - Tilt-aware calligraphic nib strokes render when a stroke carries
 *   `tiltAngles` (decoded from the source InkML's `OTx`/`OTy` or `AZIMUTH`
 *   channel): each sampled point becomes an `<ellipse>` widened perpendicular
 *   to the pen's lean direction (shared `generateNibMarks` maths), taking
 *   priority over plain pressure circles.
 * - No strokes: a typed fallback box labelled "Content Part", matching the
 *   other bindings' fallback (Vue has no dedicated contentPart renderer and
 *   falls through to its fallback label too).
 * - Presentation mode progressively replays constant-width paths using the
 *   shared dash-offset timing model.
 */
export declare const renderContentPartElement: ElementRenderer;
//# sourceMappingURL=contentpart.d.ts.map